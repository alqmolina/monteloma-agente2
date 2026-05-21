# agent/main.py — Servidor FastAPI + Webhook de WhatsApp — MONTELOMA

import os
import logging
from contextlib import asynccontextmanager
from fastapi import FastAPI, Request, HTTPException
from fastapi.responses import PlainTextResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from dotenv import load_dotenv

load_dotenv()

from agent.brain import generar_respuesta
from agent.memory import (
    inicializar_db, guardar_mensaje, obtener_historial,
    guardar_lead, lead_existe, obtener_perfil_lead,
    guardar_idioma, obtener_idioma, obtener_todos_los_leads,
)
from agent.tools import extraer_marcador_lead, enviar_email_lead, exportar_leads_excel

ENVIRONMENT = os.getenv("ENVIRONMENT", "development")
log_level = logging.DEBUG if ENVIRONMENT == "development" else logging.INFO
logging.basicConfig(level=log_level)
logger = logging.getLogger("agentkit")

PORT = int(os.getenv("PORT", 8000))
BASE_URL = os.getenv("BASE_URL", f"http://localhost:{PORT}")

_EN_WORDS = {
    "the", "is", "are", "i", "you", "what", "how", "want", "need", "have",
    "can", "hello", "hi", "thanks", "please", "coffee", "price", "order",
    "looking", "interested", "information", "good", "morning", "buy", "ship",
}
_ES_WORDS = {
    "el", "la", "los", "las", "es", "son", "yo", "que", "qué", "cómo", "como",
    "quiero", "necesito", "hola", "gracias", "por", "favor", "café", "precio",
    "pedido", "busco", "buenas", "buenos", "días", "tardes", "información", "me",
}


def _detectar_idioma(texto: str) -> str:
    words = set(texto.lower().split())
    en = len(words & _EN_WORDS)
    es = len(words & _ES_WORDS)
    return "en" if en > es else "es"


proveedor = None


@asynccontextmanager
async def lifespan(app: FastAPI):
    global proveedor

    await inicializar_db()

    from agent.providers import obtener_proveedor
    proveedor = obtener_proveedor()

    logger.info("Base de datos inicializada")
    logger.info(f"Servidor corriendo en puerto {PORT}")
    logger.info(f"Proveedor: {proveedor.__class__.__name__}")
    logger.info(f"BASE_URL: {BASE_URL}")
    yield


app = FastAPI(
    title="MONTELOMA — Agente WhatsApp",
    version="1.0.0",
    lifespan=lifespan
)

if os.path.exists("knowledge"):
    app.mount("/assets", StaticFiles(directory="knowledge"), name="assets")


@app.get("/")
async def health_check():
    return {
        "status": "ok",
        "service": "monteloma-agente",
        "proveedor": proveedor.__class__.__name__ if proveedor else "no iniciado",
    }


@app.get("/debug")
async def debug():
    return {
        "WHATSAPP_PROVIDER": os.getenv("WHATSAPP_PROVIDER", "NO CONFIGURADO"),
        "ENVIRONMENT": os.getenv("ENVIRONMENT", "NO CONFIGURADO"),
        "BASE_URL": os.getenv("BASE_URL", "NO CONFIGURADO"),
        "ANTHROPIC_API_KEY": "configurado" if os.getenv("ANTHROPIC_API_KEY") else "NO CONFIGURADO",
        "META_PHONE_NUMBER_ID": os.getenv("META_PHONE_NUMBER_ID", "NO CONFIGURADO"),
        "META_ACCESS_TOKEN": "configurado" if os.getenv("META_ACCESS_TOKEN") else "NO CONFIGURADO",
        "RESEND_API_KEY": "configurado" if os.getenv("RESEND_API_KEY") else "NO CONFIGURADO",
        "EMAIL_LEADS": os.getenv("EMAIL_LEADS", "NO CONFIGURADO"),
    }


@app.get("/leads/export")
async def exportar_leads():
    """Descarga el Excel con todos los leads."""
    leads = await obtener_todos_los_leads()
    ruta = exportar_leads_excel(leads)
    return FileResponse(
        ruta,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="leads-monteloma.xlsx",
    )


@app.get("/webhook")
async def webhook_verificacion(request: Request):
    resultado = await proveedor.validar_webhook(request)
    if resultado is not None:
        return PlainTextResponse(str(resultado))
    return {"status": "ok"}


@app.post("/webhook")
async def webhook_handler(request: Request):
    try:
        mensajes = await proveedor.parsear_webhook(request)

        for msg in mensajes:
            if msg.es_propio or not msg.texto:
                continue

            logger.info(f"Mensaje de {msg.telefono}: {msg.texto}")

            historial = await obtener_historial(msg.telefono)
            idioma = await obtener_idioma(msg.telefono)

            if len(historial) == 0:
                if idioma is None:
                    idioma = _detectar_idioma(msg.texto)
                    await guardar_idioma(msg.telefono, idioma)
                # Enviar logo si existe
                logo_path = "knowledge/MONTELOMA-LOGO.jpg"
                if os.path.exists(logo_path):
                    await proveedor.enviar_media(msg.telefono, f"{BASE_URL}/assets/MONTELOMA-LOGO.jpg")
                    logger.info("Logo enviado al inicio de conversación")
            elif idioma is None:
                idioma = _detectar_idioma(msg.texto)
                await guardar_idioma(msg.telefono, idioma)

            perfil = await obtener_perfil_lead(msg.telefono)
            respuesta_raw = await generar_respuesta(msg.texto, historial, perfil, idioma)

            texto_limpio, lead_data = extraer_marcador_lead(respuesta_raw)

            await guardar_mensaje(msg.telefono, "user", msg.texto)
            await guardar_mensaje(msg.telefono, "assistant", texto_limpio)

            if texto_limpio:
                await proveedor.enviar_mensaje(msg.telefono, texto_limpio)

            if lead_data and not await lead_existe(msg.telefono):
                await guardar_lead(
                    msg.telefono,
                    lead_data["nombre"],
                    lead_data.get("email", ""),
                    lead_data.get("apto", ""),        # cafe_interes
                    lead_data.get("habitaciones", ""), # cantidad
                    lead_data.get("temperatura", ""),
                    lead_data.get("intencion", ""),    # frecuencia
                )
                enviar_email_lead(
                    msg.telefono,
                    lead_data["nombre"],
                    lead_data.get("email", ""),
                    lead_data.get("apto", ""),
                    lead_data.get("habitaciones", ""),
                    lead_data.get("temperatura", ""),
                    lead_data.get("intencion", ""),
                )
                logger.info(f"Lead registrado: {lead_data['nombre']} ({msg.telefono})")
                todos_los_leads = await obtener_todos_los_leads()
                exportar_leads_excel(todos_los_leads)

            logger.info(f"Respuesta enviada a {msg.telefono}")

        return {"status": "ok"}

    except Exception as e:
        logger.error(f"Error en webhook: {e}")
        raise HTTPException(status_code=500, detail=str(e))
