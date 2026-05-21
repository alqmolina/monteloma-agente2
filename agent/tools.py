# agent/tools.py — Herramientas del agente MONTELOMA

import os
import re
import yaml
import logging
import httpx
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

logger = logging.getLogger("agentkit")

RESEND_API_KEY = os.getenv("RESEND_API_KEY", "")
EMAIL_LEADS = os.getenv("EMAIL_LEADS", "")

LEADS_EXCEL_PATH = "data/leads.xlsx"

ICONOS_TEMPERATURA = {"caliente": "🔥", "tibio": "🌡️", "frío": "❄️"}

_HEADERS = ["Fecha", "Nombre", "Teléfono", "Email", "Café de interés", "Cantidad", "Temperatura", "Frecuencia"]
_HEADER_COLOR = "3B1F0A"
_ROW_COLORS = ["FFFFFF", "F5EFE6"]


def extraer_marcador_lead(texto: str) -> tuple[str, dict | None]:
    """Extrae marcador [LEAD:nombre|email|cafe_interes|cantidad|temperatura|frecuencia]."""
    patron = re.compile(r'\[LEAD:([^\]]*)\]', re.IGNORECASE)
    m = patron.search(texto)
    if not m:
        return texto, None
    partes = [p.strip() for p in m.group(1).split("|")]
    lead = {
        "nombre":       partes[0] if len(partes) > 0 else "",
        "email":        partes[1] if len(partes) > 1 else "",
        "apto":         partes[2] if len(partes) > 2 else "",  # cafe_interes
        "habitaciones": partes[3] if len(partes) > 3 else "",  # cantidad
        "temperatura":  partes[4] if len(partes) > 4 else "",
        "intencion":    partes[5] if len(partes) > 5 else "",  # frecuencia
    }
    texto_limpio = patron.sub("", texto).strip()
    return texto_limpio, lead if lead["nombre"] else None


def enviar_email_lead(telefono: str, nombre: str, email: str = "", cafe: str = "",
                      cantidad: str = "", temperatura: str = "", frecuencia: str = "") -> bool:
    """Envía notificación de nuevo lead via Resend API."""
    if not all([RESEND_API_KEY, EMAIL_LEADS]):
        logger.warning("RESEND_API_KEY o EMAIL_LEADS no configurados")
        return False
    try:
        icono = ICONOS_TEMPERATURA.get(temperatura.lower(), "")
        temp_texto = f"{icono} {temperatura.upper()}" if temperatura else "No determinada"
        cuerpo = (
            f"Nuevo lead interesado en MONTELOMA\n\n"
            f"Nombre:          {nombre}\n"
            f"Teléfono:        {telefono}\n"
            f"Email:           {email or 'No proporcionado'}\n"
            f"Café de interés: {cafe or 'No especificado'}\n"
            f"Cantidad:        {cantidad or 'No especificada'}\n"
            f"Frecuencia:      {frecuencia or 'No especificada'}\n"
            f"Temperatura:     {temp_texto}\n"
            f"Fecha:           {datetime.now().strftime('%Y-%m-%d %H:%M')}\n"
        )
        r = httpx.post(
            "https://api.resend.com/emails",
            headers={"Authorization": f"Bearer {RESEND_API_KEY}"},
            json={
                "from": "MONTELOMA <onboarding@resend.dev>",
                "to": [EMAIL_LEADS],
                "subject": f"[{temp_texto}] Nuevo lead MONTELOMA — {nombre}",
                "text": cuerpo,
            },
            timeout=15,
        )
        if r.status_code == 200:
            logger.info(f"Email de lead enviado: {nombre} ({telefono})")
            return True
        logger.error(f"Error Resend: {r.status_code} — {r.text}")
        return False
    except Exception as e:
        logger.error(f"Error enviando email de lead: {e}")
        return False


def exportar_leads_excel(leads: list[dict]) -> str:
    """Genera o sobreescribe data/leads.xlsx con todos los leads."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Leads MONTELOMA"

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(fill_type="solid", fgColor=_HEADER_COLOR)
    header_align = Alignment(horizontal="center", vertical="center")

    for col_idx, header in enumerate(_HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    ws.row_dimensions[1].height = 20

    for row_idx, lead in enumerate(leads, start=2):
        icono = ICONOS_TEMPERATURA.get(lead.get("temperatura", "").lower(), "")
        temp = f"{icono} {lead.get('temperatura', '').upper()}" if lead.get("temperatura") else ""
        fila = [
            lead.get("fecha", ""),
            lead.get("nombre", ""),
            lead.get("telefono", ""),
            lead.get("email", ""),
            lead.get("apto", ""),         # cafe_interes
            lead.get("habitaciones", ""), # cantidad
            temp,
            lead.get("intencion", ""),    # frecuencia
        ]
        fill_color = _ROW_COLORS[(row_idx - 2) % 2]
        row_fill = PatternFill(fill_type="solid", fgColor=fill_color)
        for col_idx, value in enumerate(fila, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.fill = row_fill
            cell.alignment = Alignment(vertical="center")

    col_widths = [18, 25, 18, 30, 25, 12, 14, 20]
    for col_idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    os.makedirs("data", exist_ok=True)
    wb.save(LEADS_EXCEL_PATH)
    logger.info(f"Excel de leads actualizado: {len(leads)} leads")
    return LEADS_EXCEL_PATH


def cargar_info_negocio() -> dict:
    """Carga la información del negocio desde business.yaml."""
    try:
        with open("config/business.yaml", "r", encoding="utf-8") as f:
            return yaml.safe_load(f)
    except FileNotFoundError:
        logger.error("config/business.yaml no encontrado")
        return {}
