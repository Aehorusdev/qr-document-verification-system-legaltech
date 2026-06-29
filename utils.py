"""
utils.py — Utilidades generales del Sistema de Constancias con QR.
Funciones de formato, validación de DUI, tokens de verificación, etc.
"""

import datetime
import hashlib

from config import PASS_MAESTRA, DOMINIO_INSTITUCIONAL


UNIDADES = [
    "", "un", "dos", "tres", "cuatro", "cinco", "seis", "siete",
    "ocho", "nueve", "diez", "once", "doce", "trece", "catorce",
    "quince", "dieciséis", "diecisiete", "dieciocho", "diecinueve",
    "veinte", "veintiún", "veintidós", "veintitrés", "veinticuatro",
    "veinticinco", "veintiséis", "veintisiete", "veintiocho", "veintinueve",
]

MESES_ES = {
    1: "enero",   2: "febrero",    3: "marzo",      4: "abril",
    5: "mayo",    6: "junio",      7: "julio",       8: "agosto",
    9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre",
}


def num_a_letras(n):
    """Convierte un número (1-31) a su representación en letras en español."""
    if 1 <= n <= 29:
        return UNIDADES[n]
    if n == 30:
        return "treinta"
    if n == 31:
        return "treinta y un"
    return str(n)


def fecha_en_letras(dt):
    """Convierte un datetime a texto legal: 'un días del mes de enero de dos mil veintiséis'."""
    return (
        f"{num_a_letras(dt.day)} días del mes de "
        f"{MESES_ES[dt.month]} de dos mil veintiséis"
    )



def validar_y_formatear_dui(dui_raw, tipo):
    """Formatea el DUI con guion si tiene 9 dígitos, o deja el texto tal cual."""
    if tipo == "DUI":
        nums = "".join(filter(str.isdigit, dui_raw))
        if len(nums) == 9:
            return f"{nums[:8]}-{nums[8:]}"
    return dui_raw.strip().upper()



def fmt_valor(v):
    """Formatea un valor de celda Excel para mostrar como texto."""
    if v is None:
        return ""
    if isinstance(v, datetime.datetime):
        return v.strftime("%d/%m/%Y")
    return str(v).strip()



def obtener_token_verificacion(dui, correlativo):
    """Genera un hash SHA-256 truncado para verificación de constancias."""
    dui_norm  = str(dui).strip().replace("-", "")
    corr_norm = str(correlativo).strip()
    payload   = f"{dui_norm}{corr_norm}{PASS_MAESTRA}"
    return hashlib.sha256(payload.encode("utf-8")).hexdigest().upper()[:16]


def construir_url_qr(correlativo, token):
    """Construye la URL de verificación para el código QR."""
    return f"{DOMINIO_INSTITUCIONAL}/index.html?v={correlativo}_{token}"
