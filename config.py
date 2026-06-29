"""
config.py — Configuración centralizada del Sistema de Constancias con QR.
Rutas, constantes, colores, fuentes y parámetros globales.
"""

import os
import sys


if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

PLANTILLA_DEFAULT = os.path.join(BASE_DIR, "PLANTILLA_MAESTRA.docx")
EXCEL_DEFAULT     = os.path.join(BASE_DIR, "Registro de constancias 2026.xlsx")
SALIDA            = os.path.join(BASE_DIR, "Constancias_Generadas")
QR_TEMP           = os.path.join(BASE_DIR, "_qr_temp.png")

os.makedirs(SALIDA, exist_ok=True)



class _RutasActivas:
    """Objeto mutable que almacena las rutas activas en la sesión."""
    def __init__(self):
        self.plantilla = PLANTILLA_DEFAULT
        self.excel     = EXCEL_DEFAULT

rutas = _RutasActivas()



FILA_INICIO_DATOS = 7

COL_MAP = {
    "correlativo":      1,
    "nombre":           2,
    "dui":              3,
    "destinatario":     4,
    "fecha_solicitud":  5,
    "fecha_ingreso":    6,
    "fecha_expedicion": 7,
    "fecha_entrega":    8,
    "metodo":           9,
    "observaciones":    10,
}



APPS_SCRIPT_URL = "https://script.google.com/macros/s/TU_SCRIPT_ID_AQUI/exec"

VERIFICACION_ONLINE = (
    APPS_SCRIPT_URL.startswith("https://script.google.com/macros/s/")
    and "TU_SCRIPT_ID_AQUI" not in APPS_SCRIPT_URL
    and len(APPS_SCRIPT_URL) > 60
)



PASS_MAESTRA = "CAMBIA_ESTO_POR_TU_CLAVE_SECRETA"
DOMINIO_INSTITUCIONAL = "https://tu-usuario.github.io/valida-constancias"



C_AZUL    = "#1a3a5c"
C_VERDE   = "#27ae60"
C_BG      = "#f4f6f9"
C_BG2     = "#e8edf3"
C_ACCENT  = "#2980b9"
C_ALERTA  = "#e67e22"
C_ROJO    = "#c0392b"

FUENTE      = ("Segoe UI", 10)
FUENTE_BOLD = ("Segoe UI", 10, "bold")
FUENTE_SM   = ("Segoe UI", 9)



CAMPOS_EDITABLES = [
    ("fecha_solicitud",  "Fecha de la solicitud",               "fecha"),
    ("fecha_ingreso",    "Fecha de ingreso a Secretaría Gral.", "fecha"),
    ("fecha_expedicion", "Fecha de expedición",                 "fecha"),
    ("fecha_entrega",    "Fecha de entrega o envío",            "fecha"),
    ("metodo",           "Método de entrega o envío",           "combo"),
    ("observaciones",    "Observaciones",                       "texto"),
]

METODOS_ENTREGA = [
    "Correo electrónico", "Presencial", "Correo físico",
    "WhatsApp", "Mensajería", "Otro",
]

COLS_LISTA = [
    ("correlativo", "N°",      55),
    ("nombre",      "Nombre", 240),
    ("dui",         "DUI",    115),
    ("estado",      "Estado",  95),
]
