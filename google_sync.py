"""
google_sync.py — Sincronización con Google Sheets vía Apps Script.
"""

import json
import threading
import urllib.request

from config import APPS_SCRIPT_URL, VERIFICACION_ONLINE


def registrar_en_google(payload):
    """
    Envía los datos de la constancia a Google Sheets en un hilo secundario.
    No bloquea la UI; los errores se registran en consola.
    """
    if not VERIFICACION_ONLINE:
        return

    def _enviar():
        try:
            data = json.dumps(payload).encode("utf-8")
            req = urllib.request.Request(
                APPS_SCRIPT_URL, data=data, method="POST",
                headers={"Content-Type": "application/json"},
            )
            with urllib.request.urlopen(req, timeout=10):
                pass
        except Exception as ex:
            print(f"[Google] {ex}")

    threading.Thread(target=_enviar, daemon=True).start()
