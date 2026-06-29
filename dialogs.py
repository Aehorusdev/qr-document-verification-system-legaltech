"""
dialogs.py — Diálogos modales del sistema: inicio, éxito, abrir documento.
"""

import os
import subprocess
import sys
import tkinter as tk

from config import (
    C_AZUL, C_VERDE, C_ALERTA, VERIFICACION_ONLINE,
    FUENTE, FUENTE_SM, rutas,
)


def mostrar_dialogo_inicio(parent):
    """
    Diálogo modal al arrancar: el usuario elige si va a generar una constancia
    o solo actualizar la matriz. Retorna True (generador) o False (matriz).
    """
    resultado = {"modo": True}

    d = tk.Toplevel(parent)
    d.title("Tu Proyecto Personal")
    d.configure(bg="white")
    d.resizable(False, False)
    d.grab_set()
    d.focus_set()

    w, h = 520, 340
    d.geometry(
        f"{w}x{h}+"
        f"{int((d.winfo_screenwidth() - w) / 2)}+"
        f"{int((d.winfo_screenheight() - h) / 2)}"
    )
    hdr = tk.Frame(d, bg=C_AZUL, pady=16)
    hdr.pack(fill="x")
    tk.Label(
        hdr, text="Tu Proyecto Personal",
        font=("Segoe UI", 12, "bold"), bg=C_AZUL, fg="white",
    ).pack()
    tk.Label(
        hdr, text="Sistema de Constancias v4.0",
        font=("Segoe UI", 9), bg=C_AZUL, fg="#a8c8e8",
    ).pack()

    body = tk.Frame(d, bg="white", padx=32, pady=20)
    body.pack(fill="both", expand=True)

    tk.Label(
        body, text="¿Qué deseas hacer en esta sesión?",
        font=("Segoe UI", 11, "bold"), bg="white", fg=C_AZUL,
    ).pack(pady=(0, 6))
    tk.Label(
        body,
        text="Selecciona una opción para configurar el programa.\n"
             "Podrás cambiar de modo desde las pestañas en cualquier momento.",
        font=FUENTE_SM, bg="white", fg="#666", justify="center",
    ).pack(pady=(0, 18))

    btn_frame = tk.Frame(body, bg="white")
    btn_frame.pack()

    def elegir(modo):
        resultado["modo"] = modo
        d.destroy()

    f1 = tk.Frame(btn_frame, bg=C_AZUL, padx=2, pady=2, relief="flat")
    f1.grid(row=0, column=0, padx=10)
    tk.Button(
        f1, text="⚡  GENERAR CONSTANCIA",
        font=("Segoe UI", 10, "bold"), bg=C_AZUL, fg="white",
        relief="flat", padx=20, pady=12, cursor="hand2", width=20,
        command=lambda: elegir(True),
    ).pack()
    tk.Label(
        btn_frame, text="Crea el documento Word\ny registra en el Excel",
        font=("Segoe UI", 8), bg="white", fg="#888",
    ).grid(row=1, column=0, padx=10, pady=(4, 0))

    f2 = tk.Frame(btn_frame, bg=C_VERDE, padx=2, pady=2, relief="flat")
    f2.grid(row=0, column=1, padx=10)
    tk.Button(
        f2, text="📋  ACTUALIZAR MATRIZ",
        font=("Segoe UI", 10, "bold"), bg=C_VERDE, fg="white",
        relief="flat", padx=20, pady=12, cursor="hand2", width=20,
        command=lambda: elegir(False),
    ).pack()
    tk.Label(
        btn_frame, text="Edita fechas, método y\nobservaciones del registro",
        font=("Segoe UI", 8), bg="white", fg="#888",
    ).grid(row=1, column=1, padx=10, pady=(4, 0))

    d.protocol("WM_DELETE_WINDOW", lambda: elegir(True))
    d.wait_window()

    return resultado["modo"]



def mostrar_exito(parent, codigo, nombre, ruta_archivo):
    """Muestra ventana de éxito post-generación con botón para abrir el archivo."""
    v = tk.Toplevel(parent)
    v.title("¡Constancia Generada!")
    v.configure(bg="white")
    v.resizable(False, False)
    w, h = 500, 340
    v.geometry(
        f"{w}x{h}+"
        f"{int((v.winfo_screenwidth() - w) / 2)}+"
        f"{int((v.winfo_screenheight() - h) / 2)}"
    )
    v.transient(parent)
    v.grab_set()

    tk.Label(v, text="✅", font=("Segoe UI", 44), bg="white").pack(pady=(16, 0))
    tk.Label(
        v, text="CONSTANCIA GENERADA",
        font=("Segoe UI", 14, "bold"), bg="white", fg=C_VERDE,
    ).pack()

    frm = tk.Frame(v, bg="#f8f9fa", padx=16, pady=10)
    frm.pack(fill="x", padx=28, pady=10)
    for txt, bold in [
        (f"Código:      {codigo}", True),
        (f"Solicitante: {nombre}", False),
        (f"Plantilla:   {os.path.basename(rutas.plantilla)}", False),
        (f"Registro:    {os.path.basename(rutas.excel)}", False),
    ]:
        tk.Label(
            frm, text=txt,
            font=("Segoe UI", 10, "bold") if bold else FUENTE_SM,
            bg="#f8f9fa", fg=C_AZUL if bold else "#888",
        ).pack(anchor="w")

    col = C_VERDE if VERIFICACION_ONLINE else C_ALERTA
    txt = ("🔗 QR de verificación incluido"
           if VERIFICACION_ONLINE
           else "📄 QR sin verificación online")
    tk.Label(frm, text=txt, font=FUENTE_SM, bg="#f8f9fa", fg=col).pack(
        anchor="w", pady=(4, 0)
    )

    fb = tk.Frame(v, bg="white")
    fb.pack(pady=8)
    tk.Button(
        fb, text="ABRIR DOCUMENTO",
        font=("Segoe UI", 10, "bold"), bg=C_AZUL, fg="white",
        relief="flat", padx=18, pady=7, cursor="hand2",
        command=lambda: [abrir_archivo(ruta_archivo), v.destroy()],
    ).pack(side="left", padx=5)
    tk.Button(
        fb, text="CERRAR", font=FUENTE, bg="#ecf0f1", fg="#555",
        relief="flat", padx=18, pady=7, cursor="hand2",
        command=v.destroy,
    ).pack(side="left", padx=5)


def abrir_archivo(ruta):
    """Abre un archivo con la aplicación predeterminada del sistema."""
    try:
        if sys.platform.startswith("win"):
            os.startfile(ruta)
        elif sys.platform.startswith("darwin"):
            subprocess.Popen(["open", ruta])
        else:
            subprocess.Popen(["xdg-open", ruta])
    except Exception:
        pass
