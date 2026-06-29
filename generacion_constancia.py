"""
Generador de Constancias con QR
Versión 1.0 (Portafolio)

Punto de entrada principal. Ensambla la ventana, pestañas y diálogo inicial.
Toda la lógica reside en los módulos:
    config.py       — Configuración y constantes
    utils.py        — Utilidades de formato y validación
    excel_ops.py    — Operaciones de Excel
    docx_gen.py     — Generación de documentos Word + QR
    google_sync.py  — Sincronización con Google Sheets
    ui_widgets.py   — Widgets compartidos (Tooltip, hover)
    dialogs.py      — Diálogos modales (inicio, éxito)
    tab_generador.py — Pestaña 1: Generador de Constancias
    tab_registro.py  — Pestaña 2: Registro / Matriz
"""

import tkinter as tk
from tkinter import ttk

from config import C_AZUL, C_BG, SALIDA
from dialogs import mostrar_dialogo_inicio
from tab_generador import construir_tab_generador, seleccionar_excel, st as gen_st
from tab_registro import construir_tab_registro, cargar_registros, set_seleccionar_excel_callback


def main():
    root = tk.Tk()
    root.title("Sistema de Constancias con QR — Generador y Verificador")
    root.geometry("1100x750")
    root.minsize(900, 600)
    root.configure(bg=C_BG)

    # Icono (si existe)
    try:
        import os
        from config import BASE_DIR
        ico = os.path.join(BASE_DIR, "logo.ico")
        if os.path.exists(ico):
            root.iconbitmap(ico)
    except Exception:
        pass

    nb = ttk.Notebook(root)
    nb.pack(fill="both", expand=True, padx=6, pady=(6, 0))

    # Tab 1: Generador
    tab1 = construir_tab_generador(nb, root)
    nb.add(tab1, text="⚡  Generar Constancia")

    # Tab 2: Registro/Matriz
    set_seleccionar_excel_callback(seleccionar_excel)
    gen_st.on_constancia_generada = cargar_registros
    tab2 = construir_tab_registro(nb)
    nb.add(tab2, text="📋  Registro / Matriz")

    tk.Label(
        root, text=f"Constancias guardadas en: {SALIDA}",
        font=("Segoe UI", 8), bg=C_BG, fg="#888",
    ).pack(pady=(0, 2))

    lbl_cred = tk.Label(
        root, text="Desarrollado por: Aehorus en LinkedIn",
        font=("Segoe UI", 7, "italic"), bg=C_BG, fg="#b0b8c0", cursor="hand2",
    )
    lbl_cred.pack(pady=(0, 8))
    lbl_cred.bind(
        "<Button-1>",
        lambda _: __import__("webbrowser").open("https://www.linkedin.com/in/aehorus"),
    )

    def _on_tab_change(event):
        tab_idx = nb.index(nb.select())
        if tab_idx == 1:
            cargar_registros()

    nb.bind("<<NotebookTabChanged>>", _on_tab_change)

    def _inicio():
        modo_generador = mostrar_dialogo_inicio(root)
        nb.select(0 if modo_generador else 1)
        if not modo_generador:
            cargar_registros()

    root.after(100, _inicio)

    root.mainloop()


if __name__ == "__main__":
    main()