"""
tab_registro.py — Pestaña 2: Registro / Matriz de Constancias.
Búsqueda, ficha de detalle, y editor modal para actualizar registros.
"""

import datetime
import os
import tkinter as tk
from tkinter import messagebox, ttk

from config import (
    C_AZUL, C_VERDE, C_ROJO, C_ALERTA,
    FUENTE_SM, FILA_INICIO_DATOS,
    CAMPOS_EDITABLES, METODOS_ENTREGA, COLS_LISTA,
    rutas,
)
from excel_ops import (
    leer_todos_registros, actualizar_campos_en_excel,
)
from ui_widgets import (
    tip, hover,
    C_EXPEDIDO_BG, C_EXPEDIDO_FG,
    C_PENDIENTE_BG, C_PENDIENTE_FG,
    C_HOVER_GREEN,
)

_seleccionar_excel_cb = None


def set_seleccionar_excel_callback(cb):
    """Registra el callback para cambiar de Excel desde esta pestaña."""
    global _seleccionar_excel_cb
    _seleccionar_excel_cb = cb



_tab_frame       = None
_tree_lista      = None
_registros_cache = []
_registros_visibles = []
_sort_col_actual = "correlativo"
_sort_asc_actual = True



def construir_tab_registro(parent_notebook):
    """Construye la pestaña Registro/Matriz. Retorna el frame."""
    global _tab_frame, _tree_lista

    CT = "#f0f4f8"
    frame = tk.Frame(parent_notebook, bg=CT)
    _tab_frame = frame

    hdr = tk.Frame(frame, bg=C_AZUL, padx=14, pady=10)
    hdr.pack(fill="x")
    tk.Label(
        hdr, text="📋  REGISTRO / MATRIZ DE CONSTANCIAS",
        font=("Segoe UI", 12, "bold"), bg=C_AZUL, fg="white",
    ).pack(side="left")

    btn_reload = tk.Button(
        hdr, text="↺  Recargar Excel",
        font=("Segoe UI", 9, "bold"), bg="#2c5f8a", fg="white",
        relief="flat", padx=12, pady=4, cursor="hand2",
        command=cargar_registros,
    )
    btn_reload.pack(side="right", padx=(6, 0))
    hover(btn_reload, "#2c5f8a", "#1a3a5c")
    tip(btn_reload, "Volver a leer el archivo Excel.\n"
                    "Úsalo si alguien editó el Excel manualmente.")

    btn_xls = tk.Button(
        hdr, text="📊  Cambiar Excel",
        font=("Segoe UI", 9, "bold"), bg="#2c5f8a", fg="white",
        relief="flat", padx=12, pady=4, cursor="hand2",
        command=lambda: (_seleccionar_excel_cb(cargar_registros)
                         if _seleccionar_excel_cb else None),
    )
    btn_xls.pack(side="right", padx=4)
    hover(btn_xls, "#2c5f8a", "#1a3a5c")
    tip(btn_xls, "Seleccionar un archivo Excel diferente.")

    sf = tk.Frame(frame, bg="#dce8f5", padx=14, pady=8)
    sf.pack(fill="x")

    frame._lbl_total = tk.Label(
        sf, text="Total: —",
        font=("Segoe UI", 10, "bold"), bg="#dce8f5", fg=C_AZUL,
    )
    frame._lbl_pendientes = tk.Label(
        sf, text="Sin expedición: —",
        font=("Segoe UI", 10, "bold"), bg="#dce8f5", fg=C_ROJO,
    )
    frame._lbl_hoy = tk.Label(
        sf, text="Expedidos hoy: —",
        font=("Segoe UI", 10, "bold"), bg="#dce8f5", fg="#1b5e20",
    )
    frame._lbl_resultados = tk.Label(
        sf, text="",
        font=("Segoe UI", 9, "italic"), bg="#dce8f5", fg="#555",
    )
    for w in [frame._lbl_total, frame._lbl_pendientes, frame._lbl_hoy]:
        w.pack(side="left", padx=(0, 24))
    frame._lbl_resultados.pack(side="right")

    zona = tk.Frame(frame, bg=CT)
    zona.pack(fill="both", expand=True, padx=10, pady=(6, 4))
    zona.columnconfigure(0, weight=2, minsize=390)
    zona.columnconfigure(1, weight=3, minsize=420)
    zona.rowconfigure(0, weight=1)

    izq = tk.Frame(zona, bg=CT)
    izq.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
    izq.rowconfigure(1, weight=1)
    izq.columnconfigure(0, weight=1)

    _construir_panel_busqueda(izq, frame, CT)
    _construir_lista_resultados(izq, frame, CT)

    _construir_ficha(zona, frame)

    return frame



def _construir_panel_busqueda(parent, frame, CT):
    bp = tk.Frame(parent, bg="white", padx=14, pady=12, relief="solid", bd=1)
    bp.grid(row=0, column=0, sticky="ew", pady=(0, 8))
    bp.columnconfigure(1, weight=1)

    tk.Label(
        bp, text="🔍  BUSCAR REGISTRO",
        font=("Segoe UI", 10, "bold"), bg="white", fg=C_AZUL,
    ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))

    tk.Label(
        bp, text="Puedes buscar por uno o varios campos a la vez:",
        font=("Segoe UI", 8, "italic"), bg="white", fg="#666",
    ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(0, 6))

    frame._var_num    = tk.StringVar()
    frame._var_nombre = tk.StringVar()
    frame._var_dui    = tk.StringVar()

    for v in [frame._var_num, frame._var_nombre, frame._var_dui]:
        v.trace_add("write", lambda *_: _aplicar_busqueda(frame))

    def _fila_busq(row, icono, label, var, ancho, hint, tooltip_txt):
        tk.Label(
            bp, text=f"{icono}  {label}",
            font=("Segoe UI", 9, "bold"), bg="white", fg="#333", anchor="w",
        ).grid(row=row, column=0, sticky="w", pady=(0, 2))

        e = tk.Entry(
            bp, textvariable=var, font=("Segoe UI", 10),
            width=ancho, relief="solid", bd=1,
            fg="#111", insertbackground=C_AZUL,
        )
        e.grid(row=row + 1, column=0, columnspan=2, sticky="ew", pady=(0, 6), ipady=4)

        tk.Label(
            bp, text=f"  {hint}",
            font=("Segoe UI", 7, "italic"), bg="white", fg="#aaa",
        ).grid(row=row + 1, column=2, sticky="w")

        e.bind("<FocusIn>", lambda ev, w=e: w.config(bg="#f0f8ff"))
        e.bind("<FocusOut>", lambda ev, w=e: w.config(bg="white"))
        e.bind("<Return>", lambda ev: _seleccionar_primero_y_foco())
        e.bind("<Escape>", lambda ev: _limpiar_busqueda(frame))
        e.bind("<Down>", lambda ev: _foco_lista())
        tip(e, tooltip_txt)
        return e

    frame._e_num = _fila_busq(
        2, "🔢", "N° de constancia (exacto):",
        frame._var_num, 14, "ej: 222",
        "Escribe el número exacto de la constancia.\n"
        "Ejemplo: 222 → solo muestra el registro 222.",
    )
    frame._e_nombre = _fila_busq(
        4, "👤", "Nombre del solicitante:",
        frame._var_nombre, 22, "ej: García López",
        "Escribe una parte del nombre.\n"
        "Ejemplo: 'garcia' encuentra 'GARCIA LOPEZ, ANA'.\n"
        "Puedes usar varias palabras: 'ana garcia'.",
    )
    frame._e_dui = _fila_busq(
        6, "🪪", "Número de DUI:",
        frame._var_dui, 16, "ej: 02002291",
        "Escribe parte del DUI (solo números, sin guion).\n"
        "Ejemplo: '02002' encuentra '02002291-3'.",
    )

    btn_limpiar = tk.Button(
        bp, text="✖  Limpiar búsqueda",
        font=("Segoe UI", 9), bg="white", fg="#888",
        relief="solid", bd=1, padx=10, pady=3, cursor="hand2",
        command=lambda: _limpiar_busqueda(frame),
    )
    btn_limpiar.grid(row=8, column=0, columnspan=3, sticky="e", pady=(4, 0))
    hover(btn_limpiar, "white", "#f0f4f8")
    tip(btn_limpiar, "Borrar todos los campos de búsqueda\n"
                     "y mostrar todos los registros.")



def _construir_lista_resultados(parent, frame, CT):
    global _tree_lista

    lista_outer = tk.Frame(parent, bg=CT)
    lista_outer.grid(row=1, column=0, sticky="nsew")
    lista_outer.rowconfigure(1, weight=1)
    lista_outer.columnconfigure(0, weight=1)

    lhdr = tk.Frame(lista_outer, bg="#1a3a5c", padx=8, pady=5)
    lhdr.grid(row=0, column=0, columnspan=2, sticky="ew")
    tk.Label(
        lhdr, text="Resultados:",
        font=("Segoe UI", 9, "bold"), bg="#1a3a5c", fg="white",
    ).pack(side="left")
    frame._lbl_cont_lista = tk.Label(
        lhdr, text="—",
        font=("Segoe UI", 9, "bold"), bg="#1a3a5c", fg="#a8e6cf",
    )
    frame._lbl_cont_lista.pack(side="left", padx=(6, 0))
    tk.Label(
        lhdr, text="  ↑↓ para navegar  ·  Enter para editar",
        font=("Segoe UI", 7, "italic"), bg="#1a3a5c", fg="#8ab4cc",
    ).pack(side="right")

    cols = [c[0] for c in COLS_LISTA]
    _tree_lista = ttk.Treeview(
        lista_outer, columns=cols, show="headings",
        selectmode="browse", height=18,
    )

    sty = ttk.Style()
    sty.configure("Lista.Treeview", font=("Segoe UI", 10), rowheight=26)
    sty.configure(
        "Lista.Treeview.Heading",
        font=("Segoe UI", 9, "bold"),
        background="#e4ecf5", foreground=C_AZUL,
    )
    sty.map(
        "Lista.Treeview",
        background=[("selected", "#1a3a5c")],
        foreground=[("selected", "white")],
    )
    _tree_lista.configure(style="Lista.Treeview")

    for cid, head, w in COLS_LISTA:
        _tree_lista.heading(
            cid, text=head,
            command=lambda c=cid: _ordenar_lista(frame, c),
        )
        _tree_lista.column(cid, width=w, minwidth=40, stretch=(cid == "nombre"))

    _tree_lista.tag_configure("expedido", background=C_EXPEDIDO_BG, foreground=C_EXPEDIDO_FG)
    _tree_lista.tag_configure("pendiente", background=C_PENDIENTE_BG, foreground=C_PENDIENTE_FG)

    vsb = ttk.Scrollbar(lista_outer, orient="vertical", command=_tree_lista.yview)
    hsb = ttk.Scrollbar(lista_outer, orient="horizontal", command=_tree_lista.xview)
    _tree_lista.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    _tree_lista.grid(row=1, column=0, sticky="nsew")
    vsb.grid(row=1, column=1, sticky="ns")
    hsb.grid(row=2, column=0, sticky="ew")

    _tree_lista.bind(
        "<<TreeviewSelect>>",
        lambda e: frame.after(10, lambda: _mostrar_ficha(frame)),
    )
    _tree_lista.bind("<Up>", lambda e: frame.after(20, lambda: _mostrar_ficha(frame)))
    _tree_lista.bind("<Down>", lambda e: frame.after(20, lambda: _mostrar_ficha(frame)))
    _tree_lista.bind("<Double-1>", lambda e: _abrir_editor(frame))
    _tree_lista.bind("<Return>", lambda e: _abrir_editor(frame))

    tip(_tree_lista,
        "Lista de registros encontrados.\n"
        "Haz clic en un registro para ver su información completa.\n"
        "Doble clic o Enter para editarlo.")



def _construir_ficha(zona, frame):
    der = tk.Frame(zona, bg="white", relief="solid", bd=1)
    der.grid(row=0, column=1, sticky="nsew")
    der.rowconfigure(1, weight=1)
    der.columnconfigure(0, weight=1)

    fhdr = tk.Frame(der, bg=C_AZUL, padx=14, pady=10)
    fhdr.grid(row=0, column=0, columnspan=2, sticky="ew")
    tk.Label(
        fhdr, text="📄  Información completa del registro",
        font=("Segoe UI", 10, "bold"), bg=C_AZUL, fg="white",
    ).pack(anchor="w")
    frame._lbl_ficha_hint = tk.Label(
        fhdr,
        text="← Haz clic en un registro de la lista para ver su información aquí",
        font=("Segoe UI", 8, "italic"), bg=C_AZUL, fg="#a8c8e8",
    )
    frame._lbl_ficha_hint.pack(anchor="w")

    ficha_canvas = tk.Canvas(der, bg="white", highlightthickness=0)
    ficha_canvas.grid(row=1, column=0, sticky="nsew")
    vsb_f = ttk.Scrollbar(der, orient="vertical", command=ficha_canvas.yview)
    vsb_f.grid(row=1, column=1, sticky="ns")
    ficha_canvas.configure(yscrollcommand=vsb_f.set)

    ficha_body = tk.Frame(ficha_canvas, bg="white", padx=18, pady=14)
    _fwin = ficha_canvas.create_window((0, 0), window=ficha_body, anchor="nw")
    ficha_body.bind(
        "<Configure>",
        lambda e: ficha_canvas.configure(scrollregion=ficha_canvas.bbox("all")),
    )
    ficha_canvas.bind(
        "<Configure>",
        lambda e: ficha_canvas.itemconfig(_fwin, width=e.width),
    )

    frame._ficha_body = ficha_body
    frame._ficha_widgets = {}
    frame._ficha_actual = None

    SECCIONES = [
        ("🪪  IDENTIFICACIÓN", None),
        ("N° de constancia", "correlativo"),
        ("Nombre del solicitante", "nombre"),
        ("Documento (DUI)", "dui"),
        ("Destinatario", "destinatario"),
        ("📅  FECHAS", None),
        ("Fecha de solicitud", "fecha_solicitud"),
        ("Ingreso a Secretaría General", "fecha_ingreso"),
        ("Fecha de expedición", "fecha_expedicion"),
        ("Fecha de entrega o envío", "fecha_entrega"),
        ("📦  ENTREGA", None),
        ("Método de entrega", "metodo"),
        ("Observaciones", "observaciones"),
    ]

    for etiq, campo in SECCIONES:
        if campo is None:
            sec_f = tk.Frame(ficha_body, bg="#e8f0f8", padx=8, pady=4)
            sec_f.pack(fill="x", pady=(12, 4))
            tk.Label(
                sec_f, text=etiq,
                font=("Segoe UI", 9, "bold"), bg="#e8f0f8", fg=C_AZUL,
            ).pack(anchor="w")
        else:
            fila = tk.Frame(ficha_body, bg="white", pady=2)
            fila.pack(fill="x")
            fila.columnconfigure(1, weight=1)
            tk.Label(
                fila, text=etiq + ":",
                font=("Segoe UI", 9), bg="white", fg="#666",
                width=24, anchor="w",
            ).grid(row=0, column=0, sticky="nw", padx=(4, 8))
            lv = tk.Label(
                fila, text="—",
                font=("Segoe UI", 10, "bold"), bg="white", fg="#222",
                wraplength=280, justify="left", anchor="w",
            )
            lv.grid(row=0, column=1, sticky="w")
            frame._ficha_widgets[campo] = lv

    fbot = tk.Frame(der, bg="#eef4f0", padx=14, pady=14)
    fbot.grid(row=2, column=0, columnspan=2, sticky="ew")

    frame._lbl_estado_ficha = tk.Label(
        fbot, text="",
        font=("Segoe UI", 10, "bold"), bg="#eef4f0",
    )
    frame._lbl_estado_ficha.pack(pady=(0, 10))

    frame._btn_editar = tk.Button(
        fbot, text="✏️   EDITAR ESTE REGISTRO",
        font=("Segoe UI", 11, "bold"), bg=C_VERDE, fg="white",
        relief="flat", padx=26, pady=10, cursor="hand2",
        state="disabled",
        command=lambda: _abrir_editor(frame),
    )
    frame._btn_editar.pack()
    hover(frame._btn_editar, C_VERDE, C_HOVER_GREEN)
    tip(frame._btn_editar,
        "Abre el formulario de edición para actualizar\n"
        "las fechas, método y observaciones de este registro.")

    tk.Label(
        fbot,
        text="También puedes hacer doble clic en la lista  ·  o presionar Enter",
        font=("Segoe UI", 8, "italic"), bg="#eef4f0", fg="#999",
    ).pack(pady=(8, 0))



def cargar_registros():
    """Lee los registros del Excel y refresca la lista."""
    global _registros_cache, _registros_visibles
    _registros_cache = leer_todos_registros()
    _registros_visibles = list(_registros_cache)
    _actualizar_estadisticas()
    _poblar_lista(_registros_cache)
    _limpiar_ficha()


def _actualizar_estadisticas():
    if not _tab_frame:
        return
    total = len(_registros_cache)
    pend = sum(1 for r in _registros_cache if not r["fecha_expedicion"])
    hoy = datetime.datetime.now().strftime("%d/%m/%Y")
    hoy_c = sum(1 for r in _registros_cache if r["fecha_expedicion"] == hoy)
    _tab_frame._lbl_total.config(text=f"📊 Total: {total}")
    _tab_frame._lbl_pendientes.config(
        text=f"⏳ Sin expedición: {pend}",
        fg=C_ROJO if pend else "#888",
    )
    _tab_frame._lbl_hoy.config(
        text=f"✅ Expedidos hoy: {hoy_c}",
        fg="#1b5e20" if hoy_c else "#888",
    )


def _poblar_lista(registros):
    """Llena el Treeview. iid = correlativo (str) para lookup O(1)."""
    global _registros_visibles
    _registros_visibles = registros
    if not _tree_lista:
        return
    _tree_lista.delete(*_tree_lista.get_children())

    for r in registros:
        estado = "✅ Expedido" if r["fecha_expedicion"] else "⏳ Pendiente"
        tag = "expedido" if r["fecha_expedicion"] else "pendiente"
        _tree_lista.insert(
            "", "end", iid=r["correlativo"],
            values=(r["correlativo"], r["nombre"], r["dui"], estado),
            tags=(tag,),
        )

    if _tab_frame:
        vis = len(registros)
        tot = len(_registros_cache)
        _tab_frame._lbl_cont_lista.config(text=f"{vis} registro(s)")
        _tab_frame._lbl_resultados.config(
            text="" if vis == tot else f"Filtrando: {vis} de {tot} registros",
        )



def _aplicar_busqueda(frame):
    """Filtro AND tri-campo. N°=exacto, Nombre=fragmento(s), DUI=dígitos parcial."""
    t_num    = frame._var_num.get().strip()
    t_nombre = frame._var_nombre.get().strip().lower()
    t_dui    = frame._var_dui.get().strip().replace("-", "").replace(" ", "")

    if not t_num and not t_nombre and not t_dui:
        _poblar_lista(_registros_cache)
        _limpiar_ficha()
        return

    resultados = []
    for r in _registros_cache:
        if t_num and r["correlativo"] != t_num:
            continue
        if t_nombre:
            nombre_l = r["nombre"].lower()
            if not all(frag in nombre_l for frag in t_nombre.split()):
                continue
        if t_dui and t_dui.isdigit():
            dui_dig = "".join(filter(str.isdigit, r["dui"]))
            if t_dui not in dui_dig:
                continue
        resultados.append(r)

    _poblar_lista(resultados)

    if not resultados:
        _mostrar_mensaje_vacio(frame, t_num, t_nombre, t_dui)
    else:
        _limpiar_ficha()
        if len(resultados) == 1:
            corr = resultados[0]["correlativo"]
            _tree_lista.selection_set(corr)
            _tree_lista.see(corr)
            _mostrar_ficha(frame)


def _mostrar_mensaje_vacio(frame, t_num, t_nombre, t_dui):
    """Feedback útil cuando la búsqueda no da resultados."""
    _limpiar_ficha()
    if not _tab_frame:
        return

    if t_num and not t_nombre and not t_dui:
        try:
            num = int(t_num)
            from openpyxl import load_workbook
            if os.path.exists(rutas.excel):
                wb = load_workbook(rutas.excel, read_only=True, data_only=True)
                ws = wb.active
                for row in ws.iter_rows(min_row=FILA_INICIO_DATOS, min_col=1, max_col=2):
                    try:
                        if int(float(str(row[0].value).strip())) == num:
                            nombre_val = row[1].value
                            if nombre_val is None or str(nombre_val).strip() in ("", "None"):
                                _actualizar_estado_ficha(
                                    frame,
                                    f"⚠️  El N° {t_num} existe en el registro pero\n"
                                    f"aún no tiene datos (está reservado, no registrado).",
                                    C_ALERTA,
                                )
                                wb.close()
                                return
                    except (TypeError, ValueError):
                        pass
                wb.close()
        except (ValueError, ImportError, Exception):
            pass

    partes = []
    if t_num:
        partes.append(f"N° exacto = {t_num}")
    if t_nombre:
        partes.append(f'Nombre contiene "{t_nombre}"')
    if t_dui:
        partes.append(f'DUI contiene "{t_dui}"')

    msg = "No se encontraron registros con:\n  " + "\n  ".join(partes)
    msg += "\n\nSugerencias:\n"
    if t_num:
        msg += f"  • Verifica que el número {t_num} ya esté registrado\n"
        msg += f"    (los registros van del 1 al {len(_registros_cache)})\n"
    if t_nombre:
        msg += "  • Prueba con solo el apellido o el primer nombre\n"
        msg += "  • El nombre se guarda en mayúsculas\n"
    if t_dui:
        msg += "  • Escribe solo números, sin guion\n"
        msg += "  • Prueba con menos dígitos\n"

    _actualizar_estado_ficha(frame, msg, C_ROJO)


def _actualizar_estado_ficha(frame, mensaje, color):
    if not _tab_frame:
        return
    _tab_frame._lbl_ficha_hint.config(
        text=mensaje, fg=color, font=("Segoe UI", 9),
        wraplength=380, justify="left",
    )
    for lv in _tab_frame._ficha_widgets.values():
        lv.config(text="", fg="white")
    _tab_frame._ficha_actual = None
    _tab_frame._lbl_estado_ficha.config(text="")
    _tab_frame._btn_editar.config(state="disabled")


def _limpiar_busqueda(frame):
    frame._var_num.set("")
    frame._var_nombre.set("")
    frame._var_dui.set("")
    _poblar_lista(_registros_cache)
    _limpiar_ficha()


def _seleccionar_primero_y_foco():
    items = _tree_lista.get_children()
    if items:
        _tree_lista.selection_set(items[0])
        _tree_lista.focus(items[0])
        _tree_lista.see(items[0])
        _tree_lista.focus_set()
        if _tab_frame:
            _mostrar_ficha(_tab_frame)


def _foco_lista():
    _tree_lista.focus_set()
    items = _tree_lista.get_children()
    if items and not _tree_lista.selection():
        _tree_lista.selection_set(items[0])
        _tree_lista.focus(items[0])



def _limpiar_ficha():
    if not _tab_frame:
        return
    for lv in _tab_frame._ficha_widgets.values():
        lv.config(text="—", fg="#ccc", font=("Segoe UI", 10))
    _tab_frame._ficha_actual = None
    _tab_frame._lbl_ficha_hint.config(
        text="← Haz clic en un registro de la lista para ver su información aquí",
        fg="#a8c8e8", font=("Segoe UI", 8, "italic"), wraplength=400,
    )
    _tab_frame._lbl_estado_ficha.config(text="")
    _tab_frame._btn_editar.config(state="disabled")


def _mostrar_ficha(frame):
    sel = _tree_lista.selection()
    if not sel:
        return
    corr_iid = sel[0]
    registro = next(
        (r for r in _registros_visibles if r["correlativo"] == corr_iid), None,
    )
    if not registro:
        return

    frame._ficha_actual = registro
    frame._lbl_ficha_hint.config(
        text=f"Registro N° {registro['correlativo']}  ·  {registro['nombre'][:45]}",
        fg="white", font=("Segoe UI", 8, "bold"),
    )

    ESTILOS = {
        "correlativo": ("#1a3a5c", ("Segoe UI", 12, "bold")),
        "nombre": ("#111", ("Segoe UI", 11, "bold")),
        "fecha_expedicion": (
            "#1b5e20" if registro["fecha_expedicion"] else C_ROJO,
            ("Segoe UI", 10, "bold"),
        ),
    }

    for campo, lv in frame._ficha_widgets.items():
        val = registro.get(campo, "") or "—"
        fg, font = ESTILOS.get(campo, ("#222", ("Segoe UI", 10)))
        lv.config(text=val, fg=fg, font=font)

    if registro["fecha_expedicion"]:
        frame._lbl_estado_ficha.config(
            text=f"✅  Expedida el {registro['fecha_expedicion']}",
            fg="#1b5e20", bg="#eef4f0",
        )
    else:
        frame._lbl_estado_ficha.config(
            text="⚠️  Aún no tiene fecha de expedición registrada",
            fg=C_ALERTA, bg="#eef4f0",
        )

    frame._btn_editar.config(state="normal")



def _ordenar_lista(frame, col):
    global _sort_col_actual, _sort_asc_actual
    if _sort_col_actual == col:
        _sort_asc_actual = not _sort_asc_actual
    else:
        _sort_col_actual = col
        _sort_asc_actual = True

    def key(r):
        if col == "estado":
            return (0 if r["fecha_expedicion"] else 1)
        v = r.get(col, "")
        try:
            return (0, int(v))
        except (ValueError, TypeError):
            return (1, str(v).lower())

    _registros_visibles.sort(key=key, reverse=not _sort_asc_actual)
    for cid, head, _ in COLS_LISTA:
        arrow = (" ▲" if _sort_asc_actual else " ▼") if cid == _sort_col_actual else ""
        _tree_lista.heading(cid, text=head + arrow)
    _poblar_lista(_registros_visibles)



def _abrir_editor(frame):
    if not frame._ficha_actual:
        sel = _tree_lista.selection()
        if not sel:
            messagebox.showinfo(
                "Ningún registro seleccionado",
                "Para editar un registro:\n\n"
                "  1. Busca la persona por nombre, DUI o N°\n"
                "  2. Haz clic en su nombre en la lista\n"
                "  3. Verifica que sea la persona correcta en la ficha\n"
                "  4. Presiona el botón EDITAR",
            )
            return
        _mostrar_ficha(frame)
    if not frame._ficha_actual:
        return
    _ventana_editor(frame._ficha_actual)


def _ventana_editor(registro):
    v = tk.Toplevel()
    v.title(f"Editar Registro N° {registro['correlativo']} — {registro['nombre'][:30]}")
    v.configure(bg="white")
    v.resizable(False, False)
    v.grab_set()
    v.focus_set()
    ww, wh = 660, 610
    v.geometry(
        f"{ww}x{wh}+"
        f"{int((v.winfo_screenwidth() - ww) / 2)}+"
        f"{int((v.winfo_screenheight() - wh) / 2)}"
    )

    # Header
    hdr = tk.Frame(v, bg=C_AZUL, padx=18, pady=14)
    hdr.pack(fill="x")
    tk.Label(
        hdr,
        text=f"✏️   Editar Registro  —  Constancia N° {registro['correlativo']}",
        font=("Segoe UI", 12, "bold"), bg=C_AZUL, fg="white",
    ).pack(anchor="w")
    estado_txt = (
        "✅ Este registro ya tiene expedición registrada"
        if registro["fecha_expedicion"]
        else "⚠️  Este registro aún no tiene fecha de expedición"
    )
    estado_col = "#a8e6cf" if registro["fecha_expedicion"] else "#ffe082"
    tk.Label(
        hdr, text=estado_txt,
        font=("Segoe UI", 9, "italic"), bg=C_AZUL, fg=estado_col,
    ).pack(anchor="w")

    id_frame = tk.Frame(v, bg="#e8f0f8", padx=18, pady=10)
    id_frame.pack(fill="x")
    tk.Label(
        id_frame, text="INFORMACIÓN DEL SOLICITANTE (solo lectura):",
        font=("Segoe UI", 8, "bold"), bg="#e8f0f8", fg="#555",
    ).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 6))
    id_frame.columnconfigure(1, weight=1)
    id_frame.columnconfigure(3, weight=1)

    def id_lbl(r, co, etiq, campo):
        tk.Label(
            id_frame, text=etiq,
            font=("Segoe UI", 9, "bold"), bg="#e8f0f8", fg="#555",
        ).grid(row=r+1, column=co, sticky="w", padx=(0, 6), pady=2)
        tk.Label(
            id_frame, text=registro.get(campo, "") or "—",
            font=("Segoe UI", 10, "bold"), bg="#e8f0f8", fg="#1a3a5c",
            wraplength=260,
        ).grid(row=r+1, column=co + 1, sticky="w", pady=2)

    id_lbl(0, 0, "Nombre:", "nombre")
    id_lbl(0, 2, "DUI:", "dui")
    id_lbl(1, 0, "Destinatario:", "destinatario")

    tk.Frame(v, height=2, bg=C_AZUL).pack(fill="x")
    tk.Label(
        v, text="  DATOS A ACTUALIZAR:",
        font=("Segoe UI", 9, "bold"), bg="#f4f6f9", fg=C_VERDE, anchor="w",
    ).pack(fill="x", padx=0, pady=0, ipadx=18, ipady=6)

    cuerpo = tk.Frame(v, bg="white", padx=18, pady=8)
    cuerpo.pack(fill="both", expand=True)
    cuerpo.columnconfigure(1, weight=1)
    cuerpo.columnconfigure(3, weight=1)

    widgets = {}
    fechas = [(c, e, t) for c, e, t in CAMPOS_EDITABLES if t == "fecha"]

    def _campo_fecha(gr, gc, campo, etiq):
        val = registro.get(campo, "")
        tk.Label(
            cuerpo, text=etiq + ":",
            font=("Segoe UI", 9), bg="white", fg="#444", anchor="e",
        ).grid(row=gr, column=gc, sticky="e", pady=6, padx=(0, 8))
        frm = tk.Frame(cuerpo, bg="white")
        frm.grid(row=gr, column=gc + 1, sticky="w", pady=6, padx=(0, 12))

        e = tk.Entry(frm, font=("Segoe UI", 10), width=11, relief="solid", bd=1)
        e.insert(0, val)
        e.pack(side="left")
        e.bind("<FocusIn>", lambda ev, w=e: w.config(bg="#f0f8ff"))
        e.bind("<FocusOut>", lambda ev, w=e: w.config(bg="white"))

        btn_h = tk.Button(
            frm, text="📅 Hoy",
            font=("Segoe UI", 8, "bold"), bg="#dce5f0", fg=C_AZUL,
            relief="flat", padx=6, cursor="hand2",
            command=lambda w=e: [
                w.delete(0, tk.END),
                w.insert(0, datetime.datetime.now().strftime("%d/%m/%Y")),
            ],
        )
        btn_h.pack(side="left", padx=(6, 2))
        hover(btn_h, "#dce5f0", "#b8cfe8")
        tip(btn_h, f"Poner la fecha de hoy en '{etiq}'.")

        btn_x = tk.Button(
            frm, text="✖",
            font=("Segoe UI", 8), bg="white", fg="#ccc",
            relief="flat", cursor="hand2",
            command=lambda w=e: w.delete(0, tk.END),
        )
        btn_x.pack(side="left")
        hover(btn_x, "white", "#fee")
        tip(btn_x, "Borrar esta fecha.")
        return e

    for i, (campo, etiq, _) in enumerate(fechas):
        gr = i // 2
        gc = (i % 2) * 2
        widgets[campo] = _campo_fecha(gr, gc, campo, etiq)

    r_m = len(fechas) // 2 + (1 if len(fechas) % 2 else 0)
    tk.Label(
        cuerpo, text="Método de entrega:",
        font=("Segoe UI", 9), bg="white", fg="#444", anchor="e",
    ).grid(row=r_m, column=0, sticky="e", pady=6, padx=(0, 8))
    cb = ttk.Combobox(
        cuerpo, values=METODOS_ENTREGA,
        font=("Segoe UI", 10), width=28, state="normal",
    )
    cb.set(registro.get("metodo", ""))
    cb.grid(row=r_m, column=1, columnspan=3, sticky="w", pady=6)
    tip(cb, "Selecciona cómo se entregó o enviará la constancia.")
    widgets["metodo"] = cb

    r_o = r_m + 1
    tk.Label(
        cuerpo, text="Observaciones:",
        font=("Segoe UI", 9), bg="white", fg="#444", anchor="ne",
    ).grid(row=r_o, column=0, sticky="ne", pady=8, padx=(0, 8))
    e_obs = tk.Entry(
        cuerpo, font=("Segoe UI", 10), width=52, relief="solid", bd=1,
    )
    e_obs.insert(0, registro.get("observaciones", ""))
    e_obs.grid(row=r_o, column=1, columnspan=3, sticky="ew", pady=8)
    e_obs.bind("<FocusIn>", lambda e: e_obs.config(bg="#f0f8ff"))
    e_obs.bind("<FocusOut>", lambda e: e_obs.config(bg="white"))
    tip(e_obs, "Notas o aclaraciones sobre esta constancia.")
    widgets["observaciones"] = e_obs

    tk.Frame(v, height=2, bg="#c8d6e8").pack(fill="x")
    bar = tk.Frame(v, bg="#f4f6f9", pady=12, padx=18)
    bar.pack(fill="x")

    lbl_msg = tk.Label(bar, text="", font=("Segoe UI", 10), bg="#f4f6f9")
    lbl_msg.pack(side="bottom", pady=(6, 0))

    def _guardar():
        campos_vals = {}
        for campo, etiq, tipo in CAMPOS_EDITABLES:
            w = widgets.get(campo)
            if w is None:
                continue
            val = w.get().strip()
            if tipo == "fecha" and val:
                try:
                    datetime.datetime.strptime(val, "%d/%m/%Y")
                except ValueError:
                    messagebox.showwarning(
                        "Formato de fecha incorrecto",
                        f"La fecha en '{etiq}' no es válida:\n\n"
                        f"  Escribiste: {val}\n"
                        f"  Formato correcto: DD/MM/AAAA\n\n"
                        f"  Ejemplo: 19/03/2026",
                    )
                    widgets[campo].focus_set()
                    return
            campos_vals[campo] = val

        lineas = []
        etiq_map = {c: e for c, e, _ in CAMPOS_EDITABLES}
        for campo, val in campos_vals.items():
            if val:
                lineas.append(f"  ✔  {etiq_map.get(campo, campo)}: {val}")
            else:
                lineas.append(f"  —  {etiq_map.get(campo, campo)}: (se dejará vacío)")

        resumen = "\n".join(lineas) if lineas else "  (ningún campo con valor)"

        if not messagebox.askyesno(
            "¿Confirmar los cambios?",
            f"Vas a actualizar el registro:\n"
            f"  N° {registro['correlativo']} — {registro['nombre']}\n\n"
            f"Con los siguientes valores:\n"
            f"{resumen}\n\n"
            f"¿Deseas guardar estos cambios?",
            icon="question",
        ):
            return

        try:
            corr_num = int(registro["correlativo"])
        except ValueError:
            messagebox.showerror("Error interno", "El número de constancia no es válido.")
            return

        try:
            actualizar_campos_en_excel(corr_num, campos_vals)
        except IOError:
            messagebox.showwarning(
                "Archivo Excel en uso",
                "No se pudo guardar porque el archivo Excel\n"
                "está abierto en Excel u otra aplicación.\n\n"
                "Por favor:\n"
                "  1. Cierra el archivo Excel\n"
                "  2. Vuelve a intentarlo",
            )
            return
        except Exception as e:
            messagebox.showerror("Error al guardar", str(e))
            return

        for lst in [_registros_cache, _registros_visibles]:
            for r in lst:
                if r["correlativo"] == registro["correlativo"]:
                    r.update(campos_vals)
                    break

        _poblar_lista(_registros_visibles)
        _actualizar_estadisticas()

        if _tab_frame:
            _tab_frame._ficha_actual = next(
                (r for r in _registros_visibles
                 if r["correlativo"] == registro["correlativo"]),
                None,
            )
            if _tab_frame._ficha_actual:
                _mostrar_ficha(_tab_frame)

        lbl_msg.config(text="✅  ¡Guardado correctamente en el Excel!", fg=C_VERDE)
        v.after(1800, v.destroy)

    btn_save = tk.Button(
        bar, text="💾   GUARDAR CAMBIOS",
        font=("Segoe UI", 11, "bold"), bg=C_VERDE, fg="white",
        relief="flat", padx=24, pady=9, cursor="hand2",
        command=_guardar,
    )
    btn_save.pack(side="left", padx=(0, 12))
    hover(btn_save, C_VERDE, C_HOVER_GREEN)
    tip(btn_save, "Guardar los cambios en el archivo Excel.")

    btn_cancel = tk.Button(
        bar, text="Cancelar",
        font=("Segoe UI", 10), bg="#ecf0f1", fg="#555",
        relief="flat", padx=18, pady=9, cursor="hand2",
        command=v.destroy,
    )
    btn_cancel.pack(side="left")
    hover(btn_cancel, "#ecf0f1", "#d5dbdb")
    tip(btn_cancel, "Cerrar sin guardar ningún cambio.")
