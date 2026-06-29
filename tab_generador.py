"""
tab_generador.py — Pestaña 1: Generador de Constancias.
Contiene la construcción de la UI del formulario y la lógica de generación.
"""

import datetime
import os
import tkinter as tk
from tkinter import messagebox, ttk, filedialog

from config import (
    C_AZUL, C_VERDE, C_BG, C_BG2, C_ACCENT, C_ALERTA,
    FUENTE, FUENTE_BOLD, FUENTE_SM,
    SALIDA, VERIFICACION_ONLINE, rutas,
)
from utils import (
    validar_y_formatear_dui, fecha_en_letras,
    obtener_token_verificacion, construir_url_qr,
)
from excel_ops import (
    obtener_siguiente_correlativo, registrar_expedicion_en_excel,
    crear_nuevo_excel,
)
from docx_gen import generar_docx
from google_sync import registrar_en_google
from dialogs import mostrar_exito
from ui_widgets import tip, hover



class _Estado:
    """Almacena referencias a los widgets del formulario."""
    root = None
    entry_nombre = None
    entry_dui = None
    entry_institucion = None
    entry_justificacion = None
    entry_referencia = None
    combo_tipo_doc = None
    combo_genero = None
    combo_tramite = None
    combo_proceso = None
    combo_res_sancion = None
    combo_res_proceso = None
    combo_estado_proceso = None
    combo_resultado_fenecido = None
    correlativo_var = None
    btn_generar = None
    lbl_plantilla_activa = None
    lbl_excel_activo = None
    lbl_justif = None
    lbl_institucion = None
    lbl_referencia = None
    lbl_estado_proceso = None
    lbl_resultado_fenecido = None
    lbl_res_sancion = None
    lbl_res_proceso = None
    on_constancia_generada = None  # callback para refrescar tab registro

st = _Estado()



def seleccionar_plantilla():
    """Abre diálogo para seleccionar un archivo de plantilla Word."""
    ruta = filedialog.askopenfilename(
        title="Seleccionar plantilla",
        filetypes=[("Documentos Word", "*.docx"), ("Todos los archivos", "*.*")],
    )
    if ruta:
        rutas.plantilla = ruta
        st.lbl_plantilla_activa.config(
            text=f"📄 {os.path.basename(ruta)}", fg=C_VERDE,
        )
        _refrescar_correlativo()


def seleccionar_excel(callback=None):
    """Abre diálogo para seleccionar un archivo Excel de registro."""
    ruta = filedialog.askopenfilename(
        title="Seleccionar registro Excel",
        filetypes=[("Excel", "*.xlsx *.xls"), ("Todos los archivos", "*.*")],
    )
    if ruta:
        rutas.excel = ruta
        if st.lbl_excel_activo:
            st.lbl_excel_activo.config(
                text=f"📊 {os.path.basename(ruta)}", fg=C_VERDE,
            )
        _refrescar_correlativo()
        if callback:
            callback()


def crear_excel_nuevo():
    """Abre diálogo para crear un nuevo Excel de registro vacío."""
    ruta = filedialog.asksaveasfilename(
        title="Guardar nuevo registro Excel",
        defaultextension=".xlsx",
        filetypes=[("Excel", "*.xlsx")],
        initialfile="Registro de constancias 2026.xlsx",
    )
    if ruta:
        crear_nuevo_excel(ruta)
        rutas.excel = ruta
        if st.lbl_excel_activo:
            st.lbl_excel_activo.config(
                text=f"📊 {os.path.basename(ruta)} (nuevo)", fg=C_VERDE,
            )
        st.correlativo_var.set("1")
        messagebox.showinfo(
            "Excel creado",
            f"Nuevo registro creado:\n{os.path.basename(ruta)}\n\n"
            "El correlativo iniciará en 1.",
        )


def _refrescar_correlativo():
    """Recalcula el siguiente correlativo basado en el Excel activo."""
    try:
        st.correlativo_var.set(str(obtener_siguiente_correlativo()))
    except Exception:
        st.correlativo_var.set("1")



def limiting_dui(P):
    """Valida la entrada del campo DUI (solo dígitos, máx 9)."""
    if st.combo_tipo_doc.get() == "DUI":
        return len(P) <= 9 and (P == "" or P.isdigit())
    return True


def toggle_justificacion(*_):
    """Habilita/deshabilita campos dependientes de resultados positivos."""
    activo_sancion = st.combo_res_sancion.get().startswith("Positivo")
    activo_proceso = st.combo_res_proceso.get().startswith("Positivo")
    activo_cualquiera = activo_sancion or activo_proceso

    # Lógica para proceso positivo
    if activo_proceso:
        if st.combo_estado_proceso:
            st.combo_estado_proceso.config(state="readonly")
            st.lbl_estado_proceso.config(fg="black")
            if not st.combo_estado_proceso.get():
                st.combo_estado_proceso.set("En trámite")
            
            es_fenecido = (st.combo_estado_proceso.get() == "Fenecido")
            st.combo_resultado_fenecido.config(state="readonly" if es_fenecido else "disabled")
            st.lbl_resultado_fenecido.config(fg="black" if es_fenecido else "gray")
            if not es_fenecido:
                st.combo_resultado_fenecido.set("")
            elif es_fenecido and not st.combo_resultado_fenecido.get():
                st.combo_resultado_fenecido.set("Sin lugar a la apertura del procedimiento")
    else:
        if st.combo_estado_proceso:
            st.combo_estado_proceso.config(state="disabled")
            st.lbl_estado_proceso.config(fg="gray")
            st.combo_estado_proceso.set("")
            st.combo_resultado_fenecido.config(state="disabled")
            st.lbl_resultado_fenecido.config(fg="gray")
            st.combo_resultado_fenecido.set("")

    st.entry_justificacion.config(
        state="normal" if activo_cualquiera else "disabled",
        disabledbackground="#e0e0e0",
    )
    st.lbl_justif.config(fg="black" if activo_cualquiera else "gray")
    if not activo_cualquiera:
        st.entry_justificacion.delete(0, tk.END)
    # Campo de referencia
    if st.entry_referencia:
        st.entry_referencia.config(
            state="normal" if activo_cualquiera else "disabled",
            disabledbackground="#e0e0e0",
        )
        st.lbl_referencia.config(fg="black" if activo_cualquiera else "gray")
        if not activo_cualquiera:
            st.entry_referencia.delete(0, tk.END)


def toggle_ambitos(*_):
    """Habilita/deshabilita los combos de resultados según el ámbito de búsqueda."""
    ambito = st.combo_proceso.get()
    
    if ambito == "Solo Sanciones":
        st.combo_res_sancion.config(state="readonly")
        if st.lbl_res_sancion:
            st.lbl_res_sancion.config(fg="#333")
            
        st.combo_res_proceso.set("Negativo")
        st.combo_res_proceso.config(state="disabled")
        if st.lbl_res_proceso:
            st.lbl_res_proceso.config(fg="gray")
            
    elif ambito == "Solo Procedimientos":
        st.combo_res_sancion.set("Negativo")
        st.combo_res_sancion.config(state="disabled")
        if st.lbl_res_sancion:
            st.lbl_res_sancion.config(fg="gray")
            
        st.combo_res_proceso.config(state="readonly")
        if st.lbl_res_proceso:
            st.lbl_res_proceso.config(fg="#333")
            
    else:  # Ambos
        st.combo_res_sancion.config(state="readonly")
        if st.lbl_res_sancion:
            st.lbl_res_sancion.config(fg="#333")
            
        st.combo_res_proceso.config(state="readonly")
        if st.lbl_res_proceso:
            st.lbl_res_proceso.config(fg="#333")
            
    # Actualizar justificación y campos dependientes
    toggle_justificacion()


def toggle_institucion(*_):
    """Habilita/deshabilita el campo institución según tipo de trámite."""
    activo = st.combo_tramite.get() == "Para Institución"
    st.entry_institucion.config(
        state="normal" if activo else "disabled",
        disabledbackground="#e0e0e0",
    )
    st.lbl_institucion.config(fg="black" if activo else "gray")
    if not activo:
        st.entry_institucion.delete(0, tk.END)



def generar_constancia():
    """Valida el formulario, genera el DOCX, registra en Excel y Google."""
    nombre       = st.entry_nombre.get().strip().upper()
    dui          = st.entry_dui.get().strip()
    tipo_doc     = st.combo_tipo_doc.get()
    genero       = st.combo_genero.get()
    tipo_tramite = st.combo_tramite.get()
    proceso      = st.combo_proceso.get()
    institucion  = st.entry_institucion.get().strip()
    res_sancion  = st.combo_res_sancion.get()
    res_proceso  = st.combo_res_proceso.get()
    justif       = st.entry_justificacion.get().strip()

    if not os.path.exists(rutas.plantilla):
        messagebox.showerror(
            "Plantilla no encontrada",
            f"No se encontró:\n{rutas.plantilla}\n\n"
            "Use 'Buscar Plantilla' para seleccionar una.",
        )
        return
    if not nombre:
        messagebox.showwarning("Dato faltante", "Ingrese el nombre del solicitante.")
        return

    dui = validar_y_formatear_dui(dui, tipo_doc)
    if tipo_doc == "DUI" and dui:
        if len("".join(filter(str.isdigit, dui))) != 9:
            if not messagebox.askyesno(
                "DUI Inusual", f"El DUI ({dui}) no tiene 9 dígitos. ¿Continuar?"
            ):
                return

    if not genero:
        messagebox.showwarning("Dato faltante", "Seleccione el género.")
        return
    if not tipo_tramite:
        messagebox.showwarning("Dato faltante", "Seleccione el tipo de trámite.")
        return
    if tipo_tramite == "Para Institución" and not institucion:
        messagebox.showwarning("Dato faltante", "Ingrese el nombre de la institución.")
        return
    if not proceso:
        messagebox.showwarning("Dato faltante", "Seleccione el ámbito de búsqueda.")
        return

    try:
        correlativo = int(st.correlativo_var.get())
        if correlativo < 1:
            raise ValueError
    except (ValueError, TypeError):
        messagebox.showwarning(
            "Correlativo inválido",
            "El número de correlativo debe ser un entero mayor a 0.",
        )
        return

    referencia = st.entry_referencia.get().strip() if st.entry_referencia else ""
    res_sancion_val = st.combo_res_sancion.get()
    res_proceso_val = st.combo_res_proceso.get()
    estado_proceso = st.combo_estado_proceso.get() if st.combo_estado_proceso else ""
    resultado_fenecido = st.combo_resultado_fenecido.get() if st.combo_resultado_fenecido else ""
    es_h   = genero == "Señor"
    term   = "o" if es_h else "a"
    art    = "el" if es_h else "la"
    titulo = "señor" if es_h else "señora"

    etiqueta = {
        "DUI": "Documento Único de Identidad número",
        "Pasaporte": "Pasaporte número",
        "ID Migratorio": "carné de residencia número",
    }.get(tipo_doc, "documento número")
    texto_dui = f", con {etiqueta} {dui}," if dui else ","

    # Construir texto de conclusión si es procedimiento
    if estado_proceso == "Fenecido":
        tipo_proc_am = "un expediente fenecido tramitado en su contra"
        tipo_proc_so = "un expediente fenecido tramitado en contra de"
        if resultado_fenecido == "Improcedencia":
            concl = "de improcedencia"
        elif resultado_fenecido == "Inadmisibilidad":
            concl = "de inadmisibilidad"
        elif resultado_fenecido == "Sobreseimiento":
            concl = "de sobreseimiento"
        else:
            concl = "que declaró sin lugar la apertura del procedimiento"
        conclusion = f", el cual concluyó de manera anticipada con resolución {concl}."
    else:
        tipo_proc_am = "un procedimiento administrativo sancionador en trámite en su contra"
        tipo_proc_so = "un procedimiento administrativo sancionador en trámite en contra de"
        conclusion = "."

    if proceso == "Solo Procedimientos":
        if res_proceso_val == "Negativo":
            parrafo_cuerpo = (
                f"Se ha revisado minuciosamente la base de datos que lleva la "
                f"Unidad de Registro Legal, y se constató que "
                f"{art} {titulo} {nombre}{texto_dui} no tiene procedimientos "
                f"activos o fenecidos por infracciones a la Normativa de Conducta "
                f"Administrativa."
            )
        else:
            ref_txt = f", con referencia {referencia}" if referencia else ""
            parrafo_cuerpo = (
                f"Se ha revisado minuciosamente la base de datos que lleva la "
                f"Unidad de Registro Legal y se constató que "
                f"existe {tipo_proc_so} {art} "
                f"{titulo} {nombre}{texto_dui[:-1]}{ref_txt}{conclusion}"
            )
            if justif:
                parrafo_cuerpo = parrafo_cuerpo[:-1]  
                parrafo_cuerpo += f" {justif}" + (
                    "" if justif.endswith(".") else "."
                )

    elif proceso == "Solo Sanciones":
        if res_sancion_val == "Negativo":
            parrafo_cuerpo = (
                f"Se ha revisado minuciosamente el Registro de Sanciones "
                f"Administrativas, y se constató que "
                f"{art} {titulo} {nombre}{texto_dui} no ha sido "
                f"sancionad{term} por infracciones a la Normativa de Conducta "
                f"Administrativa."
            )
        else:
            ref_txt = f" referencia {referencia}" if referencia else ""
            justif_txt = f" {justif}" if justif else ""
            parrafo_cuerpo = (
                f"Según el Registro de Sanciones "
                f"Administrativas se constató que "
                f"{art} {titulo} {nombre}{texto_dui[:-1]} fue "
                f"sancionad{term} por este Organismo{justif_txt}, en el procedimiento "
                f"administrativo sancionador{ref_txt}."
            )
            justif = ""  
            if justif:
                parrafo_cuerpo = parrafo_cuerpo[:-1] 
                parrafo_cuerpo += f" {justif}" + (
                    "" if justif.endswith(".") else "."
                )

    else: 
        san_pos = res_sancion_val == "Positivo (Sancionado)"
        pro_pos = res_proceso_val == "Positivo (Con Procesos)"

        if not san_pos and not pro_pos:
            parrafo_cuerpo = (
                f"Se ha revisado minuciosamente el Registro de Sanciones "
                f"Administrativas y la base de datos que lleva la Unidad de "
                f"Registro Legal, y se constató que {art} {titulo} "
                f"{nombre}{texto_dui} no ha sido sancionad{term} por "
                f"infracciones a la Normativa de Conducta Administrativa, y que tampoco "
                f"tiene procedimientos activos o fenecidos por infracciones a "
                f"dicha normativa."
            )
        elif san_pos and pro_pos:
            ref_txt = f", con referencia {referencia}" if referencia else ""
            parrafo_cuerpo = (
                f"Se ha revisado minuciosamente el Registro de Sanciones "
                f"Administrativas y la base de datos que lleva la Unidad de "
                f"Registro Legal, y se constató que {art} {titulo} "
                f"{nombre}{texto_dui[:-1]}, ha sido sancionad{term} "
                f"por infracciones a la Normativa de Conducta Administrativa, y que "
                f"además existe {tipo_proc_am}{ref_txt}{conclusion}"
            )
            if justif:
                parrafo_cuerpo = parrafo_cuerpo[:-1]
                parrafo_cuerpo += f" {justif}" + (
                    "" if justif.endswith(".") else "."
                )
        elif san_pos:
            ref_txt = f", con referencia {referencia}," if referencia else ","
            parrafo_cuerpo = (
                f"Se ha revisado minuciosamente el Registro de Sanciones "
                f"Administrativas y la base de datos que lleva la Unidad de "
                f"Registro Legal, y se constató que {art} {titulo} "
                f"{nombre}{texto_dui[:-1]}{ref_txt} ha sido sancionad{term} "
                f"por infracciones a la Normativa de Conducta Administrativa, aunque no "
                f"tiene procedimientos activos o fenecidos por infracciones a "
                f"dicha normativa."
            )
            if justif:
                parrafo_cuerpo = parrafo_cuerpo[:-1]
                parrafo_cuerpo += f" {justif}" + (
                    "" if justif.endswith(".") else "."
                )
        else:
            ref_txt = f", con referencia {referencia}" if referencia else ""
            parrafo_cuerpo = (
                f"Se ha revisado minuciosamente el Registro de Sanciones "
                f"Administrativas y la base de datos que lleva la Unidad de "
                f"Registro Legal, y se constató que {art} {titulo} "
                f"{nombre}{texto_dui} no ha sido sancionad{term} por "
                f"infracciones a la Normativa de Conducta Administrativa, pero existe "
                f"{tipo_proc_am}{ref_txt}{conclusion}"
            )
            if justif:
                parrafo_cuerpo = parrafo_cuerpo[:-1]
                parrafo_cuerpo += f" {justif}" + (
                    "" if justif.endswith(".") else "."
                )

    hoy         = datetime.datetime.now()
    fecha_str   = fecha_en_letras(hoy)
    fecha_corta = hoy.strftime("%d/%m/%Y")
    codigo      = f"CONST-QR-{correlativo}-2026"
    hash_doc    = obtener_token_verificacion(dui, correlativo)
    url_qr      = construir_url_qr(correlativo, hash_doc)

    preambulo = (
        f"Y para ser presentada a {institucion}"
        if tipo_tramite == "Para Institución" and institucion
        else "Y a petición de parte interesada para efectos de uso personal"
    )
    parrafo_extension = (
        f"{preambulo}, se extiende la presente constancia. San Salvador, a los {fecha_str}."
    )

    contexto = {
        "codigo": codigo,
        "nombre_archivo": nombre.replace(" ", "_")[:40],
        "reemplazos_xml": {
            "CODIGO_CORRELATIVO": codigo,
            "PARRAFO_CUERPO": parrafo_cuerpo,
            "PARRAFO_EXTENSION": parrafo_extension,
            "METODO_ENTREGA": "",
        },
    }

    st.btn_generar.config(state="disabled", text="Generando...")
    st.root.update()

    try:
        ruta = generar_docx(contexto, url_qr)
    except Exception as e:
        messagebox.showerror("Error al generar documento", str(e))
        st.btn_generar.config(state="normal", text="⚡  GENERAR CONSTANCIA")
        return
    finally:
        st.btn_generar.config(state="normal", text="⚡  GENERAR CONSTANCIA")

    try:
        dest_val = institucion if tipo_tramite == "Para Institución" else "Uso Personal"
        obs_val = justif if justif else "Generada automáticamente por el sistema."
        registrar_expedicion_en_excel(
            correlativo=correlativo,
            nombre=nombre,
            dui=dui,
            destinatario=dest_val,
            fecha_solicitud=fecha_corta,
            fecha_ingreso=fecha_corta,
            observaciones=obs_val,
        )
    except IOError as e:
        messagebox.showwarning("Excel — archivo abierto", str(e))
    except Exception as e:
        messagebox.showwarning(
            "Excel", f"Constancia generada pero error en Excel:\n{e}"
        )

    registrar_en_google({
        "codigo": codigo, "nombre": nombre, "dui": dui,
        "tramite": tipo_tramite, "institucion": institucion,
        "proceso": proceso, "res_sancion": res_sancion,
        "res_proceso": res_proceso, "fecha": fecha_corta, "hash": hash_doc,
    })

    mostrar_exito(st.root, codigo, nombre, ruta)

    for w in [st.entry_nombre, st.entry_dui,
              st.entry_institucion, st.entry_justificacion]:
        w.delete(0, tk.END)
    if st.entry_referencia:
        st.entry_referencia.config(state="normal")
        st.entry_referencia.delete(0, tk.END)
    st.combo_genero.set("")
    st.combo_tramite.set("")
    st.combo_proceso.set("Ambos (Sanciones y Procedimientos)")
    st.combo_tipo_doc.set("DUI")
    st.combo_res_sancion.set("Negativo")
    st.combo_res_proceso.set("Negativo")
    if st.combo_estado_proceso:
        st.combo_estado_proceso.set("")
    if st.combo_resultado_fenecido:
        st.combo_resultado_fenecido.set("")
    toggle_ambitos()
    toggle_institucion()
    st.correlativo_var.set(str(correlativo + 1))

    if st.on_constancia_generada:
        st.on_constancia_generada()



def construir_tab_generador(parent_notebook, root):
    """
    Construye la pestaña del generador de constancias.
    Retorna el frame del tab.
    """
    st.root = root
    st.correlativo_var = tk.StringVar(value="1")

    frame = tk.Frame(parent_notebook, bg=C_BG)

    hdr = tk.Frame(frame, bg=C_AZUL, padx=14, pady=10)
    hdr.pack(fill="x")
    tk.Label(
        hdr, text="⚡  GENERADOR DE CONSTANCIAS",
        font=("Segoe UI", 12, "bold"), bg=C_AZUL, fg="white",
    ).pack(side="left")


    tk.Label(
        hdr, text="v4.0",
        font=("Segoe UI", 9), bg=C_AZUL, fg="#a8c8e8",
    ).pack(side="right")

    archivos = tk.Frame(frame, bg=C_BG2, padx=14, pady=8)
    archivos.pack(fill="x")


    fp = tk.Frame(archivos, bg=C_BG2)
    fp.pack(fill="x", pady=2)
    tk.Button(
        fp, text="📄  Buscar Plantilla",
        font=("Segoe UI", 9, "bold"), bg=C_ACCENT, fg="white",
        relief="flat", padx=10, pady=3, cursor="hand2",
        command=seleccionar_plantilla,
    ).pack(side="left", padx=(0, 8))
    st.lbl_plantilla_activa = tk.Label(
        fp, text=f"📄 {os.path.basename(rutas.plantilla)}",
        font=FUENTE_SM, bg=C_BG2, fg="#555",
    )
    st.lbl_plantilla_activa.pack(side="left")

    fe = tk.Frame(archivos, bg=C_BG2)
    fe.pack(fill="x", pady=2)
    tk.Button(
        fe, text="📊  Buscar Excel",
        font=("Segoe UI", 9, "bold"), bg=C_ACCENT, fg="white",
        relief="flat", padx=10, pady=3, cursor="hand2",
        command=seleccionar_excel,
    ).pack(side="left", padx=(0, 8))
    tk.Button(
        fe, text="➕  Crear Excel Nuevo",
        font=("Segoe UI", 9), bg="#dce8f5", fg=C_AZUL,
        relief="flat", padx=8, pady=3, cursor="hand2",
        command=crear_excel_nuevo,
    ).pack(side="left", padx=(0, 8))
    st.lbl_excel_activo = tk.Label(
        fe, text=f"📊 {os.path.basename(rutas.excel)}",
        font=FUENTE_SM, bg=C_BG2, fg="#555",
    )
    st.lbl_excel_activo.pack(side="left")

    canvas = tk.Canvas(frame, bg=C_BG, highlightthickness=0)
    vsb = ttk.Scrollbar(frame, orient="vertical", command=canvas.yview)
    canvas.configure(yscrollcommand=vsb.set)
    vsb.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)

    form = tk.Frame(canvas, bg=C_BG, padx=20, pady=10)
    form_win = canvas.create_window((0, 0), window=form, anchor="nw")
    form.bind(
        "<Configure>",
        lambda e: canvas.configure(scrollregion=canvas.bbox("all")),
    )
    canvas.bind(
        "<Configure>",
        lambda e: canvas.itemconfig(form_win, width=e.width),
    )

    form.columnconfigure(1, weight=1)
    form.columnconfigure(3, weight=1)

    row = 0

    sec = tk.Frame(form, bg="#dce8f5", padx=8, pady=4)
    sec.grid(row=row, column=0, columnspan=4, sticky="ew", pady=(4, 8))
    tk.Label(
        sec, text="👤  DATOS DEL SOLICITANTE",
        font=("Segoe UI", 10, "bold"), bg="#dce8f5", fg=C_AZUL,
    ).pack(anchor="w")
    row += 1

    tk.Label(
        form, text="Nombre completo:", font=FUENTE_BOLD, bg=C_BG, fg="#333",
    ).grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.entry_nombre = tk.Entry(
        form, font=("Segoe UI", 11), relief="solid", bd=1,
    )
    st.entry_nombre.grid(
        row=row, column=1, columnspan=3, sticky="ew", pady=4, ipady=4,
    )
    row += 1


    tk.Label(
        form, text="Tipo de documento:", font=FUENTE, bg=C_BG, fg="#333",
    ).grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.combo_tipo_doc = ttk.Combobox(
        form, values=["DUI", "Pasaporte", "ID Migratorio"],
        font=FUENTE, width=14, state="readonly",
    )
    st.combo_tipo_doc.set("DUI")
    st.combo_tipo_doc.grid(row=row, column=1, sticky="w", pady=4)

    tk.Label(
        form, text="N° de documento:", font=FUENTE, bg=C_BG, fg="#333",
    ).grid(row=row, column=2, sticky="e", padx=(12, 8), pady=4)

    vcmd = (root.register(limiting_dui), '%P')
    st.entry_dui = tk.Entry(
        form, font=FUENTE, width=14, relief="solid", bd=1,
        validate="key", validatecommand=vcmd,
    )
    st.entry_dui.grid(row=row, column=3, sticky="w", pady=4)
    row += 1

    tk.Label(
        form, text="Género:", font=FUENTE, bg=C_BG, fg="#333",
    ).grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.combo_genero = ttk.Combobox(
        form, values=["Señor", "Señora"],
        font=FUENTE, width=14, state="readonly",
    )
    st.combo_genero.grid(row=row, column=1, sticky="w", pady=4)
    row += 1

    sec2 = tk.Frame(form, bg="#dce8f5", padx=8, pady=4)
    sec2.grid(row=row, column=0, columnspan=4, sticky="ew", pady=(12, 8))
    tk.Label(
        sec2, text="📋  TIPO DE TRÁMITE",
        font=("Segoe UI", 10, "bold"), bg="#dce8f5", fg=C_AZUL,
    ).pack(anchor="w")
    row += 1

    tk.Label(
        form, text="Tipo de trámite:", font=FUENTE, bg=C_BG, fg="#333",
    ).grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.combo_tramite = ttk.Combobox(
        form, values=["Personal", "Para Institución"],
        font=FUENTE, width=20, state="readonly",
    )
    st.combo_tramite.grid(row=row, column=1, sticky="w", pady=4)
    st.combo_tramite.bind("<<ComboboxSelected>>", toggle_institucion)
    row += 1

    st.lbl_institucion = tk.Label(
        form, text="Institución:", font=FUENTE, bg=C_BG, fg="gray",
    )
    st.lbl_institucion.grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.entry_institucion = tk.Entry(
        form, font=FUENTE, relief="solid", bd=1, state="disabled",
        disabledbackground="#e0e0e0",
    )
    st.entry_institucion.grid(
        row=row, column=1, columnspan=3, sticky="ew", pady=4,
    )
    row += 1

    sec3 = tk.Frame(form, bg="#dce8f5", padx=8, pady=4)
    sec3.grid(row=row, column=0, columnspan=4, sticky="ew", pady=(12, 8))
    tk.Label(
        sec3, text="🔍  ÁMBITO DE BÚSQUEDA Y RESULTADO",
        font=("Segoe UI", 10, "bold"), bg="#dce8f5", fg=C_AZUL,
    ).pack(anchor="w")
    row += 1

    tk.Label(
        form, text="Ámbito de búsqueda:", font=FUENTE, bg=C_BG, fg="#333",
    ).grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.combo_proceso = ttk.Combobox(
        form,
        values=[
            "Ambos (Sanciones y Procedimientos)",
            "Solo Sanciones",
            "Solo Procedimientos",
        ],
        font=FUENTE, width=34, state="readonly",
    )
    st.combo_proceso.set("Ambos (Sanciones y Procedimientos)")
    st.combo_proceso.grid(row=row, column=1, columnspan=3, sticky="w", pady=4)
    st.combo_proceso.bind("<<ComboboxSelected>>", toggle_ambitos)
    row += 1

    st.lbl_res_sancion = tk.Label(
        form, text="Resultado sanciones:", font=FUENTE, bg=C_BG, fg="#333",
    )
    st.lbl_res_sancion.grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.combo_res_sancion = ttk.Combobox(
        form, values=["Negativo", "Positivo (Sancionado)"],
        font=FUENTE, width=22, state="readonly",
    )
    st.combo_res_sancion.set("Negativo")
    st.combo_res_sancion.grid(row=row, column=1, sticky="w", pady=4)
    st.combo_res_sancion.bind("<<ComboboxSelected>>", toggle_justificacion)
    row += 1

    st.lbl_res_proceso = tk.Label(
        form, text="Resultado procedimientos:", font=FUENTE, bg=C_BG, fg="#333",
    )
    st.lbl_res_proceso.grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.combo_res_proceso = ttk.Combobox(
        form, values=["Negativo", "Positivo (Con Procesos)"],
        font=FUENTE, width=22, state="readonly",
    )
    st.combo_res_proceso.set("Negativo")
    st.combo_res_proceso.grid(row=row, column=1, sticky="w", pady=4)
    st.combo_res_proceso.bind("<<ComboboxSelected>>", toggle_justificacion)
    row += 1

    st.lbl_estado_proceso = tk.Label(
        form, text="Estado del procedimiento:", font=FUENTE, bg=C_BG, fg="gray",
    )
    st.lbl_estado_proceso.grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.combo_estado_proceso = ttk.Combobox(
        form, values=["En trámite", "Fenecido"],
        font=FUENTE, width=22, state="disabled",
    )
    st.combo_estado_proceso.grid(row=row, column=1, sticky="w", pady=4)
    st.combo_estado_proceso.bind("<<ComboboxSelected>>", toggle_justificacion)
    row += 1

    st.lbl_resultado_fenecido = tk.Label(
        form, text="Forma de conclusión:", font=FUENTE, bg=C_BG, fg="gray",
    )
    st.lbl_resultado_fenecido.grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.combo_resultado_fenecido = ttk.Combobox(
        form, values=[
            "Sin lugar a la apertura del procedimiento",
            "Improcedencia",
            "Inadmisibilidad",
            "Sobreseimiento"
        ],
        font=FUENTE, width=38, state="disabled",
    )
    st.combo_resultado_fenecido.grid(row=row, column=1, columnspan=3, sticky="w", pady=4)
    row += 1

    st.lbl_referencia = tk.Label(
        form, text="N° de referencia:", font=FUENTE, bg=C_BG, fg="gray",
    )
    st.lbl_referencia.grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.entry_referencia = tk.Entry(
        form, font=FUENTE, width=20, relief="solid", bd=1, state="disabled",
        disabledbackground="#e0e0e0",
    )
    st.entry_referencia.grid(row=row, column=1, sticky="w", pady=4)
    tip(st.entry_referencia,
        "Número de referencia del expediente.\n"
        "Ejemplo: 93-D-15\n"
        "Se habilita al seleccionar resultado Positivo.")
    tk.Label(
        form, text="(ej: 93-D-15)",
        font=("Segoe UI", 8, "italic"), bg=C_BG, fg="#999",
    ).grid(row=row, column=2, sticky="w", padx=(8, 0), pady=4)
    row += 1

    st.lbl_justif = tk.Label(
        form, text="Justificación / Detalle:", font=FUENTE, bg=C_BG, fg="gray",
    )
    st.lbl_justif.grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    st.entry_justificacion = tk.Entry(
        form, font=FUENTE, relief="solid", bd=1, state="disabled",
        disabledbackground="#e0e0e0",
    )
    st.entry_justificacion.grid(
        row=row, column=1, columnspan=3, sticky="ew", pady=4,
    )
    row += 1

    sec4 = tk.Frame(form, bg="#dce8f5", padx=8, pady=4)
    sec4.grid(row=row, column=0, columnspan=4, sticky="ew", pady=(12, 8))
    tk.Label(
        sec4, text="🔢  CORRELATIVO",
        font=("Segoe UI", 10, "bold"), bg="#dce8f5", fg=C_AZUL,
    ).pack(anchor="w")
    row += 1

    tk.Label(
        form, text="N° correlativo:", font=FUENTE_BOLD, bg=C_BG, fg="#333",
    ).grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    e_corr = tk.Entry(
        form, textvariable=st.correlativo_var,
        font=("Segoe UI", 12, "bold"), width=8, relief="solid", bd=1,
        fg=C_AZUL, justify="center",
    )
    e_corr.grid(row=row, column=1, sticky="w", pady=4)
    tip(e_corr, "Número secuencial automático.\nSe ajusta al leer el Excel.")

    tk.Label(
        form, text="(se calcula automáticamente al leer el Excel)",
        font=("Segoe UI", 8, "italic"), bg=C_BG, fg="#999",
    ).grid(row=row, column=2, columnspan=2, sticky="w", pady=4)
    row += 1

    btn_frame = tk.Frame(form, bg=C_BG, pady=16)
    btn_frame.grid(row=row, column=0, columnspan=4)

    st.btn_generar = tk.Button(
        btn_frame, text="⚡  GENERAR CONSTANCIA",
        font=("Segoe UI", 13, "bold"), bg=C_AZUL, fg="white",
        relief="flat", padx=30, pady=12, cursor="hand2",
        command=generar_constancia,
    )
    st.btn_generar.pack()
    hover(st.btn_generar, C_AZUL, "#2c5f8a")
    tip(st.btn_generar, "Genera el documento Word y registra en el Excel.")

    _refrescar_correlativo()

    return frame
