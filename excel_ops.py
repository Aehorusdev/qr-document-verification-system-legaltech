"""
excel_ops.py — Operaciones de lectura y escritura de Excel.
Todas las interacciones con openpyxl están centralizadas aquí.
"""

import os
import datetime

from config import FILA_INICIO_DATOS, COL_MAP, rutas
from utils import fmt_valor



def verificar_excel_no_abierto(ruta=None):
    """Lanza IOError si el archivo Excel está bloqueado (abierto en Office)."""
    ruta = ruta or rutas.excel
    if not os.path.exists(ruta):
        return
    try:
        with open(ruta, "r+b"):
            pass
    except IOError:
        raise IOError(
            "El archivo Excel está abierto en otra aplicación.\n"
            "Ciérrelo y vuelva a intentarlo."
        )



def leer_ultimo_correlativo_real(ruta=None):
    """
    FIX CRÍTICO v4: Devuelve el mayor correlativo cuya fila tenga
    NOMBRE (col B) no vacío. Ignora las filas pre-rellenadas con
    número pero sin datos (slots vacíos del Excel institucional).
    """
    ruta = ruta or rutas.excel
    try:
        from openpyxl import load_workbook
        wb = load_workbook(ruta, read_only=True, data_only=True)
        ws = wb.active
        ultimo = 0
        for row in ws.iter_rows(min_row=FILA_INICIO_DATOS, min_col=1, max_col=2):
            col_a, col_b = row[0], row[1]
            if col_a.value is None:
                continue
            nombre_val = col_b.value
            if nombre_val is None or str(nombre_val).strip() in ("", "None"):
                continue
            try:
                num = int(float(str(col_a.value).strip()))
                if num > ultimo:
                    ultimo = num
            except (ValueError, TypeError):
                pass
        wb.close()
        return ultimo
    except Exception:
        return 0


def obtener_siguiente_correlativo():
    """Siguiente correlativo = último real + 1."""
    if os.path.exists(rutas.excel):
        ultimo = leer_ultimo_correlativo_real(rutas.excel)
        if ultimo > 0:
            return ultimo + 1
    return 1



def encontrar_fila_para_correlativo(ws, correlativo):
    """
    Busca la fila donde col A == correlativo.
    Prioriza la fila con slot vacío (pre-rellenado sin nombre).
    """
    primera_con_num = None
    for row in ws.iter_rows(min_row=FILA_INICIO_DATOS, min_col=1, max_col=2):
        col_a, col_b = row[0], row[1]
        try:
            if int(float(str(col_a.value).strip())) == correlativo:
                if primera_con_num is None:
                    primera_con_num = col_a.row
                val_b = col_b.value
                if val_b is None or str(val_b).strip() in ("", "None"):
                    return col_a.row
        except (TypeError, ValueError):
            pass
    if primera_con_num:
        return primera_con_num
    return ws.max_row + 1



def escribir_celda_segura(ws, fila, col, valor):
    """Escribe en celda, resolviendo MergedCell al master (top-left)."""
    from openpyxl.cell.cell import MergedCell
    cell = ws.cell(fila, col)
    if isinstance(cell, MergedCell):
        for rng in ws.merged_cells.ranges:
            if (rng.min_row <= fila <= rng.max_row and
                    rng.min_col <= col <= rng.max_col):
                ws.cell(rng.min_row, rng.min_col).value = valor
                return
        return
    cell.value = valor



def crear_nuevo_excel(ruta_destino):
    """Crea un archivo Excel nuevo con el encabezado institucional."""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Registro"
    encabezado = [
        "Corr.", "Nombre", "DUI", "Destinatario(s)",
        "Fecha solicitud", "Fecha ingreso de solicitud a SG",
        "Fecha expedición", "Fecha entrega o envío",
        "Método entrega o envío", "Observaciones",
    ]
    ws.append(encabezado)
    wb.save(ruta_destino)



def registrar_expedicion_en_excel(correlativo, nombre=None, dui=None, destinatario=None, fecha_solicitud=None, fecha_ingreso=None, observaciones=None):
    """Escribe la fecha de expedición, y si la fila es nueva o un slot vacío, rellena los datos del solicitante."""
    from openpyxl import load_workbook
    verificar_excel_no_abierto()
    if not os.path.exists(rutas.excel):
        crear_nuevo_excel(rutas.excel)
    wb = load_workbook(rutas.excel)
    ws = wb.active
    
    fila = encontrar_fila_para_correlativo(ws, correlativo)
    
    def escribir_si_vacio(col_name, valor):
        celda = ws.cell(fila, COL_MAP[col_name])
        if celda.value is None or str(celda.value).strip() in ("", "None"):
            escribir_celda_segura(ws, fila, COL_MAP[col_name], valor)

    escribir_si_vacio("correlativo", correlativo)
    if nombre:
        escribir_si_vacio("nombre", nombre)
    if dui:
        escribir_si_vacio("dui", dui)
    if destinatario:
        escribir_si_vacio("destinatario", destinatario)
    if fecha_solicitud:
        escribir_si_vacio("fecha_solicitud", fecha_solicitud)
    if fecha_ingreso:
        escribir_si_vacio("fecha_ingreso", fecha_ingreso)
    if observaciones:
        escribir_si_vacio("observaciones", observaciones)

    escribir_celda_segura(
        ws, fila, COL_MAP["fecha_expedicion"],
        datetime.datetime.now().strftime("%d/%m/%Y"),
    )
    wb.save(rutas.excel)



def actualizar_campos_en_excel(correlativo_num, campos_valores):
    """
    Actualiza uno o más campos de la fila con ese correlativo.
    campos_valores: dict {nombre_campo: valor_string}
    """
    verificar_excel_no_abierto()
    if not os.path.exists(rutas.excel):
        raise FileNotFoundError("No se encontró el archivo Excel.")
    from openpyxl import load_workbook
    wb = load_workbook(rutas.excel)
    ws = wb.active
    fila = encontrar_fila_para_correlativo(ws, correlativo_num)
    for campo, valor in campos_valores.items():
        col = COL_MAP.get(campo)
        if col:
            escribir_celda_segura(ws, fila, col, valor if valor else None)
    wb.save(rutas.excel)



def leer_todos_registros():
    """
    Lee todos los registros reales (con nombre en col B).
    Retorna lista de dicts con todas las columnas.
    """
    registros = []
    if not os.path.exists(rutas.excel):
        return registros
    try:
        from openpyxl import load_workbook
        wb = load_workbook(rutas.excel, read_only=True, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=FILA_INICIO_DATOS, max_col=10):
            col_a = row[0].value
            col_b = row[1].value if len(row) > 1 else None
            if col_a is None:
                continue
            if col_b is None or str(col_b).strip() in ("", "None"):
                continue
            registros.append({
                "correlativo":      fmt_valor(col_a),
                "nombre":           fmt_valor(col_b),
                "dui":              fmt_valor(row[2].value) if len(row) > 2 else "",
                "destinatario":     fmt_valor(row[3].value) if len(row) > 3 else "",
                "fecha_solicitud":  fmt_valor(row[4].value) if len(row) > 4 else "",
                "fecha_ingreso":    fmt_valor(row[5].value) if len(row) > 5 else "",
                "fecha_expedicion": fmt_valor(row[6].value) if len(row) > 6 else "",
                "fecha_entrega":    fmt_valor(row[7].value) if len(row) > 7 else "",
                "metodo":           fmt_valor(row[8].value) if len(row) > 8 else "",
                "observaciones":    fmt_valor(row[9].value) if len(row) > 9 else "",
            })
        wb.close()
    except Exception as e:
        print(f"[Registro] Error leyendo Excel: {e}")
    return registros
