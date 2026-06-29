"""
docx_gen.py — Generación de documentos Word (.docx) y códigos QR.
Manipula plantillas DOCX como archivos ZIP e incrusta imágenes QR.
"""

import os
import re
import shutil
import zipfile

from tkinter import messagebox

from config import SALIDA, QR_TEMP, rutas



def generar_imagen_qr(contenido, ruta_salida):
    """Genera una imagen QR y la guarda en ruta_salida. Retorna True si tuvo éxito."""
    try:
        import qrcode
        qr = qrcode.QRCode(
            version=None,
            error_correction=qrcode.constants.ERROR_CORRECT_H,
            box_size=6, border=2,
        )
        qr.add_data(contenido)
        qr.make(fit=True)
        qr.make_image(fill_color="black", back_color="white").save(ruta_salida)
        return True
    except ImportError:
        messagebox.showwarning(
            "Librería faltante",
            "Falta 'qrcode'.\nInstálala con:\n  pip install qrcode[pil] pillow\n\n"
            "La constancia se generará sin QR.",
        )
        return False
    except Exception as ex:
        print(f"[QR] {ex}")
        return False


def incrustar_qr_en_docx(contenidos, ruta_qr):
    """Incrusta la imagen QR dentro del docx (como XML/relaciones)."""
    if not os.path.exists(ruta_qr):
        return contenidos

    with open(ruta_qr, "rb") as f:
        contenidos["word/media/qr_constancia.png"] = f.read()

    rels = contenidos.get("word/_rels/document.xml.rels", b"").decode("utf-8")
    rel_id = "rIdQR99"
    if rel_id not in rels:
        rels = rels.replace(
            "</Relationships>",
            f'<Relationship Id="{rel_id}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            'Target="media/qr_constancia.png"/></Relationships>',
        )
        contenidos["word/_rels/document.xml.rels"] = rels.encode("utf-8")

    ct = contenidos.get("[Content_Types].xml", b"").decode("utf-8")
    if 'Extension="png"' not in ct:
        ct = ct.replace(
            "</Types>",
            '<Default Extension="png" ContentType="image/png"/></Types>',
        )
        contenidos["[Content_Types].xml"] = ct.encode("utf-8")

    cx = cy = 900000
    bloque = (
        f'<w:drawing><wp:inline xmlns:wp='
        f'"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
        f' distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:docPr id="99" name="QR_Verificacion"/>'
        f'<wp:cNvGraphicFramePr/>'
        f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f'<pic:nvPicPr><pic:cNvPr id="99" name="QR_Verificacion"/>'
        f'<pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{rel_id}" '
        f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'
        f'<a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/>'
        f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        f'</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
    )

    doc = contenidos["word/document.xml"].decode("utf-8")
    patron = r'<w:r[^>]*>(?:(?!<w:r>).)*?{{QR_CODE}}.*?</w:r>'
    if re.search(patron, doc):
        doc = re.sub(patron, f'<w:r>{bloque}</w:r>', doc, count=1)
    else:
        idx = doc.find('>Dios<')
        if idx == -1:
            idx = doc.find('Dios')
        if idx != -1:
            ip = doc.rfind('<w:p>', 0, idx)
            if ip == -1:
                ip = doc.rfind('<w:p ', 0, idx)
            if ip != -1:
                doc = (
                    doc[:ip]
                    + '<w:p><w:pPr><w:spacing w:before="120"/>'
                    + '<w:jc w:val="right"/></w:pPr>'
                    + f'<w:r>{bloque}</w:r></w:p>'
                    + doc[ip:]
                )
    contenidos["word/document.xml"] = doc.encode("utf-8")
    return contenidos



def reemplazar_texto_en_xml(xml, reemplazos):
    """Reemplaza placeholders {{CLAVE}} en el XML del documento."""
    for k, v in reemplazos.items():
        xml = xml.replace(f"{{{{{k}}}}}", v)
    return xml


def generar_docx(contexto, url_qr):
    """
    Genera un archivo .docx a partir de la plantilla maestra.
    contexto: dict con 'codigo', 'nombre_archivo', 'reemplazos_xml'.
    Retorna la ruta del archivo generado.
    """
    codigo  = contexto["codigo"]
    destino = os.path.join(
        SALIDA, f"Constancia_{codigo}_{contexto['nombre_archivo']}.docx"
    )

    shutil.copy2(rutas.plantilla, destino)

    with zipfile.ZipFile(destino, "r") as z:
        contenidos = {n: z.read(n) for n in z.namelist()}

    doc_xml = contenidos["word/document.xml"].decode("utf-8")
    doc_xml = reemplazar_texto_en_xml(doc_xml, contexto["reemplazos_xml"])
    contenidos["word/document.xml"] = doc_xml.encode("utf-8")

    if generar_imagen_qr(url_qr, QR_TEMP):
        contenidos = incrustar_qr_en_docx(contenidos, QR_TEMP)

    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as zout:
        for nombre, data in contenidos.items():
            zout.writestr(nombre, data)

    try:
        if os.path.exists(QR_TEMP):
            os.remove(QR_TEMP)
    except Exception:
        pass

    return destino
