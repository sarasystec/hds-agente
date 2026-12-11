#!/usr/bin/env python3
"""Prepara la plantilla de cotización de Word para convertirla a Google Docs sin que se deforme.

Docs junta en una sola tabla las tablas que en Word van pegadas (la columna de inversión
quedaba con las columnas de la tabla de conceptos) y no respeta las tabulaciones del
encabezado y el pie. Este script:
  1. agrega una segunda fila de concepto ([Concepto B] · [detalle B] / [$ B]);
  2. pone un párrafo de 1 punto entre tablas pegadas;
  3. rehace el encabezado y el pie como tablas sin bordes de dos columnas.

Uso:
  python preparar_cotizacion_para_docs.py entrada.docx salida.docx

Después: subir `salida.docx` a Drive, convertirlo a Google Docs y correr
`ajustar_plantilla_docs.py <id del doc>`. Depende de python-docx.
"""

from __future__ import annotations

import copy
import re
import sys
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree


def _separador():
    p = etree.Element(qn("w:p"))
    ppr = etree.SubElement(p, qn("w:pPr"))
    sp = etree.SubElement(ppr, qn("w:spacing"))
    for k, v in (
        ("before", "0"),
        ("after", "0"),
        ("line", "20"),
        ("lineRule", "exact"),
    ):
        sp.set(qn(f"w:{k}"), v)
    rpr = etree.SubElement(ppr, qn("w:rPr"))
    etree.SubElement(rpr, qn("w:sz")).set(qn("w:val"), "2")
    return p


def _tabla(borde: str, celda1: str, celda2: str) -> str:
    linea = f'<w:{borde} w:val="single" w:sz="4" w:space="0" w:color="D8E5F2"/>'
    sin = "".join(
        f'<w:{x} w:val="nil"/>'
        for x in ("top", "left", "bottom", "right", "insideH", "insideV")
        if x != borde
    )
    return (
        '<w:tbl><w:tblPr><w:tblW w:w="10080" w:type="dxa"/><w:tblLayout w:type="fixed"/>'
        f"<w:tblBorders>{linea}{sin}</w:tblBorders>"
        '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>'
        '<w:bottom w:w="80" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
        '<w:tblGrid><w:gridCol w:w="5040"/><w:gridCol w:w="5040"/></w:tblGrid><w:tr>'
        f'<w:tc><w:tcPr><w:tcW w:w="5040" w:type="dxa"/><w:vAlign w:val="bottom"/></w:tcPr>{celda1}</w:tc>'
        f'<w:tc><w:tcPr><w:tcW w:w="5040" w:type="dxa"/><w:vAlign w:val="bottom"/></w:tcPr>{celda2}</w:tc>'
        '</w:tr></w:tbl><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>'
        '<w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>'
    )


def preparar(entrada: Path, salida: Path) -> int:
    temporal = salida.with_suffix(".tmp.docx")
    documento = Document(str(entrada))
    # Una segunda fila de concepto: en Docs es más seguro borrar una fila que crearla.
    for tc_texto in list(documento.element.body.iter(qn("w:tr"))):
        texto = "".join(t.text or "" for t in tc_texto.iter(qn("w:t")))
        es_fila_final = (
            next(tc_texto.iter(qn("w:tbl")), None) is None
        )  # la fila de la tabla de conceptos, no la que la contiene
        if es_fila_final and "[Concepto] · [cant. × $ unit.]" in texto:
            fila_b = copy.deepcopy(tc_texto)
            for t in fila_b.iter(qn("w:t")):
                if t.text:
                    t.text = t.text.replace(
                        "[Concepto] · [cant. × $ unit.]", "[Concepto B] · [detalle B]"
                    ).replace("[$]", "[$ B]")
            tc_texto.addnext(fila_b)
            break
    separados = 0
    for tabla in list(documento.element.body.iter(qn("w:tbl"))):
        siguiente = tabla.getnext()
        if siguiente is not None and siguiente.tag == qn("w:tbl"):
            tabla.addnext(_separador())
            separados += 1
    documento.save(str(temporal))

    with zipfile.ZipFile(temporal) as z:
        partes = {n: z.read(n) for n in z.namelist()}
    encabezado = partes["word/header1.xml"].decode("utf-8")
    logo = re.search(r"<w:r><w:drawing>.*?</w:drawing></w:r>", encabezado, re.S).group(
        0
    )
    texto = re.search(
        r'<w:r><w:rPr>.*?</w:rPr><w:t xml:space="preserve">\t[^<]*</w:t></w:r>',
        encabezado,
        re.S,
    ).group(0)
    texto = texto.replace('preserve">\t', 'preserve">')
    cuerpo = _tabla(
        "bottom",
        f'<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>{logo}</w:p>',
        f'<w:p><w:pPr><w:jc w:val="right"/><w:spacing w:before="0" w:after="0"/></w:pPr>{texto}</w:p>',
    )
    partes["word/header1.xml"] = re.sub(
        r"(<w:hdr[^>]*>).*(</w:hdr>)",
        lambda m: m.group(1) + cuerpo + m.group(2),
        encabezado,
        flags=re.S,
    ).encode("utf-8")
    for nombre in ("word/footer1.xml", "word/footer2.xml"):
        pie = partes[nombre].decode("utf-8")
        corridas = re.findall(r"<w:r>.*?</w:r>", pie, re.S)
        pagina = corridas[1].replace('<w:t xml:space="preserve">\t</w:t>', "")
        cuerpo = _tabla(
            "top",
            f'<w:p><w:pPr><w:spacing w:before="80" w:after="0"/></w:pPr>{corridas[0]}</w:p>',
            f'<w:p><w:pPr><w:jc w:val="right"/><w:spacing w:before="80" w:after="0"/></w:pPr>{pagina}</w:p>',
        )
        partes[nombre] = re.sub(
            r"(<w:ftr[^>]*>).*(</w:ftr>)",
            lambda m, c=cuerpo: m.group(1) + c + m.group(2),
            pie,
            flags=re.S,
        ).encode("utf-8")
    with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as z:
        for nombre, contenido in partes.items():
            z.writestr(nombre, contenido)
    temporal.unlink()
    return separados


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(2)
    n = preparar(Path(sys.argv[1]), Path(sys.argv[2]))
    print(
        f"{n} separadores entre tablas; encabezado y pie como tablas. Listo: {sys.argv[2]}"
    )
