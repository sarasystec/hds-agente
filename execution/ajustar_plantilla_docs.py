#!/usr/bin/env python3
"""Ajusta la plantilla de cotización ya convertida a Google Docs para que el PDF salga en 3 páginas.

Docs no deja que una celda empiece o termine en una tabla: agrega un párrafo vacío antes y
después de cada tabla anidada, y esos párrafos (más los del encabezado y el pie) empujan cada
página. Este script los deja en 1 punto, devuelve el aire que tenían en Word la lista de
alcance y los pasos, pinta las franjas entre bloques del color del bloque de abajo, quita el
relleno del encabezado y el pie y acerca ambos al borde (12 pt).

Uso (después de preparar_cotizacion_para_docs.py y de convertir el .docx a Google Docs):
  python ajustar_plantilla_docs.py <id del Google Doc>

Usa el proxy de Composio con la cuenta de Google Drive de SysteC (herramienta de SysteC, no de
la skill). Resultado medido el 2026-12-11: 3 páginas, encabezado y pie alineados como en Word.
"""

import json
import subprocess
import sys
import time
import urllib.parse
import urllib.request

CUENTA = "ca_54Lv7GpH4OV7"


def llamar(metodo, url, cuerpo=None, intentos=6):
    orden = [
        "composio",
        "proxy",
        url,
        "--toolkit",
        "googledrive",
        "--account",
        CUENTA,
        "-X",
        metodo,
    ]
    if cuerpo is not None:
        open("/tmp/claude-501/_cuerpo.json", "w").write(json.dumps(cuerpo))
        orden += [
            "-H",
            "content-type: application/json",
            "-d",
            "@/tmp/claude-501/_cuerpo.json",
        ]
    for _ in range(intentos):
        try:
            r = subprocess.run(
                orden,
                capture_output=True,
                text=True,
                timeout=60,
                stdin=subprocess.DEVNULL,
            )
        except subprocess.TimeoutExpired:
            continue
        t = r.stdout.strip()
        if t.startswith("{"):
            d = json.loads(t)
            if "error" in d and isinstance(d["error"], dict):
                raise SystemExit(f"Google: {d['error'].get('message')}")
            return d
        time.sleep(4)
    raise SystemExit("sin respuesta del proxy de Composio")


def exportar_pdf(file_id, destino):
    import urllib.request

    d = llamar(
        "GET",
        f"https://www.googleapis.com/drive/v3/files/{file_id}/export?mimeType=application/pdf",
    )
    urllib.request.urlretrieve(d["binary_data"]["url"], destino)


"""Ajusta una plantilla de cotización convertida de Word a Google Docs para que salga en 3 páginas."""
CAMPOS = (
    "body.content(startIndex,endIndex,paragraph(elements(textRun(content))),table(rows,columns,tableRows(tableCells("
    "content(startIndex,endIndex,paragraph(elements(textRun(content))),table(rows,columns,tableRows(tableCells("
    "content(startIndex,endIndex,paragraph(elements(textRun(content))),table(rows,tableRows(tableCells(content(startIndex,endIndex,"
    "paragraph(elements(textRun(content)))),tableCellStyle(backgroundColor))))),tableCellStyle(backgroundColor))))),tableCellStyle(backgroundColor)))))"
)


def leer(doc_id):
    return llamar(
        "GET",
        f"https://docs.googleapis.com/v1/documents/{doc_id}?fields="
        + urllib.parse.quote(CAMPOS, safe=""),
    )


def vacio(el):
    return (
        "paragraph" in el
        and "".join(
            e.get("textRun", {}).get("content", "") for e in el["paragraph"]["elements"]
        ).strip()
        == ""
    )


def encoger(s, e, puntos=1):
    return [
        {
            "updateTextStyle": {
                "range": {"startIndex": s, "endIndex": e},
                "textStyle": {"fontSize": {"magnitude": puntos, "unit": "PT"}},
                "fields": "fontSize",
            }
        },
        {
            "updateParagraphStyle": {
                "range": {"startIndex": s, "endIndex": e},
                "paragraphStyle": {
                    "spaceAbove": {"magnitude": 0, "unit": "PT"},
                    "spaceBelow": {"magnitude": 0, "unit": "PT"},
                    "lineSpacing": 100,
                },
                "fields": "spaceAbove,spaceBelow,lineSpacing",
            }
        },
    ]


def color_primera_celda(tabla):
    return (
        tabla["tableRows"][0]["tableCells"][0]
        .get("tableCellStyle", {})
        .get("backgroundColor")
    )


def solicitudes(doc):
    req = []

    def walk(content, en_celda):
        for i, el in enumerate(content):
            if "table" in el:
                for r in el["table"]["tableRows"]:
                    for c in r["tableCells"]:
                        walk(c.get("content", []), True)
            elif en_celda and vacio(el):
                antes = i > 0 and "table" in content[i - 1]
                despues = i + 1 < len(content) and "table" in content[i + 1]
                if antes or despues:
                    req.extend(encoger(el["startIndex"], el["endIndex"]))
                if (
                    antes and despues
                ):  # separador entre dos bloques: que tome el color del bloque de abajo
                    color = color_primera_celda(content[i + 1]["table"])
                    if color and color.get("color"):
                        req.append(
                            {
                                "updateParagraphStyle": {
                                    "range": {
                                        "startIndex": el["startIndex"],
                                        "endIndex": el["endIndex"],
                                    },
                                    "paragraphStyle": {
                                        "shading": {"backgroundColor": color}
                                    },
                                    "fields": "shading",
                                }
                            }
                        )

    walk(doc["body"]["content"], False)
    # Docs pone un párrafo vacío antes de la tabla con la que abre el documento: baja toda la portada.
    cuerpo = [el for el in doc["body"]["content"] if "startIndex" in el]
    if len(cuerpo) > 1 and vacio(cuerpo[0]) and "table" in cuerpo[1]:
        req.extend(encoger(cuerpo[0]["startIndex"], cuerpo[0]["endIndex"]))
    for el in doc["body"]["content"][-4:]:
        if vacio(el):
            req.extend(encoger(el["startIndex"], el["endIndex"]))
    return req


def solicitudes_encabezados(doc_id):
    """Encabezados y pies: Docs les pone párrafos vacíos antes y después de la tabla que los alinea."""
    d = llamar(
        "GET",
        f"https://docs.googleapis.com/v1/documents/{doc_id}?fields="
        + urllib.parse.quote("headers,footers", safe=""),
    )
    req = []
    for grupo in ("headers", "footers"):
        for seg_id, seg in (d.get(grupo) or {}).items():
            contenido = seg.get("content", [])
            if not any("table" in el for el in contenido):
                continue
            for el in contenido:
                if vacio(el):
                    s, e = el.get("startIndex", 0), el["endIndex"]
                    for r in encoger(s, e):
                        clave = next(iter(r))
                        r[clave]["range"]["segmentId"] = seg_id
                        req.append(r)
    return req


def solicitudes_margenes_encabezados(doc_id):
    """Las tablas de encabezado y pie, sin relleno ni espacio extra: cada punto le quita lugar al cuerpo."""
    d = llamar(
        "GET",
        f"https://docs.googleapis.com/v1/documents/{doc_id}?fields="
        + urllib.parse.quote("headers,footers", safe=""),
    )
    req = []
    for grupo in ("headers", "footers"):
        for seg_id, seg in (d.get(grupo) or {}).items():
            for el in seg.get("content", []):
                if "table" not in el:
                    continue
                req.append(
                    {
                        "updateTableCellStyle": {
                            "tableRange": {
                                "tableCellLocation": {
                                    "tableStartLocation": {
                                        "index": el["startIndex"],
                                        "segmentId": seg_id,
                                    },
                                    "rowIndex": 0,
                                    "columnIndex": 0,
                                },
                                "rowSpan": 1,
                                "columnSpan": el["table"]["columns"],
                            },
                            "tableCellStyle": {
                                "paddingTop": {"magnitude": 0, "unit": "PT"},
                                "paddingBottom": {"magnitude": 2, "unit": "PT"},
                            },
                            "fields": "paddingTop,paddingBottom",
                        }
                    }
                )
                for fila in el["table"]["tableRows"]:
                    for celda in fila["tableCells"]:
                        for p in celda.get("content", []):
                            if "paragraph" in p:
                                req.append(
                                    {
                                        "updateParagraphStyle": {
                                            "range": {
                                                "startIndex": p["startIndex"],
                                                "endIndex": p["endIndex"],
                                                "segmentId": seg_id,
                                            },
                                            "paragraphStyle": {
                                                "spaceAbove": {
                                                    "magnitude": 0,
                                                    "unit": "PT",
                                                },
                                                "spaceBelow": {
                                                    "magnitude": 0,
                                                    "unit": "PT",
                                                },
                                            },
                                            "fields": "spaceAbove,spaceBelow",
                                        }
                                    }
                                )
    return req


def _texto(content):
    s = ""
    for el in content:
        if "paragraph" in el:
            s += "".join(
                e.get("textRun", {}).get("content", "")
                for e in el["paragraph"]["elements"]
            )
        if "table" in el:
            for r in el["table"]["tableRows"]:
                for c in r["tableCells"]:
                    s += _texto(c.get("content", []))
    return s


def solicitudes_aire(doc):
    """Devuelve el aire que tenían en Word la lista de alcance (página 1) y los pasos (página 2)."""
    req = []

    def walk(content):
        for el in content:
            if "table" not in el:
                continue
            for r in el["table"]["tableRows"]:
                for c in r["tableCells"]:
                    cont = c.get("content", [])
                    for i, sub in enumerate(cont):
                        if "table" in sub:
                            marca = _texto([sub]).strip()
                            if (
                                marca == "✓" and el["table"]["columns"] == 2
                            ):  # ítem de alcance: aire antes del ícono
                                if i > 0 and vacio(cont[i - 1]):
                                    req.extend(
                                        encoger(
                                            cont[i - 1]["startIndex"],
                                            cont[i - 1]["endIndex"],
                                            7,
                                        )
                                    )
                            if (
                                marca in ("1", "2", "3", "4")
                                and el["table"]["columns"] == 4
                            ):  # paso: aire entre número y título
                                if i + 1 < len(cont) and vacio(cont[i + 1]):
                                    req.extend(
                                        encoger(
                                            cont[i + 1]["startIndex"],
                                            cont[i + 1]["endIndex"],
                                            12,
                                        )
                                    )
                    walk(cont)

    walk(doc["body"]["content"])
    return req


def solicitudes_saltos(doc_id):
    """El párrafo que lleva el salto de página: si no cabe al final de la página, deja una en blanco."""
    campos = "body.content(startIndex,endIndex,paragraph(elements(pageBreak,textRun(content))))"
    d = llamar(
        "GET",
        f"https://docs.googleapis.com/v1/documents/{doc_id}?fields="
        + urllib.parse.quote(campos, safe=""),
    )
    req = []
    for el in d["body"]["content"]:
        elementos = (el.get("paragraph") or {}).get("elements", [])
        if any("pageBreak" in e for e in elementos):
            req.extend(encoger(el["startIndex"], el["endIndex"]))
    return req


def main() -> int:
    if len(sys.argv) != 2:
        print(__doc__)
        return 2
    doc_id = sys.argv[1]
    url = f"https://docs.googleapis.com/v1/documents/{doc_id}:batchUpdate"
    pasos = [
        ("párrafos vacíos junto a tablas", lambda: solicitudes(leer(doc_id))),
        ("encabezados y pies", lambda: solicitudes_encabezados(doc_id)),
        (
            "relleno de encabezados y pies",
            lambda: solicitudes_margenes_encabezados(doc_id),
        ),
        ("aire de alcance y pasos", lambda: solicitudes_aire(leer(doc_id))),
        ("párrafos con salto de página", lambda: solicitudes_saltos(doc_id)),
        (
            "márgenes de encabezado y pie",
            lambda: [
                {
                    "updateDocumentStyle": {
                        "documentStyle": {
                            "marginHeader": {"magnitude": 12, "unit": "PT"},
                            "marginFooter": {"magnitude": 12, "unit": "PT"},
                        },
                        "fields": "marginHeader,marginFooter",
                    }
                }
            ],
        ),
    ]
    for nombre, hacer in pasos:
        req = hacer()
        if req:
            llamar("POST", url, {"requests": req})
        print(f"{nombre}: {len(req)} cambios")
    return 0


if __name__ == "__main__":
    sys.exit(main())
