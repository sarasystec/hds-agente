#!/usr/bin/env python3
"""Mapea dónde está cada marcador en la plantilla nativa de Google Docs de la cotización.

El generador de la cotización para Docs no puede leer el documento entero en cada corrida
(pesa ~800 KB): usa este mapa, que dice la posición de cada marcador y de las filas que se
borran según el caso. Se corre una vez cada vez que la plantilla de Docs cambia.

Uso:
  python mapear_plantilla_docs.py <id del Google Doc>

Escribe `propuestas-hds/assets/mapa-cotizacion-docs.json` y, para las pruebas sin conexión,
`pruebas-del-paquete/plantilla-docs-texto.json`. Usa el proxy de Composio
(herramienta de SysteC).
"""

from __future__ import annotations

import json
import re
import sys
import urllib.parse
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from ajustar_plantilla_docs import llamar  # noqa: E402

SALIDA = (
    Path(__file__).resolve().parent.parent
    / "propuestas-hds"
    / "assets"
    / "mapa-cotizacion-docs.json"
)
# El texto de la plantilla con sus posiciones: probar_paquete.py simula los lotes encima, sin Google.
TEXTO_PRUEBA = (
    Path(__file__).resolve().parent.parent
    / "pruebas-del-paquete"
    / "plantilla-docs-texto.json"
)
MARCADOR = re.compile(r"\[[^\[\]]{1,120}\]")
SIMPLES = ("MES", "DD")  # el calendario de vigencia: el párrafo entero es el marcador
FILA_A = "[Concepto] · [cant. × $ unit.]"
FILA_B = "[Concepto B] · [detalle B]"


def _mascara(profundidad: int) -> str:
    """Campos de un contenido de Docs con tablas anidadas hasta `profundidad` niveles."""
    base = "startIndex,endIndex,paragraph(elements(textRun(content)))"
    if profundidad == 0:
        return base
    return (
        base
        + ",table(columns,tableRows(startIndex,endIndex,tableCells(tableCellStyle(backgroundColor),content("
        + _mascara(profundidad - 1)
        + "))))"
    )


def _u16(texto: str) -> int:
    return len(texto.encode("utf-16-le")) // 2


def _parrafos(content, fila=None, salida=None, fondos=None):
    """Párrafos en orden de lectura, cada uno con su texto, inicio y la fila de tabla que lo contiene.

    En `fondos` deja, por tabla, el color de fondo de la primera celda de cada fila.
    """
    salida = [] if salida is None else salida
    fondos = {} if fondos is None else fondos
    for el in content:
        if "paragraph" in el:
            texto = "".join(
                e.get("textRun", {}).get("content", "")
                for e in el["paragraph"]["elements"]
            )
            salida.append(
                {
                    "texto": texto,
                    "inicio": el.get("startIndex", 0),
                    "fin": el["endIndex"],
                    "fila": fila,
                }
            )
        if "table" in el:
            fondos[el["startIndex"]] = {
                "columnas": el["table"]["columns"],
                "colores": [
                    (tr["tableCells"][0].get("tableCellStyle") or {})
                    .get("backgroundColor", {})
                    .get("color")
                    for tr in el["table"]["tableRows"]
                ],
            }
            for r, tr in enumerate(el["table"]["tableRows"]):
                datos_fila = {
                    "tabla": el["startIndex"],
                    "fila": r,
                    "inicio": tr["startIndex"],
                    "fin": tr["endIndex"],
                }
                for celda in tr["tableCells"]:
                    _parrafos(celda.get("content", []), datos_fila, salida, fondos)
    return salida


def _buscar(iterable, que: str):
    """El primer elemento, o un error que dice qué ancla de la plantilla falta."""
    try:
        return next(iter(iterable))
    except StopIteration:
        raise SystemExit(
            f"La plantilla no tiene {que}: ¿cambió? Revísala antes de mapear."
        ) from None


def mapear(doc_id: str) -> dict:
    campos = "body.content(" + _mascara(3) + "),headers"
    d = llamar(
        "GET",
        f"https://docs.googleapis.com/v1/documents/{doc_id}?fields="
        + urllib.parse.quote(campos, safe=""),
    )
    fondos: dict = {}
    parrafos = _parrafos(d["body"]["content"], fondos=fondos)
    mapa = {
        "documento": doc_id,
        "marcadores": {},
        "textos": {},
        "filas": {},
        "parrafos": {},
        "encabezado": [],
    }
    conteo: dict[str, int] = {}
    for p in parrafos:
        texto = p["texto"]
        if FILA_A in texto or FILA_B in texto or "[$ B]" in texto:
            continue  # las filas de concepto van aparte
        encontrados = [(m.start(), m.group(0)) for m in MARCADOR.finditer(texto)]
        if texto.strip() in SIMPLES:
            encontrados = [(texto.index(texto.strip()), texto.strip())]
        for pos, marcador in encontrados:
            n = conteo.get(marcador, 0)
            conteo[marcador] = n + 1
            mapa["marcadores"][f"{marcador}#{n}"] = p["inicio"] + _u16(texto[:pos])
            # el párrafo de cada clave: el generador lo compara con el de Word para saber
            # que las dos plantillas cuentan los marcadores en el mismo orden
            mapa["textos"][f"{marcador}#{n}"] = texto.strip()
    for nombre, marca in (("concepto_a", FILA_A), ("concepto_b", FILA_B)):
        p = _buscar((p for p in parrafos if marca in p["texto"]), marca)
        fila = p["fila"]
        importe = _buscar(
            (
                q
                for q in parrafos
                if q["fila"] == fila and q is not p and q["texto"].strip()
            ),
            f"el importe de la fila de {marca}",
        )
        marca_importe = MARCADOR.search(importe["texto"]).group(0)
        mapa["filas"][nombre] = {
            **fila,
            "detalle": [
                p["inicio"] + _u16(p["texto"][: p["texto"].index(marca)]),
                marca,
            ],
            "importe": [
                importe["inicio"]
                + _u16(importe["texto"][: importe["texto"].index(marca_importe)]),
                marca_importe,
            ],
        }
    for nombre, marca in (
        ("descuento", "[–$]"),
        ("impuesto", "[Impuesto %]"),
        ("condicion_descuento", "[motivo]"),
    ):
        mapa["filas"][nombre] = dict(
            _buscar((p["fila"] for p in parrafos if marca in p["texto"]), marca)
        )
    # La tabla de condiciones alterna blanco y gris: al quitar una fila hay que correr el patrón.
    condicion = mapa["filas"]["condicion_descuento"]
    condicion["cebra"] = fondos[condicion["tabla"]]["colores"]
    condicion["columnas"] = fondos[condicion["tabla"]]["columnas"]
    k = _buscar(
        (i for i, p in enumerate(parrafos) if p["texto"].startswith("Ahorras")),
        "el párrafo «Ahorras…»",
    )
    ahorro, anterior = parrafos[k], parrafos[k - 1]
    siguiente = parrafos[k + 1] if k + 1 < len(parrafos) else None
    if siguiente and siguiente["inicio"] == ahorro["fin"]:
        borrar = [ahorro["inicio"], ahorro["fin"]]
    elif anterior["fin"] == ahorro["inicio"]:
        # Es el último párrafo de su celda y Google no deja borrar ese salto: se borra
        # el salto del párrafo anterior y el texto de este, y los dos quedan en uno.
        borrar = [anterior["fin"] - 1, ahorro["fin"] - 1]
    else:
        raise SystemExit(
            "El párrafo «Ahorras…» quedó solo en su celda: no se puede borrar."
        )
    mapa["parrafos"]["ahorro"] = {
        "inicio": ahorro["inicio"],
        "fin": ahorro["fin"],
        "borrar": borrar,
    }
    for seg_id, seg in (d.get("headers") or {}).items():
        for p in _parrafos(seg.get("content", [])):
            for m in MARCADOR.finditer(p["texto"]):
                mapa["encabezado"].append(
                    {
                        "marcador": m.group(0),
                        "inicio": p["inicio"] + _u16(p["texto"][: m.start()]),
                        "segmento": seg_id,
                    }
                )
    mapa["_texto"] = {
        "cuerpo": [[p["inicio"], p["texto"]] for p in parrafos],
        "encabezados": {
            seg_id: [
                [p["inicio"], p["texto"]] for p in _parrafos(seg.get("content", []))
            ]
            for seg_id, seg in (d.get("headers") or {}).items()
        },
    }
    return mapa


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print(__doc__)
        sys.exit(2)
    resultado = mapear(sys.argv[1])
    TEXTO_PRUEBA.write_text(
        json.dumps(resultado.pop("_texto"), ensure_ascii=False), encoding="utf-8"
    )
    SALIDA.write_text(
        json.dumps(resultado, ensure_ascii=False, indent=1), encoding="utf-8"
    )
    print(
        f"{len(resultado['marcadores'])} marcadores, {len(resultado['filas'])} filas, {len(resultado['encabezado'])} en encabezados → {SALIDA}"
    )
