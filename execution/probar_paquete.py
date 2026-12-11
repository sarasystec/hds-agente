#!/usr/bin/env python3
"""Corre las pruebas del paquete de HDS: casos que tienen que salir y casos que tienen que detenerse.

Cada caso arma su contenido.json (desde el ejemplo del paquete, la prueba de Unilever o la
cotización base) con una variación, corre el script de la skill y compara la salida con lo
esperado. Las imágenes son rectángulos de color generados aquí: se prueba el comportamiento,
no la foto. Las fechas de la cotización se escriben relativas a hoy para que la prueba no
caduque.

Uso:
  python probar_paquete.py            # todos los casos, con PDF si hay LibreOffice
  python probar_paquete.py --rapido   # sin exportar PDF
  python probar_paquete.py --json

Depende de: python-pptx, python-docx, fonttools, pillow, pymupdf o pdfplumber; LibreOffice
para los casos que exportan PDF (sin él, esos casos se saltan y se dice).
"""

from __future__ import annotations

import argparse
import copy
import datetime as dt
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

AQUI = Path(__file__).resolve().parent.parent
SKILL = AQUI / "propuestas-hds"
PROPUESTA = SKILL / "scripts" / "documentos_hds.py"
COTIZACION = SKILL / "scripts" / "cotizacion_hds.py"
EJEMPLO = SKILL / "ejemplos" / "contenido-ejemplo.json"
UNILEVER = AQUI / "pruebas-del-paquete" / "unilever-contenido.json"
COTIZACION_BASE = AQUI / "pruebas-del-paquete" / "cotizacion-base.json"
TEXTO_DOCS = AQUI / "pruebas-del-paquete" / "plantilla-docs-texto.json"
MAPA_DOCS = SKILL / "assets" / "mapa-cotizacion-docs.json"
MARCADOR = re.compile(r"\[[^\[\]]{1,120}\]")
# posiciones de Docs que no son texto (inicio de tabla, fila o celda) y la segunda unidad
# UTF-16 de un carácter fuera del plano básico
ESTRUCTURA, SEGUNDA_MITAD = "\x00", "\x01"

IMAGENES = {
    # nombre de archivo: (ancho, alto, color)
    "portada.png": (1600, 1000, (10, 140, 235)),
    "objetivos.png": (1200, 960, (42, 45, 128)),
    "cierre.png": (1600, 1000, (11, 111, 192)),
    "logo-mbti.png": (400, 200, (181, 232, 0)),
    "logo-tki.png": (400, 400, (42, 45, 128)),
    "logo-mbti-unilever.png": (1000, 1000, (181, 232, 0)),
    "logo-firob-provisional.png": (1000, 1000, (42, 45, 128)),
    "grafica-tki.png": (1000, 1100, (220, 230, 245)),
    "grafica-mbti.png": (1473, 786, (220, 230, 245)),
    "tira.png": (1400, 10, (10, 140, 235)),
}


def _imagenes(carpeta: Path) -> None:
    from PIL import Image, ImageDraw

    destino = carpeta / "imagenes"
    destino.mkdir(parents=True, exist_ok=True)
    for nombre, (ancho, alto, color) in IMAGENES.items():
        imagen = Image.new("RGB", (ancho, alto), color)
        ImageDraw.Draw(imagen).rectangle(
            [ancho * 0.3, alto * 0.3, ancho * 0.7, alto * 0.7], fill=(255, 255, 255)
        )
        imagen.save(destino / nombre)
    (destino / "rota.png").write_text("no soy una imagen")


def _ejemplo() -> dict:
    return json.loads(EJEMPLO.read_text(encoding="utf-8"))


def _unilever() -> dict:
    contenido = json.loads(UNILEVER.read_text(encoding="utf-8"))
    contenido["imagenes"]["logo_producto_1"] = "imagenes/logo-mbti-unilever.png"
    return contenido


def _cotizacion() -> dict:
    contenido = json.loads(COTIZACION_BASE.read_text(encoding="utf-8"))
    hoy = dt.date.today()
    contenido["fechas"] = {
        "emision": hoy.isoformat(),
        "vigencia": (hoy + dt.timedelta(days=20)).isoformat(),
    }
    return contenido


def _unidades(texto: str) -> list[str]:
    """Un elemento por unidad UTF-16, como cuenta Google las posiciones."""
    salida = []
    for c in texto:
        salida.append(c)
        if ord(c) > 0xFFFF:
            salida.append(SEGUNDA_MITAD)
    return salida


def simular_docs(solicitudes: list[dict]) -> tuple[str, list[str]]:
    """Aplica las solicitudes al texto guardado de la plantilla de Docs, sin Google.

    Devuelve el texto final y los problemas: una inserción o un borrado que cae sobre una
    posición de estructura (tabla, fila, celda) es un índice corrido, igual que en Google.
    """
    texto = json.loads(TEXTO_DOCS.read_text(encoding="utf-8"))
    filas = json.loads(MAPA_DOCS.read_text(encoding="utf-8"))["filas"]
    segmentos: dict[str | None, list[str]] = {}
    for clave, parrafos in [(None, texto["cuerpo"])] + list(
        texto["encabezados"].items()
    ):
        fin = max(i + len(t.encode("utf-16-le")) // 2 for i, t in parrafos)
        chars = [ESTRUCTURA] * fin
        for inicio, contenido in parrafos:
            unidades = _unidades(contenido)
            chars[inicio : inicio + len(unidades)] = unidades
        segmentos[clave] = chars
    problemas: list[str] = []
    insertados: list[str] = []
    for n, solicitud in enumerate(solicitudes):
        ((tipo, datos),) = solicitud.items()
        if tipo == "insertText":
            lugar = datos["location"]
            chars = segmentos[lugar.get("segmentId")]
            i = lugar["index"]
            if chars[i - 1] == ESTRUCTURA:
                problemas.append(f"solicitud {n}: inserta fuera de un párrafo ({i}).")
            chars[i:i] = _unidades(datos["text"])
            insertados.append(datos["text"])
        elif tipo == "deleteContentRange":
            r = datos["range"]
            chars = segmentos[r.get("segmentId")]
            if ESTRUCTURA in chars[r["startIndex"] : r["endIndex"]]:
                problemas.append(
                    f"solicitud {n}: borra estructura ({r['startIndex']}-{r['endIndex']})."
                )
            del chars[r["startIndex"] : r["endIndex"]]
        elif tipo == "deleteTableRow":
            celda = datos["tableCellLocation"]
            fila = next(
                f
                for f in filas.values()
                if f["tabla"] == celda["tableStartLocation"]["index"]
                and f["fila"] == celda["rowIndex"]
            )
            del segmentos[None][fila["inicio"] : fila["fin"]]
        elif tipo == "updateTableCellStyle":
            celda = datos["tableRange"]["tableCellLocation"]
            if not any(
                f["tabla"] == celda["tableStartLocation"]["index"]
                and celda["rowIndex"] < len(f.get("cebra", []))
                for f in filas.values()
            ):
                problemas.append(
                    f"solicitud {n}: cambia el fondo de una fila que no existe."
                )
        else:
            problemas.append(f"solicitud {n}: tipo {tipo} sin simular.")
    final = "".join(
        c
        for chars in segmentos.values()
        for c in chars
        if c not in (ESTRUCTURA, SEGUNDA_MITAD)
    )
    # Un índice corrido en uno deja el texto sin su primera letra y un «[» suelto:
    # cada texto escrito tiene que estar entero y no puede quedar ningún corchete.
    problemas += [
        f"el texto «{t[:40]}» no quedó entero." for t in insertados if t not in final
    ]
    if "[" in final or "]" in final:
        problemas.append("quedó un corchete suelto de un marcador.")
    return final, problemas


def _cambiar(base, cambio):
    def hacer():
        contenido = copy.deepcopy(base())
        cambio(contenido)
        return contenido

    return hacer


# (nombre, script, subcomando, contenido, salida esperada, textos que deben aparecer, exporta PDF)
CASOS = [
    (
        "propuesta: el ejemplo del paquete sale",
        PROPUESTA,
        "propuesta",
        _ejemplo,
        0,
        ["Revisión del PDF: 11 páginas"],
        True,
    ),
    (
        "propuesta: Unilever sale",
        PROPUESTA,
        "propuesta",
        _unilever,
        0,
        ["Revisión del PDF: 11 páginas"],
        True,
    ),
    (
        "propuesta: titular largo se detiene",
        PROPUESTA,
        "propuesta",
        _cambiar(
            _ejemplo,
            lambda c: c["portada"].__setitem__(
                "titular", "Fortaleciendo al equipo directivo con nuevas conversaciones"
            ),
        ),
        1,
        ["portada.titular", "caben 2"],
        False,
    ),
    (
        "propuesta: antecedente sin fuente se detiene",
        PROPUESTA,
        "propuesta",
        _cambiar(
            _ejemplo, lambda c: c["punto_de_partida"]["tarjetas"][0].pop("fuente")
        ),
        1,
        ["falta 'fuente'"],
        False,
    ),
    (
        "propuesta: cuatro conceptos no caben",
        PROPUESTA,
        "propuesta",
        _cambiar(
            _ejemplo,
            lambda c: c["inversion"]["conceptos"].append(
                {"concepto": "Viáticos", "unidades": 1, "costo_unitario": 1000}
            ),
        ),
        1,
        ["caben 3"],
        False,
    ),
    (
        "propuesta: total mal sumado se detiene",
        PROPUESTA,
        "propuesta",
        _cambiar(_unilever, lambda c: c["inversion"].__setitem__("total", 9999)),
        1,
        ["inversion.total"],
        False,
    ),
    (
        "propuesta: foto que no llega a la resolución se detiene",
        PROPUESTA,
        "propuesta",
        _cambiar(
            _ejemplo,
            lambda c: c["imagenes"].__setitem__("foto_portada", "imagenes/tira.png"),
        ),
        1,
        ["pixelada"],
        False,
    ),
    (
        "propuesta: imagen rota se detiene",
        PROPUESTA,
        "propuesta",
        _cambiar(
            _ejemplo,
            lambda c: c["imagenes"].__setitem__("foto_cierre", "imagenes/rota.png"),
        ),
        1,
        ["no es una imagen"],
        False,
    ),
    (
        "propuesta: palabra huérfana se detiene",
        PROPUESTA,
        "propuesta",
        _cambiar(
            _ejemplo,
            lambda c: c["portada"].__setitem__("titular", "Fortaleciendo al equipo"),
        ),
        1,
        ["queda sola"],
        False,
    ),
    (
        "slides: Unilever genera las solicitudes en lotes",
        PROPUESTA,
        "google",
        _cambiar(
            _unilever,
            lambda c: c.__setitem__(
                "imagenes", {k: "ID-DE-PRUEBA" for k in c["imagenes"]}
            ),
        ),
        0,
        ["solicitudes en", "lote-01.json"],
        False,
    ),
    (
        "slides: falta una imagen y no se escribe nada",
        PROPUESTA,
        "google",
        _cambiar(
            _unilever,
            lambda c: c.__setitem__("imagenes", {"foto_portada": "ID-DE-PRUEBA"}),
        ),
        1,
        ["falta el archivo de Drive"],
        False,
    ),
    (
        "slides: un texto que no cabe tampoco pasa",
        PROPUESTA,
        "google",
        _cambiar(
            _unilever,
            lambda c: (
                c.__setitem__("imagenes", {k: "ID-DE-PRUEBA" for k in c["imagenes"]}),
                c["portada"].__setitem__(
                    "titular",
                    "Fortaleciendo al equipo directivo con nuevas conversaciones",
                ),
            ),
        ),
        1,
        ["portada.titular"],
        False,
    ),
    (
        "cotización: el caso base sale",
        COTIZACION,
        "cotizacion",
        _cotizacion,
        0,
        ["Revisión del PDF: 3 páginas"],
        True,
    ),
    (
        "cotización: con descuento autorizado sale",
        COTIZACION,
        "cotizacion",
        _cambiar(
            _cotizacion,
            lambda c: (
                c.__setitem__(
                    "parrafo",
                    "El Strong compara los intereses de cada estudiante.",
                ),
                c.__setitem__(
                    "nota_operativa", "Programamos las aplicaciones contigo."
                ),
                c["inversion"].__setitem__(
                    "descuento",
                    {
                        "porcentaje": 15,
                        "motivo": "por volumen",
                        "vigencia": c["fechas"]["vigencia"],
                        "autorizado_por": "PRUEBA",
                    },
                ),
            ),
        ),
        0,
        ["Revisión del PDF: 3 páginas"],
        True,
    ),
    (
        "docs: el Tec da sus lotes y no queda ningún marcador",
        COTIZACION,
        "google",
        _cotizacion,
        0,
        ["solicitudes en", "doc:Reporte Strong · 350 × $700", "doc:$284,200 MXN"],
        False,
    ),
    (
        "docs: dos conceptos con descuento e IVA",
        COTIZACION,
        "google",
        _cambiar(
            _cotizacion,
            lambda c: (
                c["inversion"]["conceptos"].append(
                    {"concepto": "Booklet", "cantidad": 350, "unitario": 380}
                ),
                c["inversion"].__setitem__(
                    "descuento",
                    {
                        "porcentaje": 15,
                        "motivo": "volumen",
                        "vigencia": c["fechas"]["vigencia"],
                        "autorizado_por": "prueba",
                    },
                ),
            ),
        ),
        0,
        ["doc:Booklet · 350 × $380", "doc:Ahorras $56,700", "doc:$372,708 MXN"],
        False,
    ),
    (
        "docs: USD sin impuesto quita la fila del IVA",
        COTIZACION,
        "google",
        _cambiar(
            _cotizacion,
            lambda c: (
                c["inversion"].pop("impuesto"),
                c["inversion"].__setitem__("moneda", "USD"),
                c["inversion"].__setitem__("exencion", "más impuestos locales"),
            ),
        ),
        0,
        ["doc:más impuestos locales"],
        False,
    ),
    (
        "docs: un descuento sin autorización no da lotes",
        COTIZACION,
        "google",
        _cambiar(
            _cotizacion,
            lambda c: c["inversion"].__setitem__(
                "descuento",
                {
                    "porcentaje": 15,
                    "motivo": "volumen",
                    "vigencia": c["fechas"]["vigencia"],
                },
            ),
        ),
        1,
        ["autorizado_por", "No se escribió nada"],
        False,
    ),
    (
        "cotización: dos conceptos caben en sus 3 páginas",
        COTIZACION,
        "cotizacion",
        _cambiar(
            _cotizacion,
            lambda c: c["inversion"]["conceptos"].append(
                {"concepto": "Booklet", "cantidad": 350, "unitario": 380}
            ),
        ),
        0,
        ["Revisión del PDF: 3 páginas"],
        True,
    ),
    (
        "cotización: descuento sin autorización y MXN sin IVA se detienen",
        COTIZACION,
        "cotizacion",
        _cambiar(
            _cotizacion,
            lambda c: (
                c["inversion"].pop("impuesto"),
                c["inversion"].__setitem__(
                    "descuento",
                    {
                        "porcentaje": 15,
                        "motivo": "volumen",
                        "vigencia": c["fechas"]["vigencia"],
                    },
                ),
            ),
        ),
        1,
        ["autorizado_por", "IVA 16"],
        False,
    ),
    (
        "cotización: unitario en cero se detiene",
        COTIZACION,
        "cotizacion",
        _cambiar(
            _cotizacion,
            lambda c: c["inversion"]["conceptos"][0].__setitem__("unitario", 0),
        ),
        1,
        ["mayores que cero"],
        False,
    ),
    (
        "cotización: concepto negativo se detiene",
        COTIZACION,
        "cotizacion",
        _cambiar(
            _cotizacion,
            lambda c: c["inversion"]["conceptos"].append(
                {"concepto": "Ajuste", "cantidad": 1, "unitario": -100000}
            ),
        ),
        1,
        ["mayores que cero"],
        False,
    ),
    (
        "cotización: IVA escrito como 0.16 se detiene",
        COTIZACION,
        "cotizacion",
        _cambiar(
            _cotizacion,
            lambda c: c["inversion"]["impuesto"].__setitem__("porcentaje", 0.16),
        ),
        1,
        ["IVA en México es 16"],
        False,
    ),
    (
        "cotización: concepto por confirmar se detiene",
        COTIZACION,
        "cotizacion",
        _cambiar(
            _cotizacion,
            lambda c: c["inversion"]["conceptos"].append(
                {"concepto": "Material", "por_confirmar": True}
            ),
        ),
        1,
        ["no lleva conceptos sin precio"],
        False,
    ),
    (
        "cotización: tres conceptos no caben",
        COTIZACION,
        "cotizacion",
        _cambiar(
            _cotizacion,
            lambda c: c["inversion"]["conceptos"].extend(
                [
                    {"concepto": "Booklet", "cantidad": 1, "unitario": 380},
                    {"concepto": "Feedback", "cantidad": 1, "unitario": 4000},
                ]
            ),
        ),
        1,
        ["caben 2"],
        False,
    ),
    (
        "cotización: vigencia del descuento fuera de rango se detiene",
        COTIZACION,
        "cotizacion",
        _cambiar(
            _cotizacion,
            lambda c: c["inversion"].__setitem__(
                "descuento",
                {
                    "porcentaje": 10,
                    "motivo": "x",
                    "vigencia": "2025-01-01",
                    "autorizado_por": "PRUEBA",
                },
            ),
        ),
        1,
        ["descuento.vigencia"],
        False,
    ),
    (
        "cotización: cantidad «nan» se detiene sin romperse",
        COTIZACION,
        "cotizacion",
        _cambiar(
            _cotizacion,
            lambda c: c["inversion"]["conceptos"][0].__setitem__("cantidad", "nan"),
        ),
        1,
        ["mayores que cero"],
        False,
    ),
    (
        "cotización: cotización vencida se detiene",
        COTIZACION,
        "cotizacion",
        _cambiar(
            _cotizacion, lambda c: c["fechas"].__setitem__("vigencia", "2025-01-15")
        ),
        1,
        ["ya venció"],
        False,
    ),
]


def _hay_libreoffice() -> bool:
    return any(
        shutil.which(c) or Path(c).exists()
        for c in (
            "soffice",
            "libreoffice",
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        )
    )


def main() -> int:
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument("--rapido", action="store_true", help="no exporta PDF")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    con_pdf = not args.rapido and _hay_libreoffice()
    resultados = []
    with tempfile.TemporaryDirectory() as tmp:
        carpeta = Path(tmp)
        _imagenes(carpeta)
        for n, (nombre, script, comando, base, esperado, textos, exporta) in enumerate(
            CASOS
        ):
            if exporta and not con_pdf:
                resultados.append(
                    {
                        "caso": nombre,
                        "ok": None,
                        "detalle": "saltado: sin LibreOffice o con --rapido",
                    }
                )
                continue
            ruta = carpeta / f"caso-{n:02d}.json"
            ruta.write_text(json.dumps(base(), ensure_ascii=False), encoding="utf-8")
            salida = carpeta / f"salida-{n:02d}"
            salida_google = None
            if comando == "google":
                salida.mkdir()
                salida = salida_google = salida / "solicitudes.json"
            orden = [
                sys.executable,
                str(script),
                comando,
                str(ruta),
                "--salida",
                str(salida),
            ]
            if not exporta and comando != "google":
                orden.append("--sin-pdf")
            corrida = subprocess.run(orden, capture_output=True, text=True, timeout=300)
            salida = corrida.stdout + corrida.stderr
            documento = ""
            if script == COTIZACION and comando == "google" and corrida.returncode == 0:
                try:
                    documento, problemas = simular_docs(
                        json.loads(salida_google.read_text(encoding="utf-8"))
                    )
                except (KeyError, IndexError, StopIteration, ValueError) as error:
                    documento, problemas = "", [f"la simulación se rompió: {error!r}"]
                restos = sorted(set(MARCADOR.findall(documento)))
                salida += "".join(f"\nSIMULACIÓN: {p}" for p in problemas)
                if restos:
                    salida += f"\nSIMULACIÓN: quedaron marcadores {restos}"
                if problemas or restos:
                    corrida.returncode = 9
            faltan = [
                t
                for t in textos
                if (t[4:] not in documento if t.startswith("doc:") else t not in salida)
            ]
            ok = (
                corrida.returncode == esperado
                and not faltan
                and "Traceback" not in salida
            )
            detalle = (
                ""
                if ok
                else f"salió {corrida.returncode} (esperado {esperado}); faltó {faltan}; {salida.strip()[-400:]}"
            )
            resultados.append({"caso": nombre, "ok": ok, "detalle": detalle})
    fallidos = [r for r in resultados if r["ok"] is False]
    if args.json:
        print(
            json.dumps(
                {"ok": not fallidos, "resultados": resultados}, ensure_ascii=False
            )
        )
    else:
        for r in resultados:
            marca = "SALTADO" if r["ok"] is None else ("OK" if r["ok"] else "FALLA")
            print(
                f"[{marca}] {r['caso']}"
                + (
                    f"\n        {r['detalle']}"
                    if r["detalle"] and r["ok"] is not True
                    else ""
                )
            )
        print(f"\n{len(resultados) - len(fallidos)} de {len(resultados)} sin falla.")
    return 1 if fallidos else 0


if __name__ == "__main__":
    sys.exit(main())
