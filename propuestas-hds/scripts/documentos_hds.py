#!/usr/bin/env python3
"""Llena la plantilla de propuesta de HDS sin que un texto se monte sobre otro.

El agente no dibuja la propuesta: escribe un contenido.json y este script lo pone
en la plantilla oficial. Antes de escribir mide cada texto con la fuente Poppins
real contra el espacio libre de su caja. Si algo no cabe, falta un dato o la
aritmética no cuadra, no emite nada y dice qué corregir.

Uso:
  python documentos_hds.py propuesta contenido.json --salida carpeta/
  python documentos_hds.py propuesta contenido.json --salida carpeta/ --borrador
  python documentos_hds.py campos            # lista los campos y cuánto cabe en cada uno
  python documentos_hds.py revisar-pdf archivo.pdf

Sin --borrador, cualquier error detiene la emisión (regla de la guía: si falta un
dato marcado, la propuesta no se emite). Con --borrador escribe el .pptx con los
faltantes a la vista, para revisión interna, y nunca exporta el PDF.
"""

from __future__ import annotations

import argparse
import copy
import json
import math
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from fontTools.ttLib import TTFont
from pptx import Presentation
from pptx.util import Emu

RAIZ = Path(__file__).resolve().parent.parent
ASSETS = RAIZ / "assets"
FUENTES = ASSETS / "fuentes"
PLANTILLA_PROPUESTA = ASSETS / "plantilla-propuesta-hds.pptx"
MAPA_PROPUESTA = ASSETS / "mapa-propuesta.json"

EMU_POR_PULGADA = 914400
ALTO_DIAPOSITIVA = 5.625
ALTO_LINEA_EM = 1.40  # Poppins mide 1,4 em; PowerPoint la dibuja a ~1,37 (ejemplo de Columbia) y LibreOffice a ~1,2. Se usa el peor caso
HOLGURA_ANCHO = 1.015  # medido contra LibreOffice el 2026-12-10: el ancho calculado coincide al 1-2 %; 1,5 % de margen por PowerPoint
MARCADOR = re.compile(r"\[[^\[\]]{1,120}\]")
NS_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


class ErrorContenido(Exception):
    pass


# --------------------------------------------------------------------------- medición


class Medidor:
    """Ancho real de un texto en Poppins, y en cuántas líneas se parte en una caja."""

    def __init__(self, holgura: float = HOLGURA_ANCHO) -> None:
        """holgura > 1 mide el texto un poco más ancho (para no montarse); 1.0 mide justo
        (lo que más cabe en una línea, que es donde aparecen las palabras huérfanas)."""
        self._holgura = holgura
        self._fuentes = {}
        for peso in ("Regular", "Bold"):
            fuente = TTFont(FUENTES / f"Poppins-{peso}.ttf")
            self._fuentes[peso] = (
                fuente.getBestCmap(),
                fuente["hmtx"].metrics,
                fuente["head"].unitsPerEm,
            )

    def ancho(self, texto: str, negrita: bool, puntos: float) -> float:
        cmap, metricas, upm = self._fuentes["Bold" if negrita else "Regular"]
        unidades = 0
        for caracter in texto:
            glifo = cmap.get(ord(caracter)) or cmap.get(ord("M"))
            unidades += metricas[glifo][0]
        return unidades / upm * puntos / 72 * self._holgura

    def lineas(
        self, texto: str, negrita: bool, puntos: float, ancho_caja: float
    ) -> list[str]:
        resultado: list[str] = []
        for parrafo in texto.split("\n"):
            palabras = parrafo.split(" ")
            actual = ""
            for palabra in palabras:
                propuesta = f"{actual} {palabra}".strip() if actual else palabra
                if self.ancho(propuesta, negrita, puntos) <= ancho_caja:
                    actual = propuesta
                    continue
                if actual:
                    resultado.append(actual)
                actual = palabra
                while (
                    self.ancho(actual, negrita, puntos) > ancho_caja and len(actual) > 1
                ):
                    corte = len(actual)
                    while (
                        corte > 1
                        and self.ancho(actual[:corte], negrita, puntos) > ancho_caja
                    ):
                        corte -= 1
                    resultado.append(actual[:corte])
                    actual = actual[corte:]
            resultado.append(actual)
        return resultado


# --------------------------------------------------------------------------- geometría


def _caja(forma) -> tuple[float, float, float, float]:
    x = forma.left / EMU_POR_PULGADA
    y = forma.top / EMU_POR_PULGADA
    return x, y, x + forma.width / EMU_POR_PULGADA, y + forma.height / EMU_POR_PULGADA


def espacio_libre(diapositiva, forma, ancla: str) -> float:
    """Alto disponible para el texto antes de tocar otra pieza de la diapositiva."""
    x0, y0, x1, y1 = _caja(forma)
    if ancla in ("ctr", "b"):
        return (
            y1 - y0
        )  # centrado: crece hacia arriba y hacia abajo, se queda en su caja
    limite = (
        ALTO_DIAPOSITIVA - 0.45
    )  # el pie de página de la plantilla empieza en 5,16 in
    for otra in diapositiva.shapes:
        if otra.shape_id == forma.shape_id:
            continue
        a0, b0, a1, b1 = _caja(otra)
        if a1 - a0 >= 9.9 and b1 - b0 >= 5.5:
            continue  # imagen de fondo a sangre completa
        if abs(a0 - x0) < 0.01 and abs(b0 - y0) < 0.01 and abs(a1 - x1) < 0.01:
            continue  # el fondo de la propia etiqueta
        contiene = (
            a0 <= x0 + 0.01 and a1 >= x1 - 0.01 and b0 <= y0 + 0.01 and b1 >= y1 - 0.01
        )
        if contiene:
            limite = min(limite, b1 - 0.03)
            continue
        solapa_horizontal = min(a1, x1) - max(a0, x0) > 0.05
        if solapa_horizontal and b0 > y0 + 0.02:
            limite = min(limite, b0 - 0.02)
    return limite - y0


def _estilo(forma) -> tuple[float, bool, float, str]:
    """Tamaño, negrita, interlineado y ancla del primer texto de la caja."""
    cuerpo = forma._element.txBody
    puntos, negrita = 10.0, False
    for rpr in cuerpo.iter(f"{NS_A}rPr"):
        if rpr.get("sz"):
            puntos = int(rpr.get("sz")) / 100
            negrita = rpr.get("b") == "1"
            break
    pct = cuerpo.find(f".//{NS_A}lnSpc/{NS_A}spcPct")
    interlineado = int(pct.get("val")) / 100000 if pct is not None else 1.0
    cuerpo_pr = cuerpo.find(f"{NS_A}bodyPr")
    ancla = (cuerpo_pr.get("anchor") if cuerpo_pr is not None else None) or "t"
    return puntos, negrita, interlineado, ancla


def capacidad(
    diapositiva, forma, max_guia: int
) -> tuple[int, float, float, bool, float]:
    puntos, negrita, interlineado, ancla = _estilo(forma)
    alto_linea = puntos * ALTO_LINEA_EM * interlineado / 72
    libre = espacio_libre(diapositiva, forma, ancla)
    holgura = 0.06 if ancla in ("ctr", "b") else 0.0
    caben = max(1, math.floor((libre + holgura) / alto_linea))
    return (
        min(max_guia, caben),
        puntos,
        forma.width / EMU_POR_PULGADA,
        negrita,
        interlineado,
    )


# --------------------------------------------------------------------------- contenido


def valor(contenido: dict, ruta: str):
    actual = contenido
    for parte in ruta.split("."):
        if isinstance(actual, list):
            indice = int(parte)
            actual = actual[indice] if indice < len(actual) else None
        elif isinstance(actual, dict):
            actual = actual.get(parte)
        else:
            return None
        if actual is None:
            return None
    return actual


class TipoInvalido(ValueError):
    pass


def _texto(dato) -> str | None:
    """Texto de un campo: acepta texto, números o {"texto": ...}. Cualquier otra cosa
    (sí/no, listas, objetos) es un error del contenido, no algo que se escribe tal cual."""
    if dato is None:
        return None
    if isinstance(dato, dict):
        if "texto" not in dato:
            return None
        dato = dato["texto"]
    if isinstance(dato, bool) or not isinstance(dato, (str, int, float)):
        raise TipoInvalido(
            f"tiene que ser texto y llegó {type(dato).__name__}: {dato!r}"
        )
    if isinstance(dato, (int, float)):
        return _numero(dato)
    return dato.strip() or None


def _flotante(dato) -> float | None:
    """Número finito o None: sí/no, texto, «nan» o infinito no son cifras."""
    if isinstance(dato, bool):
        return None
    try:
        numero = float(dato)
    except (TypeError, ValueError):
        return None
    return numero if math.isfinite(numero) else None


# Cuántos elementos trae cada lista de la plantilla: ni más (se perderían) ni menos.
LONGITUDES = {
    "punto_de_partida.tarjetas": 3,
    "proposito.verbos": 3,
    "enfoque.productos": 2,
    "objetivos.lista": 5,
    "proceso.etapas": 4,
    "alcance.entregables": 4,
}
NOMBRE_ARCHIVO = re.compile(r"[a-z0-9]+(?:-[a-z0-9]+)*")
TAMANO_LOTE = 60  # solicitudes por llamada a Google: lo que el agente copia sin errores
PPP_MINIMO = 150  # puntos por pulgada para que una foto recortada no se vea pixelada


def formato_dinero(monto: float, moneda: str, decimales: int | None = None) -> str:
    """Sin decimales si la cifra es entera, salvo que se pidan: en una misma columna
    todas las cifras llevan los mismos decimales."""
    if decimales is None:
        decimales = 0 if abs(monto - round(monto)) < 0.005 else 2
    cifra = f"{monto:,.{decimales}f}"
    return f"${cifra} {moneda}".strip()


def revisar_reglas(contenido: dict) -> list[str]:
    """Reglas de contenido que la plantilla no puede ver: fuentes, aritmética, consistencia."""
    errores = []

    archivo = contenido.get("archivo", "propuesta-hds")
    if not isinstance(archivo, str) or not NOMBRE_ARCHIVO.fullmatch(archivo):
        errores.append(
            f"archivo: «{archivo}» tiene que ir en minúsculas, sin tildes ni espacios, con guiones."
        )

    for ruta, cantidad in LONGITUDES.items():
        lista = valor(contenido, ruta)
        if lista is None:
            continue  # el faltante se reporta campo por campo
        if not isinstance(lista, list):
            errores.append(f"{ruta}: tiene que ser una lista de {cantidad}.")
        elif len(lista) != cantidad:
            errores.append(
                f"{ruta}: la plantilla tiene {cantidad} y llegaron {len(lista)}. "
                "Lo que sobra no se ve en el documento; si hace falta otro número, se decide con Marketing."
            )

    # Punto de partida: cada antecedente sale de la ficha o la transcripción, nunca de una inferencia.
    for i, tarjeta in enumerate(valor(contenido, "punto_de_partida.tarjetas") or []):
        if i == 2:
            continue  # la tercera tarjeta es el siguiente paso que propone HDS
        fuente = tarjeta.get("fuente") if isinstance(tarjeta, dict) else None
        if not (isinstance(fuente, str) and fuente.strip()):
            errores.append(
                f"punto_de_partida.tarjetas.{i}: falta 'fuente' (la frase o el campo de la ficha de donde sale). "
                "Si no hay fuente, el antecedente no va: es 'Información insuficiente'."
            )

    inversion = contenido.get("inversion") or {}
    moneda = inversion.get("moneda", "MXN")
    conceptos = inversion.get("conceptos") or []
    if not conceptos:
        errores.append("inversion.conceptos: la tabla de inversión está vacía.")
    participantes = inversion.get("participantes")
    sin_confirmar_n = participantes in (None, "", "N")
    if not sin_confirmar_n and _flotante(participantes) is None:
        errores.append(
            "inversion.participantes: tiene que ser un número, o no ir si todavía no se sabe."
        )
    total = 0.0
    por_persona = (
        0.0  # lo que se cobra por participante mientras el número no está confirmado
    )
    con_precio = 0
    hay_por_confirmar = False
    for i, fila in enumerate(conceptos):
        if not isinstance(fila, dict):
            errores.append(
                f"inversion.conceptos.{i}: cada concepto tiene que ser un objeto con concepto, unidades y costo_unitario."
            )
            continue
        try:
            nombre = _texto(fila.get("concepto"))
        except TipoInvalido as error:
            errores.append(f"inversion.conceptos.{i}.concepto: {error}")
            nombre = None
        if not nombre:
            errores.append(
                f"inversion.conceptos.{i}.concepto: falta el nombre del concepto."
            )
        if fila.get("por_confirmar"):
            hay_por_confirmar = True
            continue
        unitario = _flotante(fila.get("costo_unitario"))
        if unitario is None:
            errores.append(
                f"inversion.conceptos.{i}: costo_unitario tiene que ser un número (o marcar por_confirmar)."
            )
            continue
        if fila.get("por_participante") and sin_confirmar_n:
            fila["_importe_texto"] = f"{formato_dinero(unitario, moneda)} × N"
            fila["_unidades"] = "N"
            por_persona += unitario
            con_precio += 1
            continue
        unidades = _flotante(
            participantes if fila.get("por_participante") else fila.get("unidades")
        )
        if unidades is None:
            errores.append(
                f"inversion.conceptos.{i}: unidades tiene que ser un número (o marcar por_confirmar)."
            )
            continue
        importe = round(unidades * unitario, 2)
        if "importe" in fila:
            declarado = _flotante(fila["importe"])
            if declarado is None or abs(declarado - importe) > 0.01:
                errores.append(
                    f"inversion.conceptos.{i}: el importe dice {fila['importe']} y unidades × costo da {importe}."
                )
        fila["_importe"] = importe
        fila["_unidades"] = _numero(unidades)
        total += importe
        con_precio += 1
    if conceptos and not con_precio:
        errores.append(
            "inversion.conceptos: ningún concepto tiene precio; una propuesta no sale con total en $0. "
            "Es 'Información insuficiente' hasta tener al menos una tarifa."
        )
    if "total" in inversion:
        declarado = _flotante(inversion["total"])
        if declarado is None or abs(declarado - total) > 0.01:
            errores.append(
                f"inversion.total: dice {inversion['total']} y la suma de importes da {round(total, 2)}."
            )
    inversion["_total"] = round(total, 2)
    notas = str(inversion.get("notas", "")).lower()
    if por_persona:
        inversion["total_texto"] = (
            f"{formato_dinero(total, '').strip()} + {formato_dinero(por_persona, '').strip()} × N {moneda}"
        )
        if "participantes" not in notas or "por confirmar" not in notas:
            errores.append(
                "inversion.notas: el total depende del número de participantes (N); la nota tiene que decir "
                "que el número de participantes está por confirmar."
            )
    else:
        inversion["total_texto"] = formato_dinero(total, moneda)
    if hay_por_confirmar and "por confirmar" not in notas:
        errores.append(
            "inversion.notas: hay conceptos sin tarifa fuera del total; la nota tiene que decir que están por confirmar."
        )

    # Las cifras del alcance (diap. 9) deben coincidir con las unidades de la inversión (diap. 10).
    por_concepto = {
        str(f.get("concepto", "")).strip().lower(): f
        for f in conceptos
        if isinstance(f, dict)
    }
    for i, entregable in enumerate(valor(contenido, "alcance.entregables") or []):
        if not isinstance(entregable, dict):
            continue
        ref = str(entregable.get("concepto", "")).strip().lower()
        if not ref:
            continue
        fila = por_concepto.get(ref)
        if fila is None:
            errores.append(
                f"alcance.entregables.{i}: el concepto '{entregable.get('concepto')}' no está en la tabla de inversión."
            )
            continue
        if fila.get("por_confirmar") or "_unidades" not in fila:
            continue
        cifra = str(entregable.get("cifra", "")).strip()
        cifra = cifra.upper() if cifra.upper() == "N" else _numero(cifra)
        if cifra != fila["_unidades"]:
            errores.append(
                f"alcance.entregables.{i}: la cifra ({entregable.get('cifra')}) no coincide con las unidades "
                f"de '{fila.get('concepto')}' en la inversión ({fila['_unidades']})."
            )

    cliente = contenido.get("cliente") or {}
    if cliente.get("nombre"):
        cliente.setdefault("nombre_mayusculas", str(cliente["nombre"]).upper())
    return errores


def _numero(dato) -> str:
    if dato is None or isinstance(dato, bool):
        raise TipoInvalido(f"se esperaba un número y llegó {dato!r}")
    try:
        numero = float(dato)
    except (TypeError, ValueError):
        return str(dato)
    return str(int(numero)) if numero.is_integer() else str(numero)


# --------------------------------------------------------------------------- escritura


def _reemplazar(forma, marcador: str, texto: str) -> bool:
    for parrafo in forma.text_frame.paragraphs:
        for corrida in parrafo.runs:
            if marcador in corrida.text:
                corrida.text = corrida.text.replace(marcador, texto)
                return True
        unido = "".join(c.text for c in parrafo.runs)
        if marcador in unido and parrafo.runs:
            parrafo.runs[0].text = unido.replace(marcador, texto)
            for corrida in parrafo.runs[1:]:
                corrida.text = ""
            return True
    return False


def _forma(diapositiva, shape_id: int):
    for forma in diapositiva.shapes:
        if forma.shape_id == shape_id:
            return forma
    raise ErrorContenido(f"La plantilla cambió: no encuentro la caja {shape_id}.")


def _llenar_tabla(
    diapositiva, contenido: dict, filas_max: int, errores: list[str]
) -> None:
    tabla_forma = next(f for f in diapositiva.shapes if f.has_table)
    tabla = tabla_forma.table
    inversion = contenido.get("inversion") or {}
    moneda = inversion.get("moneda", "MXN")
    conceptos = inversion.get("conceptos") or []
    if len(conceptos) > filas_max:
        errores.append(
            f"inversion.conceptos: son {len(conceptos)} filas y caben {filas_max} antes del total. Agrupa conceptos."
        )
        conceptos = conceptos[:filas_max]
    tbl = tabla._tbl
    filas = tbl.findall(f"{NS_A}tr")
    modelo = filas[-1]
    while len(tbl.findall(f"{NS_A}tr")) - 1 < len(conceptos):
        tbl.append(copy.deepcopy(modelo))
    while len(tbl.findall(f"{NS_A}tr")) - 1 > max(len(conceptos), 1):
        tbl.remove(tbl.findall(f"{NS_A}tr")[-1])
    medidor = Medidor()
    # Si alguna cifra de la tabla lleva centavos, todas las cifras de la tabla los llevan.
    cifras = [
        v
        for f in conceptos
        if isinstance(f, dict)
        for v in (_flotante(f.get("costo_unitario")), f.get("_importe"))
        if isinstance(v, (int, float))
    ]
    decimales = 2 if any(abs(v - round(v)) >= 0.005 for v in cifras) else 0
    ancho_concepto = (
        tabla.columns[0].width / EMU_POR_PULGADA - 0.4
    )  # márgenes de celda de 0,2 in
    filas_texto: list[list[str]] = []
    inversion["_filas_tabla"] = (
        filas_texto  # lo usa también la versión de Google Slides
    )
    for i, fila in enumerate(conceptos, start=1):
        if not isinstance(fila, dict):
            continue  # ya reportado en revisar_reglas
        nombre = fila.get("concepto") if isinstance(fila.get("concepto"), str) else "—"
        if fila.get("por_confirmar"):
            unidades = fila.get("unidades")
            celdas = [
                nombre,
                "—" if unidades is None else str(unidades),
                "Por confirmar",
                "Por confirmar",
            ]
        elif fila.get("_importe_texto"):
            celdas = [
                nombre,
                "N",
                formato_dinero(float(fila["costo_unitario"]), moneda, decimales),
                fila["_importe_texto"],
            ]
        elif "_importe" in fila:
            celdas = [
                nombre,
                fila.get("unidades_texto") or fila["_unidades"],
                formato_dinero(float(fila["costo_unitario"]), moneda, decimales),
                formato_dinero(fila["_importe"], moneda, decimales),
            ]
        else:
            celdas = [nombre, "—", "—", "—"]  # fila con error, ya reportado
        filas_texto.append([str(c) for c in celdas])
        if len(medidor.lineas(str(celdas[0]), True, 9, ancho_concepto)) > 2:
            errores.append(
                f"inversion.conceptos.{i - 1}: el concepto ocupa más de 2 líneas en la tabla. Acórtalo."
            )
        for j, texto in enumerate(celdas[1:], start=1):
            ancho_celda = tabla.columns[j].width / EMU_POR_PULGADA - 0.4
            if len(medidor.lineas(str(texto), j > 1, 9, ancho_celda)) > 1:
                errores.append(
                    f"inversion.conceptos.{i - 1}: «{texto}» no cabe en una línea de su columna. Acórtalo."
                )
        for j, texto in enumerate(celdas):
            celda = tabla.cell(i, j)
            corridas = celda.text_frame.paragraphs[0].runs
            if corridas:
                corridas[0].text = str(texto)
                for extra in corridas[1:]:
                    extra.text = ""
            else:
                celda.text_frame.paragraphs[0].text = str(texto)
    tabla_forma.height = Emu(sum(f.height for f in tabla.rows))
    # La tabla crece hacia abajo; no puede llegar a la banda del total.
    banda = next((f for f in diapositiva.shapes if f.name == "Total estimado"), None)
    if banda is None:
        raise ErrorContenido(
            "La plantilla cambió: no encuentro la banda «Total estimado» de la diapositiva 10."
        )
    if banda is not None:
        fondo = (tabla_forma.top + tabla_forma.height) / EMU_POR_PULGADA
        if fondo > banda.top / EMU_POR_PULGADA - 0.02:
            errores.append(
                f"inversion.conceptos: con {len(conceptos)} filas la tabla se monta sobre el total. Agrupa conceptos."
            )


def _xml(forma) -> str:
    from lxml import etree

    return etree.tostring(forma._element).decode()


def _poner_imagen(
    diapositiva, regla: dict, ruta: Path, errores: list[str], ancla=None
) -> None:
    from PIL import Image

    if not ruta.exists():
        errores.append(f"imagenes.{regla['clave']}: no existe el archivo {ruta}.")
        return
    try:
        with Image.open(ruta) as imagen:
            ancho_px, alto_px = imagen.size
    except OSError:
        errores.append(
            f"imagenes.{regla['clave']}: {ruta.name} no es una imagen que se pueda abrir."
        )
        return
    if "area" in regla:
        area = _forma(diapositiva, regla["area"])
        x, y, w, h = area.left, area.top, area.width, area.height
    else:
        caja = _forma(diapositiva, regla["caja"])
        alto = int(regla.get("alto", 0.45) * EMU_POR_PULGADA)
        x, y, w, h = caja.left, caja.top - (alto - caja.height) // 2, caja.width, alto
        area = caja
    extra = int(regla.get("extender_izquierda", 0) * EMU_POR_PULGADA)
    x, w = x - extra, w + extra
    margen = int(regla.get("margen", 0) * EMU_POR_PULGADA)
    x, y, w, h = x + margen, y + margen, w - 2 * margen, h - 2 * margen
    proporcion_img = ancho_px / alto_px
    proporcion_area = w / h
    if regla.get("min_ancho_px") and ancho_px < regla["min_ancho_px"]:
        errores.append(
            f"imagenes.{regla['clave']}: mide {ancho_px} px de ancho y la guía pide {regla['min_ancho_px']} px o más."
        )
    if regla["modo"] == "llenar":
        # además, lo que queda visible tras recortar para llenar el área no puede verse pixelado
        visible = ancho_px * min(1.0, proporcion_area / proporcion_img)
        minimo = PPP_MINIMO * w / EMU_POR_PULGADA
        if visible < minimo:
            errores.append(
                f"imagenes.{regla['clave']}: después de recortarla para llenar el área quedan {int(visible)} px "
                f"de ancho y hacen falta {int(minimo)} para que no se vea pixelada."
            )
    if (
        regla["modo"] == "contener"
        and "area" in regla
        and not 0.25 <= proporcion_img <= 4
    ):
        errores.append(
            f"imagenes.{regla['clave']}: mide {ancho_px} × {alto_px} px; con esa proporción queda ilegible. "
            "Pide a Marketing una versión entre 1:4 y 4:1."
        )
    if regla["modo"] == "llenar":
        foto = diapositiva.shapes.add_picture(str(ruta), x, y, w, h)
        if proporcion_img > proporcion_area:
            # la guía dice dónde va lo importante de cada foto; se recorta del otro lado
            sobrante = 1 - proporcion_area / proporcion_img
            ancla = regla.get("anclar") if ancla is None else ancla
            if (
                isinstance(ancla, (int, float))
                and not isinstance(ancla, bool)
                and 0 <= ancla <= 1
            ):
                # fracción del sobrante que se recorta por la izquierda (0 = se ve el borde izquierdo)
                foto.crop_left, foto.crop_right = (
                    sobrante * ancla,
                    sobrante * (1 - ancla),
                )
            elif ancla == "derecha":
                foto.crop_left, foto.crop_right = sobrante, 0
            elif ancla == "izquierda":
                foto.crop_left, foto.crop_right = 0, sobrante
            else:
                foto.crop_left = foto.crop_right = sobrante / 2
        else:
            recorte = (1 - proporcion_img / proporcion_area) / 2
            foto.crop_top = foto.crop_bottom = recorte
    else:
        if proporcion_img > proporcion_area:
            nuevo_w, nuevo_h = w, int(w / proporcion_img)
        else:
            nuevo_w, nuevo_h = int(h * proporcion_img), h
        if 'prst="ellipse"' in _xml(area):
            # en un círculo las esquinas del logo se salen si no se mide por la diagonal
            diagonal = math.hypot(nuevo_w, nuevo_h)
            escala = min(1.0, min(w, h) / diagonal)
            nuevo_w, nuevo_h = int(nuevo_w * escala), int(nuevo_h * escala)
        izquierda = x if "caja" in regla else x + (w - nuevo_w) // 2
        foto = diapositiva.shapes.add_picture(
            str(ruta), izquierda, y + (h - nuevo_h) // 2, nuevo_w, nuevo_h
        )
    # La foto va justo encima de su área y debajo de las curvas y los textos de la plantilla.
    arbol = diapositiva.shapes._spTree
    arbol.remove(foto._element)
    area._element.addnext(foto._element)
    for shape_id in regla.get("quitar", []):
        if "caja" in regla and shape_id == regla["caja"]:
            continue
        forma = _forma(diapositiva, shape_id)
        forma._element.getparent().remove(forma._element)
    if "caja" in regla:
        area._element.getparent().remove(area._element)


def _huerfana(
    texto: str, negrita: bool, puntos: float, ancho: float, *medidores
) -> str | None:
    """La palabra que queda sola en la última línea, midiendo con margen y sin margen:
    cada programa parte las líneas un poco distinto y la huérfana puede salir en cualquiera."""
    for medidor in medidores:
        lineas = medidor.lineas(texto, negrita, puntos, ancho)
        if len(lineas) > 1 and len(lineas[-1].split()) == 1:
            return lineas[-1]
    return None


def llenar_propuesta(
    contenido: dict, salida: Path, borrador: bool, google: bool = False
) -> tuple[Path | None, list[str]]:
    """Valida, mide y llena la plantilla. Con google=True no escribe ningún archivo:
    las imágenes son archivos de Drive y solo se revisa que estén; el resto de las
    reglas y mediciones es el mismo."""
    mapa = json.loads(MAPA_PROPUESTA.read_text(encoding="utf-8"))
    errores = revisar_reglas(contenido)
    medidor = Medidor()
    medidor_justo = Medidor(holgura=1.0)
    presentacion = Presentation(str(PLANTILLA_PROPUESTA))
    diapositivas = list(presentacion.slides)
    imagenes = contenido.get("imagenes") or {}
    base = Path(contenido.get("_carpeta", "."))

    for regla in mapa["imagenes"]:
        ruta = imagenes.get(regla["clave"])
        if google:
            if not ruta and not regla.get("opcional"):
                errores.append(
                    f"imagenes.{regla['clave']}: falta el archivo de Drive (lo entrega Marketing)."
                )
            elif ruta and not isinstance(ruta, str):
                errores.append(
                    f"imagenes.{regla['clave']}: tiene que ser el ID o el enlace del archivo de Drive."
                )
            continue
        if ruta and not isinstance(ruta, str):
            errores.append(
                f"imagenes.{regla['clave']}: tiene que ser la ruta del archivo."
            )
            continue
        if not ruta:
            if not regla.get("opcional"):
                errores.append(
                    f"imagenes.{regla['clave']}: falta la imagen (la entrega Marketing)."
                )
            continue
        encuadre = (contenido.get("encuadres") or {}).get(regla["clave"])
        _poner_imagen(
            diapositivas[regla["d"] - 1],
            regla,
            (base / ruta).resolve(),
            errores,
            encuadre,
        )

    for entrada in mapa["textos"]:
        diapositiva = diapositivas[entrada["d"] - 1]
        if entrada.get("si_hay_imagen") and imagenes.get(entrada["si_hay_imagen"]):
            continue
        forma = _forma(diapositiva, entrada["id"])
        for marcador, ruta in entrada["campos"].items():
            try:
                texto = _texto(valor(contenido, ruta))
            except TipoInvalido as error:
                errores.append(f"{ruta}: {error}")
                continue
            if texto is None:
                errores.append(f"{ruta}: falta el dato.")
                continue
            if MARCADOR.search(texto):
                errores.append(
                    f"{ruta}: el texto todavía trae un marcador entre corchetes: {texto!r}."
                )
            if not _reemplazar(forma, marcador, texto):
                errores.append(
                    f"{ruta}: no encontré {marcador} en la diapositiva {entrada['d']}."
                )
        cabe, puntos, ancho, negrita, _ = capacidad(
            diapositiva, forma, entrada["max_lineas"]
        )
        final = "\n".join(p.text for p in forma.text_frame.paragraphs)
        if MARCADOR.search(final):
            continue  # ya reportado como faltante
        lineas = medidor.lineas(final, negrita, puntos, ancho)
        if len(lineas) > cabe:
            campos = ", ".join(entrada["campos"].values())
            sobra = " / ".join(lineas[cabe:])
            errores.append(
                f"{campos} (diap. {entrada['d']}): ocupa {len(lineas)} líneas y caben {cabe}. "
                f"Se montaría sobre lo de abajo. Sobra: «{sobra}»"
            )
        elif huerfana := _huerfana(
            final, negrita, puntos, ancho, medidor, medidor_justo
        ):
            campos = ", ".join(entrada["campos"].values())
            errores.append(
                f"{campos} (diap. {entrada['d']}): la palabra «{huerfana}» queda sola en la última línea. "
                "Reescríbelo un poco más corto o más largo para que no quede huérfana."
            )

    layout = next(lay for lay in presentacion.slide_layouts if lay.name == "CONTENIDO")
    pie_encontrado = False
    for forma in layout.shapes:
        if forma.has_text_frame and "[Cliente]" in forma.text_frame.text:
            pie_encontrado = True
            for marcador, ruta in mapa["pie"]["marcadores"].items():
                try:
                    texto = _texto(valor(contenido, ruta))
                except TipoInvalido as error:
                    errores.append(f"{ruta}: {error}")
                    continue
                if texto is None:
                    errores.append(
                        f"{ruta}: falta el dato (va en el pie de cada diapositiva)."
                    )
                    continue
                if not _reemplazar(forma, marcador, texto):
                    errores.append(
                        f"pie de página: la plantilla cambió y no encuentro {marcador}."
                    )
            puntos, negrita, _, _ = _estilo(forma)
            pie = forma.text_frame.text
            if (
                len(medidor.lineas(pie, negrita, puntos, forma.width / EMU_POR_PULGADA))
                > 1
            ):
                errores.append(
                    f"pie de página: «{pie}» no cabe en una línea. Acorta el tema."
                )

    if not pie_encontrado:
        raise ErrorContenido(
            "La plantilla cambió: no encuentro el pie «Propuesta para [Cliente] · [Tema]»."
        )

    _llenar_tabla(
        diapositivas[mapa["tabla_inversion"]["d"] - 1],
        contenido,
        mapa["tabla_inversion"]["filas_max"],
        errores,
    )

    # En Google las imágenes se ponen después, en Slides: sus etiquetas no cuentan como faltantes.
    etiquetas_imagen = {
        (r["d"], i)
        for r in mapa["imagenes"]
        if imagenes.get(r["clave"])
        for i in r.get("quitar", []) + [r["google"]["recibe"]]
    }
    for n, diapositiva in enumerate(diapositivas, start=1):
        for forma in diapositiva.shapes:
            if google and (n, forma.shape_id) in etiquetas_imagen:
                continue
            textos = []
            if forma.has_text_frame:
                textos.append(forma.text_frame.text)
            if forma.has_table:
                textos.extend(c.text for fila in forma.table.rows for c in fila.cells)
            for texto in textos:
                for resto in MARCADOR.findall(texto):
                    aviso = f"diap. {n}: quedó el marcador {resto} sin llenar."
                    if aviso not in errores and not any(resto in e for e in errores):
                        errores.append(aviso)

    if google or (errores and not borrador):
        return None, errores
    fijar_poppins(presentacion)
    salida.mkdir(parents=True, exist_ok=True)
    nombre = contenido.get("archivo")
    if not (isinstance(nombre, str) and NOMBRE_ARCHIVO.fullmatch(nombre)):
        nombre = "propuesta-hds"  # nunca una ruta: el error ya se reportó
    destino = salida / f"{nombre}{'-BORRADOR' if borrador else ''}.pptx"
    presentacion.save(str(destino))
    return destino, errores


def fijar_poppins(presentacion) -> None:
    """La plantilla nombra Poppins solo en el tema. LibreOffice, Google Slides y otros
    lectores a veces no lo heredan y cambian la letra, y con otra letra el texto ocupa
    otro ancho y se monta. Se escribe Poppins en cada texto."""
    from lxml import etree

    partes = [
        presentacion.slide_master,
        *presentacion.slide_layouts,
        *presentacion.slides,
    ]
    for parte in partes:
        for etiqueta in ("rPr", "endParaRPr", "defRPr"):
            for rpr in parte._element.iter(f"{NS_A}{etiqueta}"):
                if rpr.find(f"{NS_A}latin") is None:
                    latin = etree.SubElement(rpr, f"{NS_A}latin")
                    latin.set("typeface", "Poppins")
                    # el orden del esquema: latin va después de rellenos y efectos y antes de ea/cs/sym/hlink
                    for hermano in (
                        "ea",
                        "cs",
                        "sym",
                        "hlinkClick",
                        "hlinkMouseOver",
                        "rtl",
                        "extLst",
                    ):
                        siguiente = rpr.find(f"{NS_A}{hermano}")
                        if siguiente is not None:
                            siguiente.addprevious(latin)
                            break


# --------------------------------------------------------------------------- Google Slides


def _u16(texto: str) -> int:
    """Google cuenta posiciones en unidades UTF-16."""
    return len(texto.encode("utf-16-le")) // 2


def _reemplazos_en_texto(
    objeto: dict, original: str, pares: list[tuple[str, str]]
) -> list[dict]:
    """Cambia cada marcador por su texto sin perder el estilo: se inserta después del
    primer carácter del marcador (hereda su estilo), se borra el resto del marcador y
    al final ese primer carácter. Insertar en la posición 0 pierde el color y el
    tamaño (le pasó a Houston el 2026-12-03)."""
    posiciones = []
    desde = 0
    for marcador, texto in pares:
        pos = original.find(marcador, desde)
        if pos < 0:
            raise ErrorContenido(
                f"La plantilla de Slides cambió: no está {marcador} en {objeto}."
            )
        posiciones.append((pos, marcador, texto))
        desde = pos + len(marcador)
    solicitudes = []
    for pos, marcador, texto in sorted(posiciones, reverse=True):
        inicio, largo, largo_marcador = (
            _u16(original[:pos]),
            _u16(texto),
            _u16(marcador),
        )
        solicitudes += [
            {"insertText": {**objeto, "insertionIndex": inicio + 1, "text": texto}},
            {
                "deleteText": {
                    **objeto,
                    "textRange": {
                        "type": "FIXED_RANGE",
                        "startIndex": inicio + 1 + largo,
                        "endIndex": inicio + largo + largo_marcador,
                    },
                }
            },
            {
                "deleteText": {
                    **objeto,
                    "textRange": {
                        "type": "FIXED_RANGE",
                        "startIndex": inicio,
                        "endIndex": inicio + 1,
                    },
                }
            },
        ]
    return solicitudes


def _transformacion_relativa(
    caja: tuple[float, float, float, float], nueva: tuple[float, float, float, float]
) -> dict:
    """Lleva una pieza de su caja (x0, y0, x1, y1, en pulgadas) a otra, como transformación
    relativa: no hace falta conocer el tamaño interno que Slides le dio a la pieza."""
    x0, y0, x1, y1 = caja
    n0, m0, n1, m1 = nueva
    sx, sy = (n1 - n0) / (x1 - x0), (m1 - m0) / (y1 - y0)
    return {
        "scaleX": sx,
        "scaleY": sy,
        "shearX": 0,
        "shearY": 0,
        "translateX": round((n0 - sx * x0) * EMU_POR_PULGADA),
        "translateY": round((m0 - sy * y0) * EMU_POR_PULGADA),
        "unit": "EMU",
    }


def _url_imagen(dato: str) -> str:
    if dato.startswith("http"):
        return dato
    return f"https://drive.google.com/uc?export=view&id={dato}"


def _rutas_lotes(salida: Path) -> tuple[Path, Path]:
    """El .json con todas las solicitudes y la carpeta de sus lotes (con el mismo nombre)."""
    salida = (
        salida if salida.suffix == ".json" else salida.with_name(salida.name + ".json")
    )
    return salida, salida.with_suffix("")


def limpiar_lotes(salida: Path) -> None:
    """Borra los lotes de una corrida anterior: tras un error no puede quedar nada que pasar a Google."""
    archivo, carpeta = _rutas_lotes(salida)
    archivo.unlink(missing_ok=True)
    if carpeta.is_dir():
        for viejo in carpeta.glob("lote-*.json"):
            viejo.unlink()


def escribir_lotes(solicitudes: list[dict], salida: Path) -> tuple[Path, int]:
    """Guarda las solicitudes enteras y en lotes `lote-NN.json`, para pasarlas a Google en orden."""
    limpiar_lotes(salida)
    archivo, carpeta = _rutas_lotes(salida)
    carpeta.mkdir(parents=True, exist_ok=True)
    archivo.write_text(json.dumps(solicitudes, ensure_ascii=False), encoding="utf-8")
    lotes = [
        solicitudes[i : i + TAMANO_LOTE]
        for i in range(0, len(solicitudes), TAMANO_LOTE)
    ]
    for n, lote in enumerate(lotes, start=1):
        (carpeta / f"lote-{n:02d}.json").write_text(
            json.dumps(lote, ensure_ascii=False), encoding="utf-8"
        )
    return carpeta, len(lotes)


def solicitudes_google(contenido: dict) -> tuple[list[dict], list[str]]:
    """Valida y mide igual que la versión local y devuelve las solicitudes de
    presentations.batchUpdate para llenar una copia de la plantilla de Slides."""
    _, errores = llenar_propuesta(contenido, Path("."), borrador=False, google=True)
    if errores:
        return [], errores
    mapa = json.loads(MAPA_PROPUESTA.read_text(encoding="utf-8"))
    presentacion = Presentation(str(PLANTILLA_PROPUESTA))
    diapositivas = list(presentacion.slides)
    imagenes = contenido.get("imagenes") or {}
    solicitudes: list[dict] = []

    for entrada in mapa["textos"]:
        if entrada.get("si_hay_imagen") and imagenes.get(entrada["si_hay_imagen"]):
            continue
        forma = _forma(diapositivas[entrada["d"] - 1], entrada["id"])
        original = "\n".join(p.text for p in forma.text_frame.paragraphs)
        pares = [(m, _texto(valor(contenido, r))) for m, r in entrada["campos"].items()]
        solicitudes += _reemplazos_en_texto(
            {"objectId": f"p{entrada['d']}_i{entrada['id']}"}, original, pares
        )

    pie = mapa["pie"]
    layout = next(lay for lay in presentacion.slide_layouts if lay.name == "CONTENIDO")
    forma_pie = next(
        f
        for f in layout.shapes
        if f.has_text_frame and "[Cliente]" in f.text_frame.text
    )
    pares = [(m, _texto(valor(contenido, r))) for m, r in pie["marcadores"].items()]
    solicitudes += _reemplazos_en_texto(
        {"objectId": pie["objeto_google"]}, forma_pie.text_frame.text, pares
    )

    # Tabla de inversión: se llenan las filas que hay y se borran las que sobran.
    tabla_cfg = mapa["tabla_inversion"]
    d = tabla_cfg["d"]
    tabla = next(f for f in diapositivas[d - 1].shapes if f.has_table)
    objeto_tabla = f"p{d}_i{tabla.shape_id}"
    filas = (contenido.get("inversion") or {}).get("_filas_tabla") or []
    for i, celdas in enumerate(filas, start=1):
        for j, texto in enumerate(celdas):
            original = tabla.table.cell(i, j).text_frame.text
            marcador = MARCADOR.search(original).group(0)
            solicitudes += _reemplazos_en_texto(
                {
                    "objectId": objeto_tabla,
                    "cellLocation": {"rowIndex": i, "columnIndex": j},
                },
                original,
                [(marcador, texto)],
            )
    for i in range(len(tabla.table.rows) - 1, len(filas), -1):
        solicitudes.append(
            {
                "deleteTableRow": {
                    "tableObjectId": objeto_tabla,
                    "cellLocation": {"rowIndex": i, "columnIndex": 0},
                }
            }
        )
    # La conversión a Slides dejó la tabla en Arial: se fija Poppins celda por celda.
    for i in range(len(filas) + 1):
        for j in range(len(tabla.table.columns)):
            solicitudes.append(
                {
                    "updateTextStyle": {
                        "objectId": objeto_tabla,
                        "cellLocation": {"rowIndex": i, "columnIndex": j},
                        "textRange": {"type": "ALL"},
                        "style": {"fontFamily": "Poppins"},
                        "fields": "fontFamily",
                    }
                }
            )

    # Lo que la conversión de PowerPoint a Slides cambió y la plantilla no trae bien.
    for correccion in mapa.get("correcciones_google", []):
        solicitudes.append(
            {
                "updateTextStyle": {
                    "objectId": correccion["objeto"],
                    "textRange": {"type": "ALL"},
                    "style": correccion["estilo"],
                    "fields": correccion["campos"],
                }
            }
        )

    # Imágenes: la marca va dentro de la pieza que recibe la imagen, para que la imagen
    # tome su tamaño y su capa (debajo de las curvas de la plantilla).
    for regla in mapa["imagenes"]:
        dato = imagenes.get(regla["clave"])
        if not dato:
            continue
        g = regla["google"]
        receptor = _forma(diapositivas[regla["d"] - 1], g["recibe"])
        caja = _caja(receptor)
        x0, y0, x1, y1 = caja
        nueva = caja
        if regla.get("extender_izquierda"):
            nueva = (x0 - regla["extender_izquierda"], y0, x1, y1)
        elif g.get("forma") == "circulo":
            lado = (x1 - x0) / math.sqrt(2) - 2 * regla.get("margen", 0)
            cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
            nueva = (cx - lado / 2, cy - lado / 2, cx + lado / 2, cy + lado / 2)
        elif regla.get("margen"):
            m = regla["margen"]
            nueva = (x0 + m, y0 + m, x1 - m, y1 - m)
        elif regla.get("alto"):
            cy = (y0 + y1) / 2
            nueva = (x0, cy - regla["alto"] / 2, x1, cy + regla["alto"] / 2)
        objeto = f"p{regla['d']}_i{g['recibe']}"
        if nueva != caja:
            solicitudes.append(
                {
                    "updatePageElementTransform": {
                        "objectId": objeto,
                        "applyMode": "RELATIVE",
                        "transform": _transformacion_relativa(caja, nueva),
                    }
                }
            )
        marca = "{{" + regla["clave"] + "}}"
        solicitudes += [
            {"insertText": {"objectId": objeto, "insertionIndex": 0, "text": marca}},
            {
                "replaceAllShapesWithImage": {
                    "imageUrl": _url_imagen(str(dato)),
                    "imageReplaceMethod": "CENTER_CROP"
                    if regla["modo"] == "llenar"
                    else "CENTER_INSIDE",
                    "containsText": {"text": marca, "matchCase": True},
                    "pageObjectIds": [f"p{regla['d']}"],
                }
            },
        ]
        solicitudes += [
            {"deleteObject": {"objectId": f"p{regla['d']}_i{i}"}}
            for i in g.get("borrar", [])
        ]
    return solicitudes, []


def solicitudes_encuadre(contenido: dict, lectura: dict) -> list[dict]:
    """Segunda pasada: Slides recorta las fotos al centro; aquí se corre el recorte hacia
    donde la guía (o `encuadres`) dice que está lo importante. `lectura` es lo que
    devuelve leer la presentación con slides.pageElements(objectId,image.imageProperties.cropProperties)."""
    mapa = json.loads(MAPA_PROPUESTA.read_text(encoding="utf-8"))
    encuadres = contenido.get("encuadres") or {}
    recortes = {}
    for diapositiva in (lectura.get("content", lectura)).get("slides", []):
        for elemento in diapositiva.get("pageElements", []):
            recorte = ((elemento.get("image") or {}).get("imageProperties") or {}).get(
                "cropProperties"
            )
            if recorte is not None:
                recortes[elemento["objectId"]] = recorte
    solicitudes = []
    for regla in mapa["imagenes"]:
        if regla["modo"] != "llenar":
            continue
        ancla = encuadres.get(regla["clave"], regla.get("anclar"))
        objeto = f"p{regla['d']}_i{regla['google']['recibe']}"
        recorte = recortes.get(objeto)
        if ancla is None or recorte is None:
            continue
        sobrante = (recorte.get("leftOffset") or 0) + (recorte.get("rightOffset") or 0)
        if sobrante < 0.001:
            continue  # la foto es más alta que el área: se recorta arriba y abajo, al centro
        fraccion = {"derecha": 1.0, "izquierda": 0.0}.get(ancla, ancla)
        if (
            not isinstance(fraccion, (int, float))
            or isinstance(fraccion, bool)
            or not 0 <= fraccion <= 1
        ):
            continue  # igual que en PowerPoint: lo que no es una fracción se recorta al centro
        solicitudes.append(
            {
                "updateImageProperties": {
                    "objectId": objeto,
                    "imageProperties": {
                        "cropProperties": {
                            "leftOffset": sobrante * fraccion,
                            "rightOffset": sobrante * (1 - fraccion),
                            "topOffset": recorte.get("topOffset") or 0,
                            "bottomOffset": recorte.get("bottomOffset") or 0,
                        }
                    },
                    "fields": "cropProperties",
                }
            }
        )
    return solicitudes


# --------------------------------------------------------------------------- PDF


def _soffice() -> str | None:
    for candidato in (
        "soffice",
        "libreoffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        ruta = shutil.which(candidato) or (
            candidato if Path(candidato).exists() else None
        )
        if ruta:
            return ruta
    return None


def exportar_pdf(documento: Path) -> Path:
    """LibreOffice solo usa Poppins si la ve; si no, cambia la letra y todo se mueve.
    Las fuentes van en un perfil temporal (user/fonts), sin instalar nada en el equipo."""
    soffice = _soffice()
    if not soffice:
        raise ErrorContenido(
            "No hay LibreOffice en este entorno. Abre el archivo en PowerPoint o Word y exporta a PDF; "
            "después corre 'revisar-pdf' sobre ese archivo."
        )
    pdf = documento.with_suffix(".pdf")
    pdf.unlink(missing_ok=True)  # que nunca se revise el PDF de una corrida anterior
    with tempfile.TemporaryDirectory() as perfil:
        carpeta_fuentes = Path(perfil) / "user" / "fonts"
        carpeta_fuentes.mkdir(parents=True)
        for ttf in FUENTES.glob("*.ttf"):
            shutil.copy(ttf, carpeta_fuentes / ttf.name)
        subprocess.run(
            [
                soffice,
                f"-env:UserInstallation=file://{perfil}",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(documento.parent),
                str(documento),
            ],
            capture_output=True,
            check=True,
            timeout=180,
        )
    pdf = documento.with_suffix(".pdf")
    if not pdf.exists():
        raise ErrorContenido("LibreOffice no generó el PDF.")
    return pdf


def _leer_pdf(pdf: Path) -> tuple[list[tuple[float, float, list]], set[str]]:
    """Por página: ancho, alto y renglones (x0, y0, x1, y1, texto, bloque, letra); y las fuentes usadas.
    `letra` es (fuente, tamaño) de la primera corrida con texto, o None con pdfplumber.
    Usa PyMuPDF si está y pdfplumber si no: los entornos de Claude y ChatGPT traen uno u otro."""
    paginas, fuentes = [], set()
    try:
        import pymupdf
    except ImportError:
        pymupdf = None
    if pymupdf is not None:
        for pagina in pymupdf.open(str(pdf)):
            renglones = []
            for n_bloque, bloque in enumerate(pagina.get_text("dict")["blocks"]):
                for renglon in bloque.get("lines", []):
                    texto = "".join(s["text"] for s in renglon["spans"]).strip()
                    # los íconos (✓) no existen en Poppins: solo cuenta la letra de texto
                    fuentes.update(
                        s["font"]
                        for s in renglon["spans"]
                        if any(c.isalnum() for c in s["text"])
                    )
                    corrida = next(
                        (
                            s
                            for s in renglon["spans"]
                            if any(c.isalnum() for c in s["text"])
                        ),
                        None,
                    )
                    letra = (
                        (corrida["font"], round(corrida["size"], 1))
                        if corrida
                        else None
                    )
                    if texto:
                        renglones.append((*renglon["bbox"], texto, n_bloque, letra))
            paginas.append((pagina.rect.width, pagina.rect.height, renglones))
        return paginas, fuentes
    import pdfplumber

    with pdfplumber.open(str(pdf)) as documento:
        for pagina in documento.pages:
            # pdfplumber junta en un renglón palabras de columnas distintas; por eso se compara palabra contra palabra
            renglones = []
            for palabra in pagina.extract_words(extra_attrs=["fontname"]):
                if any(c.isalnum() for c in palabra["text"]):
                    fuentes.add(palabra["fontname"])
                renglones.append(
                    (
                        palabra["x0"],
                        palabra["top"],
                        palabra["x1"],
                        palabra["bottom"],
                        palabra["text"],
                        None,  # pdfplumber no agrupa por caja: sin revisión de huérfanas
                        None,
                    )
                )
            paginas.append((pagina.width, pagina.height, renglones))
    return paginas, fuentes


def _parrafos_por_posicion(por_bloque: dict) -> list[list]:
    """Rearma los párrafos cuando el PDF pone cada línea en su propio bloque (así exporta Google
    Docs): líneas seguidas, con la misma letra, el mismo margen izquierdo y sin aire entre ellas.
    La letra separa una etiqueta («FECHA») del valor que va pegado debajo."""
    sueltas = [lineas[0] for lineas in por_bloque.values() if len(lineas) == 1]
    grupos: list[list] = []
    for renglon in sueltas:
        alto = renglon[3] - renglon[1]
        previo = grupos[-1][-1] if grupos else None
        if (
            previo
            and renglon[6] is not None
            and renglon[6] == previo[6]
            and abs(renglon[0] - previo[0]) < 2
            and abs(alto - (previo[3] - previo[1])) < 0.15 * alto
            and -1 < renglon[1] - previo[3] < 0.5 * alto
        ):
            grupos[-1].append(renglon)
        else:
            grupos.append([renglon])
    return [g for g in grupos if len(g) > 1]


def revisar_pdf(
    pdf: Path,
    paginas_esperadas: int | None = None,
    textos_propios: list[str] | None = None,
) -> list[str]:
    """Segunda red: mira el PDF ya dibujado y busca textos montados, texto fuera de la
    página, páginas de más o de menos, palabras huérfanas y letra que no sea Poppins.

    Con `textos_propios`, una huérfana solo cuenta si está en un texto que escribió el agente:
    las del texto fijo de la plantilla no se corrigen desde el contenido.json."""
    propios = [" ".join(t.split()) for t in textos_propios or []]
    hallazgos = []
    paginas, fuentes = _leer_pdf(pdf)
    if paginas_esperadas and len(paginas) != paginas_esperadas:
        hallazgos.append(
            f"El PDF tiene {len(paginas)} páginas y deberían ser {paginas_esperadas}."
        )
    for numero, (ancho, alto, renglones) in enumerate(paginas, start=1):
        por_bloque: dict = {}
        for renglon in renglones:
            if renglon[5] is not None:
                por_bloque.setdefault(renglon[5], []).append(renglon)
        for lineas in list(por_bloque.values()) + _parrafos_por_posicion(por_bloque):
            # una palabra sola en la última línea de un párrafo de varias líneas
            if (
                len(lineas) > 1
                and len(lineas[-1][4].split()) == 1
                and len(lineas[-2][4].split()) > 1
            ):
                final = " ".join(f"{lineas[-2][4]} {lineas[-1][4]}".split())
                if abs(lineas[-1][0] - lineas[-2][0]) < 2 and (
                    textos_propios is None or any(final in t for t in propios)
                ):  # mismo párrafo, misma columna
                    hallazgos.append(
                        f"pág. {numero}: «{lineas[-1][4]}» queda sola en la última línea de «{lineas[0][4][:40]}…». Reescríbelo."
                    )
        for x0, y0, x1, y1, texto, *_ in renglones:
            if x1 > ancho + 1 or y1 > alto + 1 or x0 < -1 or y0 < -1:
                hallazgos.append(f"pág. {numero}: «{texto[:50]}» se sale de la página.")
        for i in range(len(renglones)):
            for j in range(i + 1, len(renglones)):
                a, b = renglones[i], renglones[j]
                cruce_ancho = min(a[2], b[2]) - max(a[0], b[0])
                cruce_alto = min(a[3], b[3]) - max(a[1], b[1])
                menor = min(a[3] - a[1], b[3] - b[1])
                if cruce_ancho > 4 and cruce_alto > 0.35 * menor:
                    hallazgos.append(
                        f"pág. {numero}: «{a[4][:40]}» se monta sobre «{b[4][:40]}»."
                    )
    ajenas = sorted(f for f in fuentes if "Poppins" not in f)
    if ajenas:
        hallazgos.append(
            f"El PDF usa letra que no es Poppins: {', '.join(ajenas)}. Instala Poppins y vuelve a exportar."
        )
    return hallazgos


# --------------------------------------------------------------------------- comandos


def comando_campos() -> None:
    mapa = json.loads(MAPA_PROPUESTA.read_text(encoding="utf-8"))
    presentacion = Presentation(str(PLANTILLA_PROPUESTA))
    diapositivas = list(presentacion.slides)
    medidor = Medidor()
    print("campo | diapositiva | líneas que caben | caracteres aprox. por línea")
    for entrada in mapa["textos"]:
        diapositiva = diapositivas[entrada["d"] - 1]
        forma = _forma(diapositiva, entrada["id"])
        cabe, puntos, ancho, negrita, _ = capacidad(
            diapositiva, forma, entrada["max_lineas"]
        )
        por_linea = int(ancho / medidor.ancho("a", negrita, puntos) * 0.9)
        for ruta in entrada["campos"].values():
            print(f"{ruta} | {entrada['d']} | {cabe} | ~{por_linea}")
    print("pie: cliente.nombre + tema | todas | 1 | ~70 entre los dos")
    print(
        f"inversion.conceptos | 10 | hasta {mapa['tabla_inversion']['filas_max']} filas | concepto en 2 líneas máximo"
    )


def comando_propuesta(args) -> int:
    ruta = Path(args.contenido)
    contenido = json.loads(ruta.read_text(encoding="utf-8"))
    contenido["_carpeta"] = str(ruta.parent)
    try:
        destino, errores = llenar_propuesta(contenido, Path(args.salida), args.borrador)
    except ErrorContenido as error:
        print(f"ERROR: {error}")
        return 2
    if errores:
        print(f"{len(errores)} cosas por corregir antes de emitir:")
        for error in errores:
            print(f"  - {error}")
    if destino is None:
        print("No se emitió nada. Corrige el contenido.json y vuelve a correr.")
        return 1
    print(f"Editable: {destino}")
    if args.borrador:
        print("Es borrador: no se exporta PDF hasta que el contenido pase sin errores.")
        return 1 if errores else 0
    if args.sin_pdf:
        return 0
    try:
        pdf = exportar_pdf(destino)
    except (ErrorContenido, subprocess.SubprocessError) as error:
        print(f"PDF pendiente: {error}")
        return 3
    hallazgos = revisar_pdf(pdf, paginas_esperadas=11)
    if hallazgos:
        print("El PDF salió pero tiene problemas visuales; no se envía:")
        for hallazgo in hallazgos:
            print(f"  - {hallazgo}")
        return 4
    print(f"PDF: {pdf}")
    print(
        "Revisión del PDF: 11 páginas, sin textos montados ni palabras huérfanas, todo en Poppins."
    )
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    sub = parser.add_subparsers(dest="comando", required=True)
    p = sub.add_parser("propuesta", help="llena la plantilla de propuesta")
    p.add_argument("contenido")
    p.add_argument("--salida", default="salida")
    p.add_argument(
        "--borrador",
        action="store_true",
        help="emite el .pptx aunque haya errores, para revisión interna",
    )
    p.add_argument("--sin-pdf", action="store_true", help="solo el editable")
    sub.add_parser("campos", help="lista los campos y cuánto cabe en cada uno")
    g = sub.add_parser(
        "google",
        help="valida y escribe las solicitudes para llenar la copia de la plantilla de Slides",
    )
    g.add_argument("contenido")
    g.add_argument("--salida", default="solicitudes-slides.json")
    e = sub.add_parser(
        "encuadres", help="segunda pasada: corre el recorte de las fotos según la guía"
    )
    e.add_argument("contenido")
    e.add_argument(
        "lectura",
        help="JSON de la presentación leída con los cropProperties de las imágenes",
    )
    e.add_argument("--salida", default="solicitudes-encuadre.json")
    r = sub.add_parser(
        "revisar-pdf",
        help="busca textos montados y letra cambiada en un PDF ya exportado",
    )
    r.add_argument("pdf")
    r.add_argument("--paginas", type=int)
    r.add_argument("--json", action="store_true", help="salida en JSON")
    args = parser.parse_args()
    if args.comando == "campos":
        comando_campos()
        return 0
    if args.comando == "google":
        contenido = json.loads(Path(args.contenido).read_text(encoding="utf-8"))
        try:
            solicitudes, errores = solicitudes_google(contenido)
        except ErrorContenido as error:
            limpiar_lotes(Path(args.salida))
            print(f"ERROR: {error}")
            return 2
        if errores:
            print(f"{len(errores)} cosas por corregir antes de emitir:")
            for error in errores:
                print(f"  - {error}")
            limpiar_lotes(Path(args.salida))
            print("No se escribió nada. Corrige el contenido.json y vuelve a correr.")
            return 1
        carpeta, n = escribir_lotes(solicitudes, Path(args.salida))
        print(
            f"{len(solicitudes)} solicitudes en {n} lotes ({carpeta}/lote-01.json …). "
            "Pásalos en orden a la copia de la plantilla de Slides con update_presentation."
        )
        return 0
    if args.comando == "encuadres":
        contenido = json.loads(Path(args.contenido).read_text(encoding="utf-8"))
        lectura = json.loads(Path(args.lectura).read_text(encoding="utf-8"))
        solicitudes = solicitudes_encuadre(contenido, lectura)
        Path(args.salida).write_text(
            json.dumps(solicitudes, ensure_ascii=False, indent=1), encoding="utf-8"
        )
        print(f"{len(solicitudes)} ajustes de encuadre en {args.salida}.")
        return 0
    if args.comando == "revisar-pdf":
        hallazgos = revisar_pdf(Path(args.pdf), args.paginas)
        if args.json:
            print(
                json.dumps(
                    {"ok": not hallazgos, "hallazgos": hallazgos}, ensure_ascii=False
                )
            )
            return 1 if hallazgos else 0
        for hallazgo in hallazgos:
            print(f"  - {hallazgo}")
        print("Sin problemas." if not hallazgos else f"{len(hallazgos)} problemas.")
        return 1 if hallazgos else 0
    return comando_propuesta(args)


if __name__ == "__main__":
    sys.exit(main())
