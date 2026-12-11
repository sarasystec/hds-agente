#!/usr/bin/env python3
"""Llena la plantilla de cotización de HDS (Word, carta, 3 páginas) sin que nada se desborde.

El agente escribe un contenido.json; este script lo pone en la plantilla oficial,
calcula importes, descuento, impuesto y total (el total aparece 3 veces y sale de
una sola cuenta), mide cada texto con Poppins contra el ancho de su celda y, al
exportar, confirma que el PDF tenga 3 páginas con cada sección en la suya.

Uso:
  python cotizacion_hds.py cotizacion contenido.json --salida carpeta/
  python cotizacion_hds.py cotizacion contenido.json --salida carpeta/ --borrador
  python cotizacion_hds.py campos
  python cotizacion_hds.py google contenido.json --salida trabajo/solicitudes-cotizacion.json
  python cotizacion_hds.py revisar-pdf cotizacion.pdf contenido.json
"""

from __future__ import annotations

import argparse
import copy
import datetime as dt
import json
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parent))
from documentos_hds import (  # noqa: E402
    MARCADOR,
    NOMBRE_ARCHIVO,
    ErrorContenido,
    Medidor,
    TipoInvalido,
    _flotante,
    _leer_pdf,
    _texto,
    escribir_lotes,
    exportar_pdf,
    formato_dinero,
    limpiar_lotes,
    revisar_pdf,
    valor,
)

RAIZ = Path(__file__).resolve().parent.parent
PLANTILLA_COTIZACION = RAIZ / "assets" / "plantilla-cotizacion-hds.docx"
MAPA_COTIZACION = RAIZ / "assets" / "mapa-cotizacion.json"
SANGRIA_VINETA = 320  # twips: la de las viñetas del anexo en la plantilla (0,22 in)
ANCHO_TEXTO_PAGINA = 7.0  # carta de 8,5 in con márgenes de 0,75 in
MESES = [
    "enero",
    "febrero",
    "marzo",
    "abril",
    "mayo",
    "junio",
    "julio",
    "agosto",
    "septiembre",
    "octubre",
    "noviembre",
    "diciembre",
]
# Los campos que calcula el script, con el dato del contenido.json que hay que cambiar si no caben.
DERIVADOS = {
    "_leyenda_impuestos": "inversion.exencion (o inversion.impuesto.nombre)",
    "_rotulo_buyer": "cliente.buyer",
    "_vigencia_texto": "fechas.vigencia",
    "_vigencia_mes": "fechas.vigencia",
    "_vigencia_dia": "fechas.vigencia",
    "_descuento_vigencia": "inversion.descuento.vigencia",
    "_descuento_pct": "inversion.descuento.porcentaje",
    "_ahorro": "el monto del descuento (calculado)",
    "_descuento_monto": "el monto del descuento (calculado)",
    "_impuesto_rotulo": "inversion.impuesto",
    "_impuesto_monto": "el impuesto (calculado)",
    "_subtotal": "el subtotal (calculado)",
    "_total": "el total (calculado)",
    "_total_cifra": "el total (calculado)",
}
LONGITUDES = {"alcance": 3, "beneficios": 3, "resumen": 4}
QUE_VA_EN_CADA_PAGINA = {
    1: "titular, párrafo, alcance y nota operativa; con descuento hay dos renglones más y conviene un párrafo de 2 líneas",
    2: "beneficios, pregunta clave, resumen y pasos",
}
ROTULO_BUYER = {
    "organizacion": "PARA TU ORGANIZACIÓN",
    "practica": "PARA TU PRÁCTICA",
    "institucion": "PARA TU INSTITUCIÓN",
}


# --------------------------------------------------------------------------- reglas y cuentas


def _fecha(iso: str, campo: str, errores: list[str]) -> dt.date | None:
    try:
        return dt.date.fromisoformat(str(iso))
    except (TypeError, ValueError):
        errores.append(f"{campo}: tiene que ser una fecha AAAA-MM-DD (llegó {iso!r}).")
        return None


def _larga(fecha: dt.date) -> str:
    return f"{fecha.day} de {MESES[fecha.month - 1]} de {fecha.year}"


def _cifra(monto: float) -> str:
    return formato_dinero(monto, "").strip()


def _porcentaje(valor: float) -> str:
    """16 → «16%», 33.3333 → «33.33%»: como máximo dos decimales, y así se calcula."""
    return f"{valor:.2f}".rstrip("0").rstrip(".") + "%"


def _cantidad(valor: float) -> str:
    return f"{valor:,.0f}" if float(valor).is_integer() else f"{valor:,.2f}"


def _objeto(contenido: dict, ruta: str, errores: list[str]) -> dict:
    dato = contenido.get(ruta)
    if dato is None:
        return {}
    if not isinstance(dato, dict):
        errores.append(
            f"{ruta}: tiene que ser un objeto con sus campos, no {type(dato).__name__}."
        )
        return {}
    return dato


def calcular(contenido: dict, hoy: dt.date | None = None) -> tuple[dict, list[str]]:
    """Devuelve los valores derivados (los que empiezan con _) y los errores de reglas."""
    hoy = hoy or dt.date.today()
    errores: list[str] = []
    d: dict = {}
    archivo = contenido.get("archivo", "cotizacion-hds")
    if not isinstance(archivo, str) or not NOMBRE_ARCHIVO.fullmatch(archivo):
        errores.append(
            f"archivo: «{archivo}» tiene que ir en minúsculas, sin tildes ni espacios, con guiones."
        )
    for ruta, cantidad in LONGITUDES.items():
        lista = contenido.get(ruta)
        if lista is not None and (
            not isinstance(lista, list) or len(lista) != cantidad
        ):
            errores.append(
                f"{ruta}: la plantilla tiene {cantidad} y llegó {len(lista) if isinstance(lista, list) else 'otra cosa'}."
            )
    inversion = _objeto(contenido, "inversion", errores)
    moneda = str(inversion.get("moneda", "")).upper()
    if moneda not in ("MXN", "USD"):
        errores.append("inversion.moneda: tiene que ser MXN o USD.")
    conceptos = inversion.get("conceptos") or []
    if not isinstance(conceptos, list):
        errores.append("inversion.conceptos: tiene que ser una lista.")
        conceptos = []
    filas_max = json.loads(MAPA_COTIZACION.read_text(encoding="utf-8"))[
        "fila_concepto"
    ]["filas_max"]
    if len(conceptos) > filas_max:
        errores.append(
            f"inversion.conceptos: son {len(conceptos)} y en la página 1 caben {filas_max}. Agrupa conceptos."
        )
        conceptos = conceptos[:filas_max]  # el total nunca suma lo que no se ve
    if not conceptos:
        errores.append("inversion.conceptos: la cotización no tiene conceptos.")
    suma = 0.0
    for i, fila in enumerate(conceptos):
        if not isinstance(fila, dict):
            errores.append(
                f"inversion.conceptos.{i}: cada concepto tiene que ser un objeto con concepto, cantidad y unitario."
            )
            continue
        if "por_confirmar" in fila:
            errores.append(
                f"inversion.conceptos.{i}: una cotización no lleva conceptos sin precio. Si falta la tarifa, "
                "es 'Información insuficiente' hasta que Ventas o Finanzas la den."
            )
            continue
        cantidad, unitario = (
            _flotante(fila.get("cantidad")),
            _flotante(fila.get("unitario")),
        )
        if cantidad is None or unitario is None or cantidad <= 0 or unitario <= 0:
            errores.append(
                f"inversion.conceptos.{i}: cantidad y unitario tienen que ser números mayores que cero. "
                "Un descuento va en inversion.descuento, no como un concepto negativo."
            )
            continue
        importe = round(cantidad * unitario, 2)
        if "importe" in fila:
            declarado = _flotante(fila["importe"])
            if declarado is None or abs(declarado - importe) > 0.01:
                errores.append(
                    f"inversion.conceptos.{i}: el importe dice {fila['importe']} y cantidad × unitario da {importe}."
                )
        fila["_importe_texto"] = _cifra(importe)
        fila["_cantidad_texto"] = _cantidad(cantidad)
        suma += importe

    fechas = _objeto(contenido, "fechas", errores)
    emision = _fecha(fechas.get("emision"), "fechas.emision", errores)
    vigencia = _fecha(fechas.get("vigencia"), "fechas.vigencia", errores)
    if emision and vigencia and vigencia < emision:
        errores.append("fechas.vigencia: es anterior a la fecha de emisión.")
    if vigencia and vigencia < hoy:
        errores.append(
            f"fechas.vigencia: la cotización ya venció ({vigencia.isoformat()})."
        )
    if emision and abs((emision - hoy).days) > 30:
        errores.append(
            f"fechas.emision: {emision.isoformat()} está a más de 30 días de hoy; revisa la fecha."
        )
    if emision:
        fechas["emision_texto"] = _larga(emision)
    if vigencia:
        d["_vigencia_mes"] = MESES[vigencia.month - 1][:3].upper()
        d["_vigencia_dia"] = f"{vigencia.day:02d}"
        d["_vigencia_texto"] = _larga(vigencia)

    descuento = inversion.get("descuento")
    monto_descuento = 0.0
    d["_con_descuento"] = bool(descuento)
    if descuento:
        if not isinstance(descuento, dict):
            errores.append(
                "inversion.descuento: tiene que ser un objeto con porcentaje, motivo, vigencia y autorizado_por."
            )
            descuento = {}
        pct = _flotante(descuento.get("porcentaje"))
        if pct is None or not 0 < pct < 100:
            errores.append(
                "inversion.descuento.porcentaje: tiene que ser un número mayor que 0 y menor que 100."
            )
            pct = 0.0
        pct = round(pct, 2)  # se calcula con lo mismo que se muestra
        if not str(descuento.get("autorizado_por", "")).strip():
            errores.append(
                "inversion.descuento.autorizado_por: un descuento no sale sin quién lo autorizó "
                "o la regla de la política de precios que lo da."
            )
        if not str(descuento.get("motivo", "")).strip():
            errores.append("inversion.descuento.motivo: falta el motivo.")
        vigencia_desc = _fecha(
            descuento.get("vigencia"), "inversion.descuento.vigencia", errores
        )
        if vigencia_desc and (
            (emision and vigencia_desc < emision)
            or (vigencia and vigencia_desc > vigencia)
        ):
            errores.append(
                "inversion.descuento.vigencia: tiene que caer entre la emisión y la vigencia de la cotización."
            )
        monto_descuento = round(suma * pct / 100, 2)
        d["_descuento_pct"] = _porcentaje(pct)
        d["_descuento_monto"] = f"–{_cifra(monto_descuento)}"
        d["_ahorro"] = _cifra(monto_descuento)
        d["_descuento_vigencia"] = _larga(vigencia_desc) if vigencia_desc else None
    subtotal = round(suma - monto_descuento, 2)

    impuesto = inversion.get("impuesto")
    monto_impuesto = 0.0
    d["_con_impuesto"] = bool(impuesto)
    if impuesto:
        if not isinstance(impuesto, dict):
            errores.append(
                'inversion.impuesto: tiene que ser {"nombre": "IVA", "porcentaje": 16}.'
            )
            impuesto = {}
        pct_imp = _flotante(impuesto.get("porcentaje"))
        nombre = (
            impuesto.get("nombre") if isinstance(impuesto.get("nombre"), str) else "IVA"
        )
        if pct_imp is None or not 0 < pct_imp <= 100:
            errores.append(
                "inversion.impuesto.porcentaje: tiene que ser el porcentaje (16, no 0.16)."
            )
            pct_imp = 0.0
        elif moneda == "MXN" and nombre.upper() == "IVA" and pct_imp != 16:
            errores.append(
                f"inversion.impuesto.porcentaje: el IVA en México es 16 % y llegó {pct_imp}."
            )
        monto_impuesto = round(subtotal * pct_imp / 100, 2)
        d["_impuesto_rotulo"] = f"{nombre} {_porcentaje(pct_imp)}"
        d["_impuesto_monto"] = _cifra(monto_impuesto)
        d["_leyenda_impuestos"] = f"{nombre} incluido"
    else:
        exencion = str(inversion.get("exencion", "")).strip()
        if moneda == "MXN" and not exencion:
            errores.append(
                "inversion.impuesto: en México se suma IVA 16 % (políticas de precios). "
                "Si no aplica, escribe el motivo en inversion.exencion."
            )
        d["_leyenda_impuestos"] = exencion or "más impuestos"
    total = round(subtotal + monto_impuesto, 2)
    if conceptos and total <= 0:
        errores.append("inversion: el total no puede ser cero ni negativo.")
    if "total" in inversion:
        declarado = _flotante(inversion["total"])
        if declarado is None or abs(declarado - total) > 0.01:
            errores.append(
                f"inversion.total: dice {inversion['total']} y la cuenta da {total}."
            )
    d["_subtotal"] = _cifra(subtotal)
    d["_total_cifra"] = _cifra(total)
    d["_total"] = f"{_cifra(total)} {moneda}"

    buyer = str(valor(contenido, "cliente.buyer") or "").lower()
    if buyer not in ROTULO_BUYER:
        errores.append(
            "cliente.buyer: tiene que ser organizacion, practica o institucion."
        )
    d["_rotulo_buyer"] = ROTULO_BUYER.get(buyer)
    return d, errores


# --------------------------------------------------------------------------- medición en Word


def _negrita(rpr) -> bool:
    if rpr is None:
        return False
    b = rpr.find(qn("w:b"))
    return b is not None and b.get(qn("w:val")) not in ("0", "false")


def _puntos(rpr) -> float:
    sz = rpr.find(qn("w:sz")) if rpr is not None else None
    return int(sz.get(qn("w:val"))) / 2 if sz is not None else 10.0


def _ancho_disponible(parrafo) -> float:
    celda = parrafo.getparent()
    while celda is not None and celda.tag != qn("w:tc"):
        celda = celda.getparent()
    if celda is None:
        return ANCHO_TEXTO_PAGINA
    tcpr = celda.find(qn("w:tcPr"))
    ancho = int(tcpr.find(qn("w:tcW")).get(qn("w:w")))
    margenes = tcpr.find(qn("w:tcMar"))
    if margenes is not None:
        for lado in ("left", "right", "start", "end"):
            m = margenes.find(qn(f"w:{lado}"))
            if m is not None:
                ancho -= int(m.get(qn("w:w")))
    return (ancho - _sangria(parrafo)) / 1440


def _sangria(parrafo) -> int:
    """Sangría izquierda del párrafo en twips: la propia o la de su viñeta."""
    ppr = parrafo.find(qn("w:pPr"))
    ind = ppr.find(qn("w:ind")) if ppr is not None else None
    if ind is not None:
        for atributo in ("left", "start"):
            if ind.get(qn(f"w:{atributo}")):
                return int(ind.get(qn(f"w:{atributo}")))
    numpr = ppr.find(qn("w:numPr")) if ppr is not None else None
    if numpr is not None:
        return SANGRIA_VINETA
    return 0


def lineas_parrafo(medidor: Medidor, parrafo) -> int:
    """Líneas que ocupa un párrafo con corridas de tamaños y pesos distintos."""
    letras = []
    for corrida in parrafo.iter(qn("w:r")):
        rpr = corrida.find(qn("w:rPr"))
        for t in corrida.iter(qn("w:t")):
            for caracter in t.text or "":
                letras.append((caracter, _negrita(rpr), _puntos(rpr)))
    ancho_caja = _ancho_disponible(parrafo)
    lineas, actual, palabra = 1, 0.0, 0.0
    espacio = 0.0
    for caracter, negrita, puntos in letras + [(" ", False, 9.0)]:
        if caracter == " ":
            if actual and actual + espacio + palabra > ancho_caja:
                lineas += 1
                actual = palabra
            else:
                actual = actual + espacio + palabra if actual else palabra
            espacio = medidor.ancho(" ", negrita, puntos)
            palabra = 0.0
        else:
            palabra += medidor.ancho(caracter, negrita, puntos)
            if (
                palabra > ancho_caja
            ):  # una palabra más ancha que la celda (un correo, una URL) se parte
                if actual:
                    lineas += 1
                    actual = 0.0
                lineas += 1
                palabra -= ancho_caja
    return lineas


# --------------------------------------------------------------------------- escritura


def _reemplazar(parrafo, marcador: str, texto: str) -> bool:
    for t in parrafo.iter(qn("w:t")):
        if t.text and marcador in t.text:
            t.text = t.text.replace(marcador, texto)
            return True
    return False


def _fila(elemento):
    while elemento is not None and elemento.tag != qn("w:tr"):
        elemento = elemento.getparent()
    return elemento


def _quitar(elemento) -> None:
    if elemento is not None and elemento.getparent() is not None:
        elemento.getparent().remove(elemento)


def _fondos(fila) -> list:
    """El sombreado de cada celda de una fila (None si no tiene)."""
    salida = []
    for celda in fila.findall(qn("w:tc")):
        propiedades = celda.find(qn("w:tcPr"))
        sombra = propiedades.find(qn("w:shd")) if propiedades is not None else None
        salida.append(copy.deepcopy(sombra) if sombra is not None else None)
    return salida


def _quitar_fila_cebra(fila) -> None:
    """Quita una fila de una tabla que alterna blanco y gris y corre el patrón hacia arriba."""
    if fila is None or fila.getparent() is None:
        return
    tabla = fila.getparent()
    filas = tabla.findall(qn("w:tr"))
    k = filas.index(fila)
    patron = [_fondos(f) for f in filas]
    tabla.remove(fila)
    for posicion, actual in enumerate(tabla.findall(qn("w:tr"))):
        if posicion < k:
            continue
        for celda, sombra in zip(actual.findall(qn("w:tc")), patron[posicion]):
            propiedades = celda.find(qn("w:tcPr"))
            if propiedades is None:
                propiedades = celda.makeelement(qn("w:tcPr"), {})
                celda.insert(0, propiedades)
            vieja = propiedades.find(qn("w:shd"))
            if vieja is not None:
                propiedades.remove(vieja)
            if sombra is not None:
                propiedades.append(copy.deepcopy(sombra))


def llenar_cotizacion(
    contenido: dict,
    salida: Path | None,
    borrador: bool,
    reemplazos: list[tuple] | None = None,
) -> tuple[Path | None, list[str]]:
    """Llena la plantilla de Word, mide cada texto y la guarda en `salida`.

    Con `salida=None` no guarda nada: solo valida y mide (lo usa la versión de Google Docs).
    Si se pasa `reemplazos`, se le agrega cada texto que entró: ("texto", p, marcador, texto),
    ("concepto", i, detalle, importe), ("encabezado", marcador, texto) y, por cada párrafo
    llenado, ("parrafo", p, texto final).
    """
    reemplazos = [] if reemplazos is None else reemplazos
    mapa = json.loads(MAPA_COTIZACION.read_text(encoding="utf-8"))
    derivados, errores = calcular(contenido)
    contenido = {**contenido, **derivados}
    fechas = contenido.get("fechas") or {}
    if fechas.get("emision_texto"):
        contenido["fechas"] = {**fechas, "emision": fechas["emision_texto"]}
    documento = Document(str(PLANTILLA_COTIZACION))
    parrafos = list(documento.element.body.iter(qn("w:p")))
    medidor = Medidor()

    # La plantilla tiene que ser la que se midió: cada marcador en su párrafo.
    for entrada in mapa["textos"]:
        texto = "".join(t.text or "" for t in parrafos[entrada["p"]].iter(qn("w:t")))
        for marcador in entrada["campos"]:
            if marcador not in texto:
                raise ErrorContenido(
                    f"La plantilla de cotización cambió: no está {marcador} en el párrafo {entrada['p']}."
                )

    # Conceptos: una fila por concepto, clonando la de la plantilla.
    fila_mapa = mapa["fila_concepto"]
    conceptos = (contenido.get("inversion") or {}).get("conceptos") or []
    conceptos = conceptos[: fila_mapa["filas_max"]]  # el error ya lo dio calcular()
    fila_modelo = _fila(parrafos[fila_mapa["p_concepto"]])
    modelo = copy.deepcopy(fila_modelo)
    anterior = fila_modelo
    for i, concepto in enumerate(conceptos):
        fila = fila_modelo if i == 0 else copy.deepcopy(modelo)
        if i:
            anterior.addnext(fila)
        anterior = fila
        p_concepto, p_importe = [
            p
            for p in fila.iter(qn("w:p"))
            if "".join(t.text or "" for t in p.iter(qn("w:t"))).strip()
        ]
        try:
            nombre = (
                _texto(concepto.get("concepto")) if isinstance(concepto, dict) else None
            )
        except TipoInvalido as error:
            errores.append(f"inversion.conceptos.{i}.concepto: {error}")
            nombre = None
        if not isinstance(concepto, dict):
            continue
        if not nombre:
            errores.append(f"inversion.conceptos.{i}.concepto: falta el nombre.")
            nombre = "[Concepto]"
        unitario = _flotante(concepto.get("unitario")) or 0.0
        detalle = (
            f"{nombre} · {concepto.get('_cantidad_texto', '?')} × {_cifra(unitario)}"
        )
        reemplazos.append(("concepto", i, detalle, concepto.get("_importe_texto", "")))
        _reemplazar(p_concepto, fila_mapa["marcador_concepto"], detalle)
        _reemplazar(
            p_importe, fila_mapa["marcador_importe"], concepto.get("_importe_texto", "")
        )
        if lineas_parrafo(medidor, p_concepto) > 2:
            errores.append(
                f"inversion.conceptos.{i}: «{detalle}» ocupa más de 2 líneas en la tabla. Acórtalo."
            )
        if lineas_parrafo(medidor, p_importe) > 1:
            errores.append(f"inversion.conceptos.{i}: el importe no cabe en una línea.")

    quitar_desc = not contenido["_con_descuento"]
    quitar_imp = not contenido["_con_impuesto"]
    for entrada in mapa["textos"]:
        parrafo = parrafos[entrada["p"]]
        if (entrada.get("solo_con_descuento") and quitar_desc) or (
            entrada.get("solo_con_impuesto") and quitar_imp
        ):
            continue
        for marcador, ruta in entrada["campos"].items():
            try:
                texto = _texto(
                    valor(contenido, ruta)
                    if not ruta.startswith("_")
                    else contenido.get(ruta)
                )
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
            reemplazos.append(("texto", entrada["p"], marcador, texto))
            _reemplazar(parrafo, marcador, texto)
        final = "".join(t.text or "" for t in parrafo.iter(qn("w:t")))
        reemplazos.append(("parrafo", entrada["p"], final))
        if MARCADOR.search(final):
            continue
        ocupa = lineas_parrafo(medidor, parrafo)
        if ocupa > entrada["max_lineas"]:
            campos = ", ".join(
                dict.fromkeys(DERIVADOS.get(r, r) for r in entrada["campos"].values())
            )
            errores.append(
                f"{campos} (párrafo {entrada['p']}): ocupa {ocupa} líneas y caben {entrada['max_lineas']}. Acórtalo."
            )

    if quitar_desc:
        for p in mapa["filas_que_se_quitan_sin_descuento"]:
            _quitar(_fila(parrafos[p]))
        for p in mapa["filas_de_condiciones_sin_descuento"]:
            _quitar_fila_cebra(_fila(parrafos[p]))
        for p in mapa["parrafos_que_se_quitan_sin_descuento"]:
            _quitar(parrafos[p])
    if quitar_imp:
        for p in mapa["filas_que_se_quitan_sin_impuesto"]:
            _quitar(_fila(parrafos[p]))

    try:
        corto = _texto(valor(contenido, "producto.nombre_corto")) or "[Producto]"
    except TipoInvalido:
        corto = "[Producto]"  # el error ya se reportó en el campo
    for seccion in documento.sections:
        for parte in (
            seccion.header,
            seccion.first_page_header,
            seccion.even_page_header,
        ):
            for parrafo in parte._element.iter(qn("w:p")):
                for marcador in mapa["encabezado"]:
                    _reemplazar(parrafo, marcador, corto)
    for marcador in mapa["encabezado"]:
        reemplazos.append(("encabezado", marcador, corto))

    restos = set()
    partes = [documento.element.body] + [s.header._element for s in documento.sections]
    for parte in partes:
        for parrafo in parte.iter(qn("w:p")):
            texto = "".join(t.text or "" for t in parrafo.iter(qn("w:t")))
            restos.update(MARCADOR.findall(texto))
    for resto in sorted(restos):
        if not any(resto in e for e in errores):
            errores.append(f"quedó el marcador {resto} sin llenar.")

    if (errores and not borrador) or salida is None:
        return None, errores
    salida.mkdir(parents=True, exist_ok=True)
    nombre = contenido.get("archivo")
    if not (isinstance(nombre, str) and NOMBRE_ARCHIVO.fullmatch(nombre)):
        nombre = "cotizacion-hds"  # nunca una ruta: el error ya se reportó
    destino = salida / f"{nombre}{'-BORRADOR' if borrador else ''}.docx"
    documento.save(str(destino))
    return destino, errores


# --------------------------------------------------------------------------- Google Docs

MAPA_DOCS = RAIZ / "assets" / "mapa-cotizacion-docs.json"
TAMANO_LOTE_DOCS = (
    60  # solicitudes por llamada a Google: lo que el agente copia sin errores
)
SIMPLES = ("MES", "DD")  # el calendario de vigencia: el párrafo entero es el marcador
FILA_A_DOCS = "[Concepto] · [cant. × $ unit.]"
FILAS_CONCEPTO_DOCS = ("concepto_a", "concepto_b")
GOOGLE = RAIZ / "assets" / "google.json"


def marcadores_de_parrafo(texto: str) -> list[tuple[int, str]]:
    """Los marcadores de un párrafo con su posición, igual en Word y en Docs."""
    if texto.strip() in SIMPLES:
        return [(texto.index(texto.strip()), texto.strip())]
    return [(m.start(), m.group(0)) for m in MARCADOR.finditer(texto)]


def _u16(texto: str) -> int:
    return len(texto.encode("utf-16-le")) // 2


def _claves_word() -> tuple[list[list[str]], list[str]]:
    """La clave «marcador#n» y el texto de cada párrafo de la plantilla de Word, en orden de lectura."""
    documento = Document(str(PLANTILLA_COTIZACION))
    conteo: dict[str, int] = {}
    claves: list[list[str]] = []
    textos: list[str] = []
    for parrafo in documento.element.body.iter(qn("w:p")):
        texto = "".join(t.text or "" for t in parrafo.iter(qn("w:t")))
        propias = []
        if (
            FILA_A_DOCS not in texto
        ):  # la fila de concepto va aparte, como en el mapa de Docs
            for _, marcador in marcadores_de_parrafo(texto):
                n = conteo.get(marcador, 0)
                conteo[marcador] = n + 1
                propias.append(f"{marcador}#{n}")
        claves.append(propias)
        textos.append(texto.strip())
    return claves, textos


def _reemplazo_docs(
    inicio: int, marcador: str, texto: str, segmento=None
) -> list[dict]:
    """Escribe después del primer carácter del marcador y luego lo borra: así conserva su estilo."""
    base = {"segmentId": segmento} if segmento else {}
    largo, largo_marcador = _u16(texto), _u16(marcador)
    return [
        {"insertText": {"location": {**base, "index": inicio + 1}, "text": texto}},
        {
            "deleteContentRange": {
                "range": {
                    **base,
                    "startIndex": inicio + 1 + largo,
                    "endIndex": inicio + largo + largo_marcador,
                }
            }
        },
        {
            "deleteContentRange": {
                "range": {**base, "startIndex": inicio, "endIndex": inicio + 1}
            }
        },
    ]


def _borrar_fila(fila: dict) -> dict:
    return {
        "deleteTableRow": {
            "tableCellLocation": {
                "tableStartLocation": {"index": fila["tabla"]},
                "rowIndex": fila["fila"],
                "columnIndex": 0,
            }
        }
    }


def _correr_cebra(fila: dict) -> list[dict]:
    """Antes de borrar una fila de una tabla en cebra, cada fila de abajo toma el fondo de la de arriba."""
    cebra, k = fila.get("cebra") or [], fila["fila"]
    solicitudes = []
    for j in range(k + 1, len(cebra)):
        if cebra[j] == cebra[j - 1]:
            continue
        fondo = {"color": cebra[j - 1]} if cebra[j - 1] else {}
        solicitudes.append(
            {
                "updateTableCellStyle": {
                    "tableCellStyle": {"backgroundColor": fondo},
                    "fields": "backgroundColor",
                    "tableRange": {
                        "tableCellLocation": {
                            "tableStartLocation": {"index": fila["tabla"]},
                            "rowIndex": j,
                            "columnIndex": 0,
                        },
                        "rowSpan": 1,
                        "columnSpan": fila["columnas"],
                    },
                }
            }
        )
    return solicitudes


def solicitudes_docs(contenido: dict) -> tuple[list[dict], list[str]]:
    """Valida y mide igual que la versión de Word y devuelve las solicitudes para la copia de Docs.

    Van de atrás hacia adelante: cada cambio deja intactas las posiciones de lo que falta,
    así que los lotes valen tal cual siempre que se pasen en orden.
    """
    reemplazos: list[tuple] = []
    _, errores = llenar_cotizacion(contenido, None, False, reemplazos)
    if errores:
        return [], errores
    mapa = json.loads(MAPA_DOCS.read_text(encoding="utf-8"))
    plantilla = json.loads(GOOGLE.read_text(encoding="utf-8"))[
        "plantilla_cotizacion_docs"
    ]
    if mapa.get("documento") != plantilla:
        raise ErrorContenido(
            "La plantilla de Docs de assets/google.json no es la que se mapeó: las posiciones no "
            "sirven para otra copia. Pide a SysteC que vuelva a mapear la plantilla."
        )
    claves_word, textos_word = _claves_word()
    todas_word = {c for propias in claves_word for c in propias}
    if todas_word != set(mapa["marcadores"]):
        sobran = sorted(set(mapa["marcadores"]) ^ todas_word)[:5]
        raise ErrorContenido(
            "La plantilla de Docs y la de Word ya no tienen los mismos marcadores "
            f"({', '.join(sobran)}…): hay que volver a mapear la plantilla de Docs."
        )
    # Mismo orden de lectura: las claves de Word en orden tienen que ser las de Docs por posición,
    # y cada una en un párrafo con el mismo texto.
    orden_word = [c for propias in claves_word for c in propias]
    orden_docs = sorted(mapa["marcadores"], key=mapa["marcadores"].get)
    distinta = next(
        (w for w, d in zip(orden_word, orden_docs) if w != d), None
    ) or next(
        (
            c
            for propias, texto in zip(claves_word, textos_word)
            for c in propias
            if mapa["textos"].get(c) != texto
        ),
        None,
    )
    if distinta:
        raise ErrorContenido(
            f"{distinta.split('#')[0]} no está en el mismo lugar en Word y en Docs: "
            "hay que volver a mapear la plantilla de Docs."
        )

    cambios: list[tuple[int, list[dict]]] = []  # (posición, solicitudes)
    usadas: set[str] = set()
    for tipo, *datos in reemplazos:
        if tipo == "texto":
            p, marcador, texto = datos
            clave = next(
                (c for c in claves_word[p] if c.startswith(marcador + "#")), None
            )
            if clave is None or clave in usadas:
                raise ErrorContenido(
                    f"El marcador {marcador} del párrafo {p} no está en el mapa de Docs."
                )
            usadas.add(clave)
            inicio = mapa["marcadores"][clave]
            cambios.append((inicio, _reemplazo_docs(inicio, marcador, texto)))
        elif tipo == "concepto":
            i, detalle, importe = datos
            if i >= len(FILAS_CONCEPTO_DOCS):
                raise ErrorContenido(
                    f"La plantilla de Docs tiene {len(FILAS_CONCEPTO_DOCS)} filas de concepto y llegó el concepto {i + 1}."
                )
            fila = mapa["filas"][FILAS_CONCEPTO_DOCS[i]]
            for (inicio, marcador), texto in (
                (fila["importe"], importe),
                (fila["detalle"], detalle),
            ):
                cambios.append((inicio, _reemplazo_docs(inicio, marcador, texto)))

    con_conceptos = sum(1 for r in reemplazos if r[0] == "concepto")
    filas = mapa["filas"]
    borradas: list[tuple[int, int]] = []
    if con_conceptos < 2:
        cambios.append(
            (filas["concepto_b"]["inicio"], [_borrar_fila(filas["concepto_b"])])
        )
    if not (contenido.get("inversion") or {}).get("descuento"):
        for nombre in ("descuento", "condicion_descuento"):
            cambios.append(
                (
                    filas[nombre]["inicio"],
                    _correr_cebra(filas[nombre]) + [_borrar_fila(filas[nombre])],
                )
            )
            borradas.append((filas[nombre]["inicio"], filas[nombre]["fin"]))
        ahorro = mapa["parrafos"]["ahorro"]
        cambios.append(
            (
                ahorro["borrar"][0],
                [
                    {
                        "deleteContentRange": {
                            "range": {
                                "startIndex": ahorro["borrar"][0],
                                "endIndex": ahorro["borrar"][1],
                            }
                        }
                    }
                ],
            )
        )
        borradas.append((ahorro["inicio"], ahorro["fin"]))
    if not (contenido.get("inversion") or {}).get("impuesto"):
        cambios.append((filas["impuesto"]["inicio"], [_borrar_fila(filas["impuesto"])]))
        borradas.append((filas["impuesto"]["inicio"], filas["impuesto"]["fin"]))

    # Ningún marcador puede quedar en el documento: o se llenó o su fila se borró.
    concepto_a = filas["concepto_a"]["importe"][0]
    for clave, inicio in mapa["marcadores"].items():
        if clave in usadas or inicio == concepto_a:
            continue
        if not any(a <= inicio < b for a, b in borradas):
            errores.append(
                f"quedó el marcador {clave.split('#')[0]} sin llenar en Docs."
            )
    if errores:
        return [], errores

    solicitudes: list[dict] = []
    textos = {r[1]: r[2] for r in reemplazos if r[0] == "encabezado"}
    encabezado = []
    for entrada in mapa["encabezado"]:
        texto = textos.get(entrada["marcador"])
        if texto is None:
            errores.append(
                f"quedó el marcador {entrada['marcador']} del encabezado sin llenar en Docs."
            )
            continue
        encabezado.append(entrada | {"texto": texto})
    if errores:
        return [], errores
    # cada segmento de atrás hacia adelante, igual que el cuerpo
    for entrada in sorted(
        encabezado, key=lambda e: (e["segmento"], e["inicio"]), reverse=True
    ):
        solicitudes += _reemplazo_docs(
            entrada["inicio"],
            entrada["marcador"],
            entrada["texto"],
            entrada["segmento"],
        )
    for _, lote in sorted(cambios, key=lambda c: c[0], reverse=True):
        solicitudes += lote
    return solicitudes, []


def textos_del_agente(contenido: dict) -> list[str]:
    """Los textos que el agente puso en la cotización (no el texto fijo de la plantilla)."""
    reemplazos: list[tuple] = []
    llenar_cotizacion(copy.deepcopy(contenido), None, True, reemplazos)
    # el párrafo entero: una huérfana puede caer donde el texto fijo («Hola, …») y el del agente se juntan
    return [str(r[-1]) for r in reemplazos] + [
        str(r[2]) for r in reemplazos if r[0] == "concepto"
    ]


def revisar_pdf_cotizacion(
    pdf: Path, total: str, textos_propios: list[str] | None = None
) -> list[str]:
    hallazgos = revisar_pdf(pdf, paginas_esperadas=3, textos_propios=textos_propios)
    mapa = json.loads(MAPA_COTIZACION.read_text(encoding="utf-8"))
    paginas, _ = _leer_pdf(pdf)
    textos = [" ".join(r[4] for r in renglones) for _, _, renglones in paginas]
    for ancla, pagina in mapa["anclas_de_pagina"].items():
        donde = [i + 1 for i, t in enumerate(textos) if ancla in t]
        if pagina not in donde:
            desbordada = pagina - 1
            hallazgos.append(
                f"La página {desbordada} se desbordó: «{ancla}» debería empezar en la página {pagina} y está en "
                f"{donde or 'ninguna'}. Acorta lo de la página {desbordada}: {QUE_VA_EN_CADA_PAGINA.get(desbordada, '')}."
            )
            break  # lo que sigue se corrió por arrastre; se corrige la primera página que se pasó
    cifra = total.split(" ")[0]
    todo = " ".join(textos)
    for etiqueta, antes in (
        ("la caja de inversión de la página 1", "INVERSIÓN TOTAL"),
        ("la fila Total de la tabla", "Total "),
        ("«Lo que incluye tu inversión de…»", "inversión de"),
    ):
        posicion = todo.find(antes)
        if posicion < 0 or cifra not in todo[posicion : posicion + len(antes) + 60]:
            hallazgos.append(f"El total {total} no aparece en {etiqueta}.")
    return hallazgos


# --------------------------------------------------------------------------- comandos


def comando_campos() -> None:
    mapa = json.loads(MAPA_COTIZACION.read_text(encoding="utf-8"))
    documento = Document(str(PLANTILLA_COTIZACION))
    parrafos = list(documento.element.body.iter(qn("w:p")))
    medidor = Medidor()
    print("campo | líneas | caracteres aprox. por línea")
    for entrada in mapa["textos"]:
        parrafo = parrafos[entrada["p"]]
        rpr = next(
            (
                r.find(qn("w:rPr"))
                for r in parrafo.iter(qn("w:r"))
                if "".join(t.text or "" for t in r.iter(qn("w:t"))).strip()
            ),
            None,
        )
        por_linea = int(
            _ancho_disponible(parrafo)
            / medidor.ancho("a", _negrita(rpr), _puntos(rpr))
            * 0.9
        )
        for ruta in entrada["campos"].values():
            if not ruta.startswith("_"):
                print(f"{ruta} | {entrada['max_lineas']} | ~{por_linea}")
    print(
        f"inversion.conceptos | hasta {mapa['fila_concepto']['filas_max']} filas | concepto y detalle en 2 líneas"
    )


def comando_cotizacion(args) -> int:
    ruta = Path(args.contenido)
    contenido = json.loads(ruta.read_text(encoding="utf-8"))
    try:
        destino, errores = llenar_cotizacion(
            contenido, Path(args.salida), args.borrador
        )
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
    original = json.loads(ruta.read_text(encoding="utf-8"))
    derivados, _ = calcular(copy.deepcopy(original))
    hallazgos = revisar_pdf_cotizacion(
        pdf, derivados["_total"], textos_del_agente(original)
    )
    if hallazgos:
        print("El PDF salió pero tiene problemas; no se envía:")
        for hallazgo in hallazgos:
            print(f"  - {hallazgo}")
        return 4
    print(f"PDF: {pdf}")
    print(
        "Revisión del PDF: 3 páginas, cada sección en la suya, el total 3 veces, sin textos montados, todo en Poppins."
    )
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    sub = parser.add_subparsers(dest="comando", required=True)
    c = sub.add_parser("cotizacion", help="llena la plantilla de cotización")
    c.add_argument("contenido")
    c.add_argument("--salida", default="salida")
    c.add_argument(
        "--borrador",
        action="store_true",
        help="emite el .docx aunque haya errores, para revisión interna",
    )
    c.add_argument("--sin-pdf", action="store_true", help="solo el editable")
    sub.add_parser("campos", help="lista los campos y cuánto cabe en cada uno")
    g = sub.add_parser(
        "google", help="valida y da las solicitudes para la copia de Google Docs"
    )
    g.add_argument("contenido")
    g.add_argument("--salida", default="trabajo/solicitudes-cotizacion.json")
    r = sub.add_parser(
        "revisar-pdf", help="revisa un PDF exportado a mano (sin LibreOffice)"
    )
    r.add_argument("pdf")
    r.add_argument("contenido", help="el contenido.json, para saber el total")
    r.add_argument("--json", action="store_true")
    args = parser.parse_args()
    if args.comando == "campos":
        comando_campos()
        return 0
    if args.comando == "google":
        contenido = json.loads(Path(args.contenido).read_text(encoding="utf-8"))
        try:
            solicitudes, errores = solicitudes_docs(contenido)
        except ErrorContenido as error:
            limpiar_lotes(Path(args.salida))
            print(f"ERROR: {error}")
            return 2
        if errores:
            limpiar_lotes(Path(args.salida))
            print(f"{len(errores)} cosas por corregir antes de emitir:")
            for error in errores:
                print(f"  - {error}")
            print("No se escribió nada. Corrige el contenido.json y vuelve a correr.")
            return 1
        carpeta, n = escribir_lotes(solicitudes, Path(args.salida))
        print(
            f"{len(solicitudes)} solicitudes en {n} lotes ({carpeta}/lote-01.json …). "
            "Pásalos en orden a la copia de la plantilla de Docs con update_doc."
        )
        return 0
    if args.comando == "revisar-pdf":
        original = json.loads(Path(args.contenido).read_text(encoding="utf-8"))
        derivados, _ = calcular(copy.deepcopy(original))
        hallazgos = revisar_pdf_cotizacion(
            Path(args.pdf), derivados["_total"], textos_del_agente(original)
        )
        if args.json:
            print(
                json.dumps(
                    {"ok": not hallazgos, "hallazgos": hallazgos}, ensure_ascii=False
                )
            )
        else:
            for hallazgo in hallazgos:
                print(f"  - {hallazgo}")
            print("Sin problemas." if not hallazgos else f"{len(hallazgos)} problemas.")
        return 1 if hallazgos else 0
    return comando_cotizacion(args)


if __name__ == "__main__":
    sys.exit(main())
