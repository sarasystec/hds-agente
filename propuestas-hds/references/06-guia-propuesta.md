# Guía de la propuesta HDS: campo por campo

> Fuente: Plantilla_Propuesta_HDS.pptx y su guía por colores (Drive, 05 Identidad de Marca). Las líneas que caben las midió `scripts/documentos_hds.py campos` sobre la plantilla real, con la letra Poppins, contra el espacio libre antes de la siguiente pieza. Donde la guía por colores permite más de lo que cabe, manda lo que cabe.


Once diapositivas, siempre en este orden. Los rótulos de sección son fijos. Lo que no tiene campo es fijo y no se toca.


## Reglas de los campos

- **Caracteres por línea** es aproximado: el script mide el ancho real de cada letra. Si te pasas, el error dice qué palabras sobran.
- Títulos en una línea. Tarjetas y descripciones, en las líneas indicadas.
- `punto_de_partida.tarjetas.0` y `.1` llevan `fuente` (cita o campo de la ficha). La tarjeta 2 es el siguiente paso que propone HDS.
- `alcance.entregables.N.concepto` (opcional) enlaza el entregable con una fila de la inversión; si lo pones, la cifra tiene que ser igual a las unidades de esa fila.
- `inversion.conceptos`: hasta 4 filas. Cada fila lleva `concepto`, `unidades`, `costo_unitario`. Si el precio depende del número de participantes y ese número no está confirmado, usa `"por_participante": true` y la nota tiene que decir que N está por confirmar. Lo que no tiene tarifa va con `"por_confirmar": true` y queda fuera del total.
- El total lo calcula el script. Si escribes `total` o `importe`, el script los compara con su cuenta y se detiene si no coinciden.
- `imagenes`: `foto_portada` y `foto_cierre` horizontales de 1400 px o más; `foto_objetivos` de 900 px o más; `logo_producto_1`, `logo_producto_2` y `grafica_instrumento` obligatorios; `logo_cliente` opcional (si no está, va `alianza.nombre_cliente`). En la propuesta de Google Slides cada imagen es el **ID de Drive** del archivo en la biblioteca de Marketing (compartida por enlace); en el respaldo de PowerPoint, la ruta del archivo local. Google no da el tamaño en píxeles de una foto, así que en Slides no se revisa la resolución: la biblioteca tiene que traer fotos de 1400 px o más.
- **Palabras huérfanas:** ningún texto de varias líneas puede terminar con una palabra sola en la última línea. El script lo revisa antes de escribir (midiendo con y sin margen, porque cada programa parte las líneas un poco distinto) y otra vez en el PDF dibujado.
- `encuadres` (opcional): si una foto no trae lo importante donde la guía lo pide (portada: del centro a la derecha; cierre: del centro a la izquierda), se ajusta el recorte con un número de 0 a 1, por ejemplo `"encuadres": {"foto_cierre": 0.87}` (0 deja ver el borde izquierdo de la foto, 1 el derecho).
- El pie de cada diapositiva es «Propuesta para `cliente.nombre` · `tema`» y cabe en una línea de unos 70 caracteres entre los dos.


## 01 · Portada

Cliente, titular, tema y fecha, con foto de portada.

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `cliente.nombre_mayusculas` (lo pone el script desde `cliente.nombre`) | 1 | ~50 |
| `portada.titular` | 2 | ~15 |
| `portada.tema` | 1 | ~28 |
| `portada.descripcion` | 1 | ~36 |
| `portada.mensaje_clave` | 2 | ~27 |
| `fecha.mes_anio` | 1 | ~53 |
| `fecha.ciudad` | 1 | ~53 |

## 02 · Punto de partida

La situación del cliente en 3 tarjetas (2 antecedentes con su fuente y el siguiente paso) e idea clave.

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `punto_de_partida.titular` | 1 | ~42 |
| `punto_de_partida.contexto` | 1 | ~84 |
| `punto_de_partida.tarjetas.0.titulo` | 1 | ~20 |
| `punto_de_partida.tarjetas.0.descripcion` | 3 | ~26 |
| `punto_de_partida.tarjetas.1.titulo` | 1 | ~20 |
| `punto_de_partida.tarjetas.1.descripcion` | 3 | ~26 |
| `punto_de_partida.tarjetas.2.titulo` | 1 | ~20 |
| `punto_de_partida.tarjetas.2.descripcion` | 3 | ~26 |
| `punto_de_partida.idea_clave` | 1 | ~83 |

## 03 · Propósito

Qué buscamos lograr, en un bloque con 3 verbos.

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `proposito.titular` | 1 | ~42 |
| `proposito.subtitulo` | 1 | ~84 |
| `proposito.texto` | 2 | ~70 |
| `proposito.verbos.0.verbo` | 1 | ~29 |
| `proposito.verbos.0.significado` | 2 | ~23 |
| `proposito.verbos.1.verbo` | 1 | ~29 |
| `proposito.verbos.1.significado` | 2 | ~23 |
| `proposito.verbos.2.verbo` | 1 | ~29 |
| `proposito.verbos.2.significado` | 2 | ~23 |

## 04 · El enfoque HDS

2 instrumentos o servicios con su logo, descripción del catálogo e idea clave.

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `enfoque.titular` | 1 | ~42 |
| `enfoque.subtitulo` | 1 | ~84 |
| `enfoque.productos.0.nombre` | 1 | ~17 |
| `enfoque.productos.0.aporta` | 1 | ~30 |
| `enfoque.productos.0.descripcion` | 2 | ~37 |
| `enfoque.productos.1.nombre` | 1 | ~17 |
| `enfoque.productos.1.aporta` | 1 | ~30 |
| `enfoque.productos.1.descripcion` | 2 | ~37 |
| `enfoque.idea_clave` | 1 | ~83 |

## 05 · El instrumento

Gráfica del modelo (texto exacto del reporte oficial) y "La clave".

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `instrumento.titular` | 1 | ~42 |
| `instrumento.subtitulo` | 1 | ~84 |
| `instrumento.clave` | 3 | ~16 |
| `instrumento.explicacion` | 3 | ~24 |

## 06 · Objetivos

Cinco objetivos con foto; el quinto es el más importante.

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `objetivos.rotulo` | 1 | ~112 |
| `objetivos.titular` | 1 | ~42 |
| `objetivos.subtitulo` | 1 | ~84 |
| `objetivos.lista.0` | 2 | ~43 |
| `objetivos.lista.1` | 2 | ~43 |
| `objetivos.lista.2` | 2 | ~43 |
| `objetivos.lista.3` | 2 | ~43 |
| `objetivos.lista.4` | 2 | ~42 |

## 07 · Experiencia o proceso

Cuatro etapas y la banda de duración o frecuencia.

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `proceso.rotulo` | 1 | ~112 |
| `proceso.titular` | 1 | ~42 |
| `proceso.subtitulo` | 1 | ~84 |
| `proceso.etapas.0.nombre` | 1 | ~17 |
| `proceso.etapas.0.descripcion` | 3 | ~21 |
| `proceso.etapas.1.nombre` | 1 | ~17 |
| `proceso.etapas.1.descripcion` | 3 | ~21 |
| `proceso.etapas.2.nombre` | 1 | ~17 |
| `proceso.etapas.2.descripcion` | 3 | ~21 |
| `proceso.etapas.3.nombre` | 1 | ~17 |
| `proceso.etapas.3.descripcion` | 3 | ~21 |
| `proceso.duracion` | 1 | ~74 |

## 08 · Alianza

Rol de HDS y rol del cliente, con logo del cliente o su nombre.

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `alianza.rotulo` | 1 | ~112 |
| `alianza.titular` | 1 | ~42 |
| `alianza.subtitulo` | 1 | ~84 |
| `alianza.rol_hds` | 1 | ~26 |
| `alianza.que_hace_hds` | 3 | ~38 |
| `alianza.nombre_cliente` | 1 | ~46 |
| `alianza.rol_cliente` | 1 | ~26 |
| `alianza.que_hace_cliente` | 3 | ~38 |
| `alianza.idea_clave` | 1 | ~83 |

## 09 · Alcance y entregables

Cuatro entregables con cifra, unidad y nota. Las cifras coinciden con las unidades de la inversión.

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `alcance.titular` | 1 | ~42 |
| `alcance.subtitulo` | 1 | ~84 |
| `alcance.entregables.0.cifra` | 1 | ~10 |
| `alcance.entregables.0.unidad` | 1 | ~20 |
| `alcance.entregables.0.titulo` | 1 | ~22 |
| `alcance.entregables.0.descripcion` | 2 | ~28 |
| `alcance.entregables.1.cifra` | 1 | ~10 |
| `alcance.entregables.1.unidad` | 1 | ~20 |
| `alcance.entregables.1.titulo` | 1 | ~22 |
| `alcance.entregables.1.descripcion` | 2 | ~28 |
| `alcance.entregables.2.cifra` | 1 | ~10 |
| `alcance.entregables.2.unidad` | 1 | ~20 |
| `alcance.entregables.2.titulo` | 1 | ~22 |
| `alcance.entregables.2.descripcion` | 2 | ~28 |
| `alcance.entregables.3.cifra` | 1 | ~10 |
| `alcance.entregables.3.unidad` | 1 | ~20 |
| `alcance.entregables.3.titulo` | 1 | ~22 |
| `alcance.entregables.3.descripcion` | 2 | ~28 |
| `alcance.notas` | 2 | ~99 |

## 10 · Propuesta económica

Tabla de inversión (hasta 4 conceptos), total y notas. Precios sugeridos, sujetos a validación.

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `inversion.subtitulo` | 1 | ~84 |
| `inversion.total_texto` (lo calcula el script) | 1 | ~21 |
| `inversion.notas` | 2 | ~113 |

## 11 · Cierre

Frase de cierre con remate en lima, mensaje final y foto.

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `cierre.frase` | 2 | ~15 |
| `cierre.remate` | 2 | ~15 |
| `cierre.mensaje` | 2 | ~29 |

## 10 · Propuesta económica

Tabla de inversión (hasta 4 conceptos), total y notas. Precios sugeridos, sujetos a validación.

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `inversion.conceptos` | hasta 4 filas | concepto en 2 líneas máximo |
