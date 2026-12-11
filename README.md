# Agente de propuestas HDS: el paquete

Reemplaza al agente de Houston. Es una skill (`propuestas-hds/`) que HDS instala en **su propia** cuenta de Claude o de ChatGPT. Lleva el conocimiento en Markdown, las plantillas oficiales y dos scripts: uno valida la propuesta y da los cambios para su copia en Google Slides, y otro hace lo mismo con la cotización en Google Docs (decisión del 2026-12-11). Los dos tienen respaldo en PowerPoint y Word, y los dos revisan el PDF. Desde el 2026-12-10.

## Qué resuelve

| Problema en Houston | Cómo lo resuelve el paquete |
|---|---|
| El texto se montaba sobre otro | El agente ya no dibuja: escribe un `contenido.json` y `scripts/documentos_hds.py` lo pone en la plantilla. Antes de escribir mide cada texto con Poppins contra el espacio libre real de su caja; si no cabe, no emite y dice qué palabras sobran. Después revisa el PDF dibujado |
| Retos del cliente inventados | Cada antecedente de *Punto de partida* exige su `fuente` (cita o campo de la ficha); sin fuente, no sale |
| Precios mal calculados | El script calcula importes, descuento, IVA y total; si el agente escribe otra cifra, se detiene. Lo que no tiene tarifa va «Por confirmar», fuera del total. Un descuento no sale sin quién lo autorizó, y en MXN no sale sin IVA o sin el motivo de la exención |
| Lecturas repetidas del Drive | El conocimiento va dentro de la skill, en `references/`; se lee una vez por caso |
| Cuentas de SysteC | Corre en la cuenta de HDS |

## Qué hay dentro

```
propuestas-hds/
  SKILL.md                      instrucciones del agente: reglas, flujo y paradas
  references/                   criterios v2.0, políticas, tarifas (CSV), términos,
                                identidad visual, fichas de entrada, guías de la
                                propuesta y de la cotización campo por campo,
                                catálogo (27 productos)
  scripts/documentos_hds.py     propuesta: mide, da los lotes para Slides y revisa el PDF
  scripts/cotizacion_hds.py     cotización: valida descuento e IVA, da los lotes para Docs
                                y revisa el PDF
  assets/                       plantillas oficiales, mapas de campos, Poppins (OFL)
  ejemplos/                     contenido de Columbia (propuesta) y del Tec (cotización)
```

## Cómo se instala

**En Claude (recomendado).** El script necesita ejecutar código, y las skills de Claude lo traen.
1. En la cuenta de HDS: *Configuración → Capacidades*, activar ejecución de código y creación de archivos.
2. Comprimir la carpeta sin cachés de Python y subir el `.zip` en *Configuración → Capacidades → Skills*:
   `zip -r propuestas-hds.zip propuestas-hds -x '*/__pycache__/*' '*.pyc' '*.DS_Store'`
3. Conectar Google Drive y Gmail de HDS si quieren que lea las transcripciones y deje el borrador del correo.
4. Copiar las plantillas de Slides y Docs al Drive de HDS, poner sus IDs en `assets/google.json` y volver a mapear la de Docs (`execution/mapear_plantilla_docs.py <id>`, herramienta de SysteC) antes de subir el zip: el generador se detiene si la plantilla no es la que se mapeó. Lo mismo cada vez que Marketing cambie la plantilla de Docs.

**En ChatGPT.** No tiene skills: se arma un Proyecto.
1. Pegar el cuerpo de `SKILL.md` (sin el encabezado entre `---`) en las instrucciones del Proyecto.
2. Subir como archivos del Proyecto: todo `references/`, `scripts/documentos_hds.py` y `assets/`.
3. Pedirle que corra el script con su intérprete de código.

## Cómo se corre a mano

```bash
pip install python-pptx python-docx fonttools pillow pymupdf   # o pdfplumber en lugar de pymupdf
python propuestas-hds/scripts/documentos_hds.py campos
python propuestas-hds/scripts/documentos_hds.py propuesta contenido.json --salida salida/
python propuestas-hds/scripts/cotizacion_hds.py cotizacion contenido.json --salida salida/
python propuestas-hds/scripts/documentos_hds.py google contenido.json --salida trabajo/solicitudes.json
python propuestas-hds/scripts/cotizacion_hds.py google contenido.json --salida trabajo/solicitudes-cotizacion.json
python propuestas-hds/scripts/cotizacion_hds.py revisar-pdf cotizacion.pdf contenido.json
python propuestas-hds/scripts/documentos_hds.py revisar-pdf salida/archivo.pdf --paginas 11 --json
```

El PDF lo exporta LibreOffice si está instalado (con Poppins cargada en un perfil temporal, sin instalar nada). Si no está, el script deja el `.pptx` y avisa: se exporta desde PowerPoint y se corre `revisar-pdf` sobre ese PDF.

## Cómo se prueba

`python execution/probar_paquete.py` (o `--rapido` sin PDF, `--json` para el panel). Corre 28 casos: los que tienen que salir (el ejemplo, Unilever, la cotización base, con descuento y con dos conceptos, los lotes de Slides y de Docs) y los que tienen que detenerse (textos que no caben, huérfanas, fuentes que faltan, totales mal sumados, imágenes malas, precios en cero, IVA mal escrito, cotizaciones vencidas…). Los lotes de Docs se aplican, sin Google, sobre el texto guardado de la plantilla (`pruebas-del-paquete/plantilla-docs-texto.json`): si una posición se corre o queda un marcador, la prueba falla. Se corre después de tocar un script, un mapa o una plantilla; si cambia la plantilla de Docs, antes se corre `execution/mapear_plantilla_docs.py <id>`. Los casos viven en `pruebas-del-paquete/` y `execution/`, fuera de la skill: no se le entregan a HDS.

Lo que falló en el camino y lo que sigue abierto lo lleva SysteC en su registro del proyecto.

## Lo que se probó y lo que no

Todo el 2026-12-10, en el Mac de Sara con LibreOffice 26.8.

- **Propuesta.** La de Columbia sale en 11 páginas, sin textos montados, toda en Poppins. Un caso con titular y tarjeta largos, total mal sumado y un antecedente sin fuente se detiene con los cuatro errores. `revisar-pdf` detecta un texto montado con PyMuPDF y con pdfplumber. El revisor de código encontró tres defectos graves (tabla de 4 filas sobre el total, «None» en unidades, total en $0 sin aviso) y siete más; se corrigieron y sus 16 escenarios de prueba se volvieron a correr: todos se detienen con el error que corresponde, y el de participantes confirmados sale bien. El revisor visual aprobó la posición de fotos y logos (de prueba: rectángulos de color).
- **Cotización.** La del Tec sale en 3 páginas con y sin descuento; el revisor visual confirmó que el total es el mismo en sus 3 lugares y que sin descuento no queda hueco ni asterisco suelto. Con textos largos se detiene antes de escribir; con descuento y párrafo largo, el PDF se pasa a 4 páginas y el script dice que se desbordó la página 1 y qué acortar.
- **Google Slides y Docs, 2026-12-11.** La propuesta de Unilever en Slides pasa la revisión del PDF exportado por Google. La cotización del Tec en Docs y el peor caso (dos conceptos, descuento del 15 % e IVA) salen en 3 páginas, con el total en sus 3 lugares y sin marcadores; los lotes se probaron con el conector `update_doc`, el mismo que usará el agente. El revisor visual confirmó que los textos conservan su estilo. Encontró dos defectos que ya están corregidos: palabras solas que la revisión del PDF no veía (Google pone cada línea en su propio bloque) y el sombreado de la tabla de condiciones, que se desfasaba al quitar la fila del descuento (también en Word).
- **Sin probar:** correr la skill dentro de la cuenta de Claude o de ChatGPT de HDS (qué librerías trae cada entorno y si hay LibreOffice ahí) y la conexión con su Gmail y su Drive. Es lo primero de la conexión en vivo. Tampoco se abrió el resultado en PowerPoint ni en Word: lo medido es LibreOffice, y para el alto de línea se usa el peor caso entre los dos (1,4 veces el tamaño de la letra; PowerPoint ~1,37 medido en el PDF de Columbia, LibreOffice ~1,2).

## Pendiente

- **Las decisiones de HDS** que el paquete no puede tomar (plantillas, fotos, fichas, tarifas y reglas de descuento): las lleva SysteC con HDS.
