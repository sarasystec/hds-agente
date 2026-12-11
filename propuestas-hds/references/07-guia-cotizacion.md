# Guía de la cotización HDS: campo por campo

> Fuente: Plantilla_Cotizacion_HDS.docx y su guía por colores (Drive, 05 Identidad de Marca). Las líneas que caben las midió `scripts/cotizacion_hds.py campos` sobre la plantilla real, con Poppins, contra el ancho de cada celda.

Carta, 3 páginas, siempre: la 1 con portada, alcance e inversión; la 2 con beneficios, resumen y pasos; la 3 con condiciones y anexo. Lo que no tiene campo es fijo y no se toca.

## Reglas

- `cliente.buyer`: `organizacion`, `practica` o `institucion`. De ahí sale el rótulo «PARA TU …».
- `fechas.emision` y `fechas.vigencia` van como `AAAA-MM-DD`; el script las escribe en letra y arma el calendario de vigencia. Una cotización vencida, o con emisión a más de 30 días de hoy, no sale.
- `inversion.moneda`: `MXN` o `USD`. `inversion.conceptos`: **hasta 2** (con 3 la página 1 se desborda), cada uno con `concepto`, `cantidad` y `unitario` de `tarifas-2026.csv`, los dos mayores que cero. **Una cotización no lleva conceptos sin precio:** si falta una tarifa, es «Información insuficiente» hasta que Ventas o Finanzas la den (en una propuesta sí se puede dejar «por confirmar»).
- **IVA:** en MXN va `"impuesto": {"nombre": "IVA", "porcentaje": 16}` (16, no 0.16). Si no aplica (por ejemplo, exportación de servicios), `"exencion"` con el motivo corto; sin una de las dos, no sale.
- **Descuento:** solo con `porcentaje`, `motivo`, `vigencia` y `autorizado_por` (quién lo autorizó o la regla de la política de precios que lo da). La política dice que TMBC, certificaciones, servicios y materiales no tienen descuento por volumen; SHL sí, por tramos. Sin descuento, el script quita sus filas y el «Ahorras…». La vigencia del descuento cae entre la emisión y la vigencia de la cotización.
- El script calcula importes, descuento, subtotal, impuesto y total; el total sale igual en sus 3 lugares. Si escribes `total` o `importe`, los compara y se detiene si no coinciden.
- Si el PDF pasa de 3 páginas, el script dice qué página se desbordó y qué acortar. Con descuento la página 1 lleva dos renglones más: conviene un párrafo de 2 líneas.
- El PDF se revisa siempre con `python scripts/cotizacion_hds.py revisar-pdf archivo.pdf contenido.json`, venga de Google Docs o de Word. **Las palabras solas en la última línea se ven ahí, no antes:** Google arma las tablas con anchos un poco distintos a los de Word y no hay forma fiable de medirlas de antemano. Si una queda sola en un texto tuyo, se reescribe ese texto (más corto o más largo) y se genera otra copia. Las del texto fijo de la plantilla no se reportan.
- `producto.nombre_corto` es el nombre con que se le dice al producto, no el oficial: «Strong», no «Strong Interest Inventory®». Va en una celda angosta y en el encabezado de las páginas 2 y 3.
- `alcance` lleva 3 elementos, `beneficios` 3 y `resumen` 4.

## Campos

| Campo | Líneas que caben | Caracteres por línea |
|---|---|---|
| `producto.nombre_oficial` | 2 | ~17 |
| `producto.subtitulo` | 1 | ~40 |
| `cliente.contacto` | 2 | ~18 |
| `cliente.empresa_o_area` | 2 | ~21 |
| `fechas.emision` | 1 | ~21 |
| `producto.nombre_corto` | 2 | ~15 |
| `producto.modalidad` | 2 | ~15 |
| `producto.participantes` | 2 | ~15 |
| `producto.idioma_o_acceso` | 2 | ~15 |
| `titular` | 3 | ~22 |
| `cliente.nombre_saludo` | 3 | ~34 |
| `parrafo` | 3 | ~34 |
| `alcance.0.verbo` | 1 | ~29 |
| `alcance.0.incluye` | 1 | ~31 |
| `alcance.1.verbo` | 1 | ~29 |
| `alcance.1.incluye` | 1 | ~31 |
| `alcance.2.verbo` | 1 | ~29 |
| `alcance.2.incluye` | 1 | ~31 |
| `nota_operativa` | 2 | ~34 |
| `inversion.moneda` | 1 | ~13 |
| `asesora.nombre` | 1 | ~32 |
| `asesora.puesto` | 1 | ~32 |
| `beneficios.0.titulo` | 1 | ~18 |
| `beneficios.0.descripcion` | 2 | ~21 |
| `beneficios.1.titulo` | 1 | ~18 |
| `beneficios.1.descripcion` | 2 | ~21 |
| `beneficios.2.titulo` | 1 | ~18 |
| `beneficios.2.descripcion` | 2 | ~21 |
| `pregunta_clave` | 2 | ~63 |
| `resumen.0.cifra` | 1 | ~10 |
| `resumen.1.cifra` | 1 | ~10 |
| `resumen.2.cifra` | 1 | ~10 |
| `resumen.3.cifra` | 1 | ~10 |
| `resumen.0.que_es` | 2 | ~16 |
| `resumen.1.que_es` | 2 | ~16 |
| `resumen.2.que_es` | 2 | ~16 |
| `resumen.3.que_es` | 2 | ~16 |
| `pasos.pago.titulo` | 1 | ~15 |
| `pasos.pago.descripcion` | 2 | ~17 |
| `pasos.factura.titulo` | 1 | ~15 |
| `pasos.factura.descripcion` | 2 | ~17 |
| `pasos.inicio.titulo` | 1 | ~15 |
| `pasos.inicio.descripcion` | 2 | ~17 |
| `condiciones.moneda_e_impuestos` | 2 | ~49 |
| `inversion.descuento.motivo` | 2 | ~49 |
| `condiciones.plazo_de_pago` | 2 | ~49 |
| `condiciones.facturacion` | 2 | ~49 |
| `condiciones.uso_o_acceso` | 2 | ~49 |
| `anexo.generales` | 4 | ~35 |
| `anexo.entrega_o_acceso` | 3 | ~35 |
| `anexo.metodos_de_pago` | 3 | ~35 |
