# ADR-0020: Excel de validación en dos hojas y destino único (MEJ-06)

- **Estado:** Aceptado
- **Fecha:** 2026-12-18

## Contexto
El Excel del Paso 1 tenía 30 columnas en una sola hoja. Solo unas 7 eran decisiones del analista; el resto
(CUIT, punto de venta, letra, neto, IVA, ítems, QR, mail) ya quedaba en `lote_datos.json`. Además había
decisiones repetidas: `Tarjeta = SI` ya implicaba `Autorizar_Directo = SI`, el sector se cambiaba en `Sector`
y el nombre propuesto se ajustaba aparte, y los adjuntos se cargaban pegando rutas separadas por coma.

## Decisión
- Hoja **Revisar** (visible, 10 columnas) y hoja **Datos** (oculta), unidas por `Archivo_Original`; hoja
  **Listas** (oculta) con los sectores válidos para la lista desplegable. Lo editado en Revisar manda.
- `Destino` = SECTOR / DIRECTA / VISA reemplaza a `Tarjeta` + `Autorizar_Directo`.
- El Paso 2 arma el nombre (`procesador_core.nombre_base_factura()`) con proveedor, comprobante, sector, OC y
  fecha que quedaron en el Excel. `Nombre_Manual` (hoja Datos) lo reemplaza.
- Adjuntos: los PDF de `CARPETA_A\ADJUNTOS\<nombre del PDF sin .pdf>\` se fusionan solos y la carpeta pasa a
  `ADJUNTOS\_procesados` (no se borra nada). `Adjuntos_Extra` se mantiene por compatibilidad.
- `Enviar_Confirmacion` lo propone `config.PROVEEDORES_CONFIRMAR_RECEPCION` (CUIT -> razón social).
- `2_procesar_lote.leer_excel_validacion()` traduce el formato nuevo a los nombres de columna de siempre y
  sigue aceptando el Excel de una sola hoja.

## Alternativas consideradas
- Borrar las columnas informativas: se pierde la posibilidad de corregir un CUIT o un importe mal leído antes
  del Paso 2.
- Ocultar columnas dentro de la misma hoja: Excel las vuelve a mostrar fácil y los filtros se mezclan.

## Consecuencias
- El analista mira 10 columnas y empieza por las filas que piden atención.
- Si se corrige un dato fiscal, hay que mostrar la hoja Datos.
- Los tests que arman Excel a mano con el formato viejo siguen sirviendo como prueba de compatibilidad.
