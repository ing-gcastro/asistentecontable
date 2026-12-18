# ADR-0014: Tratamiento de facturas pagadas con tarjeta VISA

- **Estado:** Aceptado
- **Fecha:** 2026-11-13

## Contexto
Las facturas que se abonan con tarjeta corporativa VISA no requieren el circuito de autorización tradicional de compras/sectores (ya fueron pagadas con la tarjeta) y forman parte del proceso de conciliación bancaria mensual de resúmenes de tarjetas en `\Contabilidad\RESUMENES VISA\<AÑO>\<MES>`.
Se requería que en el Paso 3 (procesamiento de lote):
1. Las facturas con Visa reciban autorización directa de forma automática.
2. Su nombre de archivo lleve delante el importe total facturado (ej: `$176428 (VISA CORPO) ...`).
3. Se archiven en la subcarpeta del mes correspondiente según su fecha de emisión dentro de `\Contabilidad\RESUMENES VISA\<AÑO>\` además de las carpetas estándar de Compras y Autorización.

## Decisión
- **Paso 1 (`1_preparar_lote.py`):** Cuando se detecta tarjeta VISA (`es_tarjeta`), se sugiere `Autorizar_Directo = "SI"` y se incluye el prefijo del monto `$TOTAL` en el `Nombre_Propuesto`.
- **Paso 3 (`2_procesar_lote.py`):** Si `Tarjeta = SI` o el nombre propuesto contiene `(VISA CORPO)`:
  1. Se fuerza `es_autorizada_directo = True` (`AUTORIZADA`).
  2. Si el nombre no cuenta aún con el prefijo del monto total, se formatea y se antepone `$MONTO` (ej. `$176428` o `$167786.2`).
  3. **Ruteo de almacenamiento:** Las facturas Visa **no** se guardan en `AUTORIZACION DE FACTURAS`. Se copian a `CARPETA_COMPRAS` y se mueven/guardan en `CARPETA_FACTURAS_VISA` (`\\10.10.10.210\AyF_Trabajoadistancia\Contabilidad\RESUMENES VISA\2026\facturas visa`).
- **Rutas centralizadas (`config.py`):**
  - `CARPETA_RESUMENES_VISA`: `\\10.10.10.210\AyF_Trabajoadistancia\Contabilidad\RESUMENES VISA`
  - `CARPETA_FACTURAS_VISA`: `\\10.10.10.210\AyF_Trabajoadistancia\Contabilidad\RESUMENES VISA\2026\facturas visa`
- **Núcleo (`procesador_core.py`):** Se implementó `formatear_monto_prefijo(monto)` para estandarizar el prefijo de monto.

## Alternativas consideradas
- Guardar en subcarpetas mensuales de `RESUMENES VISA`: Descartado por el usuario; se centralizan todas en `\2026\facturas visa`.
- Guardar también en `AUTORIZACION DE FACTURAS`: Descartado por el usuario ya que no requieren autorización por sector.

## Consecuencias
- Flujo automatizado sin intervención manual para facturas Visa.
- Integración directa entre el procesamiento de compras y la conciliación mensual de tarjetas.

## Actualización 2026-12-18 (BUG-13)
El Paso 1 ya no marca `Tarjeta = SI` porque el PDF diga "visa" o "tarjeta" en cualquier parte (un pie con medios de pago hacía saltear la autorización del sector). Decisión de Gabriela: solo con señal fuerte.
- **SI:** el nombre del archivo indica VISA, o el proveedor tiene 2 o más facturas registradas y al menos el 80 % fueron VISA (`1_preparar_lote.evaluar_tarjeta`, `reporter.proveedores_con_tarjeta`).
- **NO con aviso:** el proveedor se pagó con tarjeta alguna vez, o el PDF menciona VISA. La celda *Tarjeta* y el *Motivo* quedan resaltados para revisar.
- **NO siempre:** proveedores de `config.PROVEEDORES_SIN_TARJETA` (por CUIT o razón social), aunque el PDF o el nombre del archivo digan VISA. El Paso 2 también quita la marca si alguien pone `Tarjeta = SI`. Primer caso: CPS COMUNICACIONES S.A. (CUIT 30696850972), que se paga por transferencia (Gabriela, 18/12/2026; BUG-21).
