# CHANGELOG

## [Unreleased]

### Corregido
- **BUG-06** El año 2026 estaba fijo: desde el 01/01/2027 las facturas VISA se iban a archivar en la carpeta de 2026 y las facturas pagadas en `Facturas a pagar\2027` no se indexaban (etapa contable y duplicados). Ahora la carpeta VISA sale del año de la fecha de emisión (`config.CARPETA_FACTURAS_VISA` lleva `{anio}`, `procesador_core.carpeta_facturas_visa()`), y `CARPETAS_ETAPAS` y `tesoreria_pagos/indexar_legajos_pago.py` recorren todos los años desde 2026 hasta el actual. Tests `test_bug06_*`.
- **BUG-07** Prefijo VISA duplicado en el nombre (`$monto (VISA CORPO) $monto (VISA CORPO) …`) cuando el nombre venía del Paso 1, y `Tarjeta = NO` no quitaba la marca. Los prefijos se separan y se rearman en un orden único (`2_procesar_lote.separar_prefijos()`). Test `test_bug07_*`.
- **BUG-08** La OC se detectaba dentro de otras palabras ("Doc: 20123456" -> OC 201234, "Proc 2024" -> OC 2024) y el PDF de la OC se buscaba por "contiene" (OC 210 adjuntaba "21029 ERICNET.pdf"): se fusionaba una OC equivocada en la factura. Ahora `rx_oc` exige OC / O.C. / Orden de Compra como palabra, y `oc_manager.buscar_pdf_oc()` busca el número completo; si hay varios PDF posibles no adjunta ninguno y avisa. Test `test_bug08_*`.
- **BUG-09** Si el Reporte Maestro existía pero no se podía leer (abierto, a medio escribir, sin `lxml`), se reescribía sin el histórico. Ahora no se toca y se avisa; además cada escritura deja `<reporte>.html.bak` con la versión anterior. Test `test_bug09_*`.
- **BUG-10** Falsos duplicados: la clave era razón social + número y la razón social se comparaba con "contiene" (una NC chocaba con la FC del mismo número; "IBM" con "IBM ARGENTINA SA"; 0002-00000150 con 0005-00000150). Ahora se usa CUIT + tipo + letra + punto de venta + número y la huella SHA-256 del PDF; los casos dudosos van a REVISION con el origen en *Motivo* en vez de RECHAZAR. Nuevas columnas `Punto_Venta` y `Letra` en el Excel del Paso 1; el Reporte Maestro ya no junta FC y NC con el mismo número. ADR-0018. Tests `test_bug10_*`.
- **BUG-11** Si fallaba el archivado en el Paso 2 quedaba la copia en \Compras y el original en la Carpeta A (al reintentar aparecía un "(1)" duplicado). Ahora se deshace lo copiado. Test `test_bug11_*`.
- **BUG-12** El Paso 2 no registraba el consumo de las OC (solo lo hacía el modo interactivo): una OC de tipo Bien podía vincularse a varias facturas. Test `test_bug12_*`.
- **BUG-13** Una factura que mencionaba "VISA" o "tarjeta" en cualquier parte del PDF salía con `Tarjeta = SI` y `Autorizar_Directo = SI` y salteaba la autorización del sector. Ahora solo con señal fuerte (nombre del archivo, o proveedor pagado con tarjeta en al menos el 80 % de sus facturas); las pistas débiles quedan resaltadas en el Excel para revisar. ADR-0014 actualizado. Test `test_bug13_*`.
- **BUG-14** El proveedor se buscaba por razón social con "contiene" y ganaba el primero ("SA" o "X" se asignaban a TELMEX ARGENTINA SA, con su sector y su marca de lista negra; "ARGENTINA SA" a VISMA). Ahora: mismo nombre normalizado, o una única coincidencia parcial de 6+ letras. Test `test_bug14_*`.
- **BUG-15** Cualquier número de 14 dígitos que empezara con 6, 7 u 8 contaba como CAE. Ahora solo si el documento menciona el CAE o dice "Comprobante Autorizado". Test `test_bug15_*`.
- **BUG-16** Un mail que fallaba al descargarse podía no reintentarse nunca (la búsqueda arrancaba en el último mail procesado). Ahora repasa 7 días antes (`auto_downloader.DIAS_REPASO`). Test `test_bug16_*`.
- **BUG-17** Procesos simultáneos sin bloqueo (descarga programada + menú; monitor + Paso 2 + tarea de reportes). Nuevo `estado.bloqueo()`: la descarga y la regeneración se omiten si ya hay una en curso, y el Paso 2 espera hasta 5 min. El bloqueo de reportes (`.reportes.lock`) vive junto al Reporte Maestro, así vale entre PCs. Test `test_bug17_*`.
- **BUG-18** El Paso 1 no usaba los CUIT del QR: una factura emitida a otro receptor, o con un CUIT emisor que no está en el maestro aunque el nombre coincida con otro proveedor, salía como APROBAR. Ahora va a REVISION con el motivo (`1_preparar_lote.controles_fiscales()`, `CUITS_PROPIOS`). Test `test_bug18_*`.
- **BUG-19** Conciliación VISA: los importes negativos (`-1.234,56`, `1.234,56-`, `(1.234,56)`) perdían el signo, "1.234" se leía como 1,234, una factura en USD podía conciliar con un movimiento en pesos del mismo número y un alias corto coincidía dentro de otra palabra. Tests `test_bug19_*`.
- **BUG-20** Cada regeneración de reportes recorría `Facturas a pagar` completa aunque el índice tuviera menos de `CACHE_PAGADAS_TTL_HORAS`, y el monitor de \Compras rearmaba también el reporte de OC (que no depende de \Compras). Ahora se respeta el TTL y el monitor llama `generar_todos_los_reportes(incluir_oc=False)`.
- **BUG-21** CPS COMUNICACIONES S.A. salía como VISA CORPO (su factura menciona VISA y se archivaron 6 así en noviembre), pero se paga por transferencia. Nueva lista `config.PROVEEDORES_SIN_TARJETA`: esos proveedores quedan siempre con `Tarjeta = NO` en el Paso 1 y el Paso 2 les quita la marca aunque se ponga `SI` a mano. ADR-0014 actualizado. Test `test_bug21_*`.
- **BUG-22** En facturas con columnas en pesos y en dólares (CPS COMUNICACIONES) el total salía en USD (3.627,29 en vez de 5.658.576,30) o vacío, el neto tomaba el IVA en USD y las percepciones sumaban los porcentajes ("IIBB (3.00%)"). Ahora manda el importe en letras ("Son PESOS ... con 30/100", `procesador_core.total_en_letras()`), el neto y el IVA se buscan como par que cierra con el total, y el total del QR en otra moneda se pasa a pesos con la cotización (`total_qr_en_pesos()`). Sin cambios en el resto de las facturas de PRUEBA salvo totales y netos que antes no se leían. Test `test_bug22_*`.
- **BUG-23** Reporte de Legajos de Pago: las retenciones salían unas mil veces más chicas (el PDF trae `50,647.00` y se leía como `50,647`; ej. ERICNET liq. 66591: $160.297 figuraba como 160,30). Ahora `importe_a_float()` acepta los dos formatos, el total sale en el mismo formato que Bruto y Neto, y se guarda el detalle por impuesto (`Retenciones detalle`: Ganancias, IVA, IIBB, SUSS, Otros), que el HTML muestra debajo del total. Las liquidaciones ya indexadas se releen una sola vez en la próxima corrida. Tests `test_bug23_*`.
- Faltaba `pdfplumber` en `requirements.txt` (lo usa `conciliacion_visa.py`): en una instalación limpia fallaban los tests y la opción 7 del menú.

### Agregado
- **Portal de autorización de facturas (piloto)** (`portal_autorizacion/`, `INICIAR_PORTAL.bat`): web para autorizar, rechazar u observar con el PDF a la vista desde la PC o el celular, con ingreso por Gmail, permisos por sector (autorizante o consulta), Compras que responde, reasigna o anula, y un historial que no se puede borrar. Sigue moviendo los PDF a las mismas carpetas (`AUTORIZADA`, `A REVISION` y la nueva `RECHAZADA`) y detecta los movimientos a mano. Presidencia autoriza todo, cada gerencia su sector y GENERAL, y AyF puede autorizar dejando la marca. Carga de usuarios por planilla CSV y reporte de evolución de precios por proveedor. Arranca en modo demo con copias de las facturas de `ROBOTS\PRUEBA`. ADR-0021. Tests `portal_autorizacion/tests`.
- **Portal: evaluación de precios por proveedor y conceptos**: el menú dice "Ver todas mis facturas" y "Evaluación de precios por proveedor". El reporte usa solo las facturas del portal que el usuario ve (antes sumaba facturas del registro que no estaban en el portal) y compara cada concepto consigo mismo (alquiler con alquiler, mantenimiento con mantenimiento). Cada factura muestra su concepto (primer ítem leído), su mes de recepción (el mes entre paréntesis del nombre) y el período del servicio leído del PDF ("Período Facturado Desde / Hasta" de ARCA o un texto como "PERIODO 08/2026"), con la marca "de otro mes" cuando no coinciden; se puede buscar por concepto. La demo copia también, solo lectura, las facturas ya procesadas que encuentra en la carpeta real. Tests `TestConcepto`, `TestHistorialDemo`. Requiere `pymupdf` (el mismo del núcleo); sin él el período queda vacío.
- **Portal: usuario y contraseña, revisión y devoluciones** (ADR-0021 actualizado): ingreso con usuario y contraseña (huella scrypt, bloqueo tras 5 intentos, contraseña temporal que da el administrador y se cambia al primer ingreso; `python app.py --clave <usuario>` para el primer administrador). Una autorizada se puede pasar a revisión con motivo. Compras, Finanzas y Pago a proveedores ven arriba de la bandeja las facturas en revisión (con el motivo y **Dar devolución**) y las rechazadas; en pantalla OBSERVADA se muestra como "En revisión". Nuevo modo copia (`PROBAR_PORTAL_CON_COPIA.bat`) para probar sobre una copia de `AUTORIZACION DE FACTURAS`. Un PDF repetido en dos carpetas ya no salta de estado en cada revisión: se usa una copia y se avisa. Usuarios de prueba renombrados (Compras, Finanzas, Pago a proveedores).
- **Control mensual de proveedores de Bejerman** (`ejecutar_control_proveedores.bat`, `control_proveedores/`): lee el maestro de proveedores por SQL de solo lectura o, si no hay acceso, desde el Excel exportado; lo cruza con ARCA, AGIP y ARBA (CUIT inválido o repetido, no figura en ARCA, IVA, Ganancias e IIBB mal cargados), deja un Excel y avisa por mail solo las observaciones nuevas (`CONTROL_PROV_MODO = "enviar"`, por Outlook a compras@antina.com.ar). ADR-0019. Tests `test_control_proveedores`.
- **MEJ-06 Excel de validación más corto** (`1_preparar_lote.py`, `2_procesar_lote.py`, `procesador_core.py`, `reporter.py`, `config.py`): de 30 columnas a una hoja **Revisar** de 10 (Ver PDF, Acción, Alerta, Proveedor, Comprobante, Total, Sector, OC, Destino, Archivo) y una hoja **Datos** oculta con lo fiscal. Filas ordenadas REVISION → RECHAZAR → APROBAR con color por acción, lista desplegable de Sector, `Destino` (SECTOR / DIRECTA / VISA) en lugar de `Tarjeta` + `Autorizar_Directo`, nombre de archivo armado por el Paso 2 (`Nombre_Manual` para forzar otro), PDF extra desde `ADJUNTOS\<factura>\` en vez de escribir rutas, `Enviar_Confirmacion` propuesta por `config.PROVEEDORES_CONFIRMAR_RECEPCION` y `Subtotal` guardado en `lote_datos.json`. El Paso 2 sigue leyendo el formato anterior. ADR-0020. Tests `TestValidacionExcel`.
- **Indexación liviana de facturas pagadas/archivadas en historial y Reporte Maestro** (`reporter.py`, `1_preparar_lote.py`, `procesador_core.py`, `config.py`):
  - `sincronizar_cache_pagadas()` indexa por nombre de archivo (sin abrir los PDFs) las facturas archivadas en `CARPETAS_ETAPAS` (`PAGADA`, `PARA PAGAR`, `CONTABILIZADA`) en `cache_pagadas.json` con TTL configurable (`CACHE_PAGADAS_TTL_HORAS = 6`).
  - `obtener_facturas_procesadas()` incorpora el historial del `Reporte_Maestro.html`, `registro_facturas.json` y `cache_pagadas.json`, con normalización tolerante a puntos y espacios dobles (`es_factura_duplicada()`), evitando que facturas abonadas meses atrás entren como `NUEVA`.
  - `generar_reporte_html()` registra las facturas pagadas/archivadas faltantes en `Reporte_Maestro.html` y omite abrir PDFs que ya están en etapa `PAGADA` al completar importes/fechas.
- **Recopilación de mails de proveedores y confirmación opcional de recepción** (`1_preparar_lote.py`, `2_procesar_lote.py`, `estado.py`, `notificador_proveedores.py`, `config.py`):
  - Nuevas columnas al final de `Validacion_Lote.xlsx`: `Mail_Remitente` (completada desde Outlook o editable) y `Enviar_Confirmacion` (desplegable `NO`/`SI`, por defecto `NO`).
  - Persistencia de mails por proveedor en `mails_proveedores.json` y exportación automática a `mails_proveedores_recopilados.xlsx` en Paso 2 (además de guardarse en `registro_facturas.json`).
  - Módulo `notificador_proveedores.py` para generar la confirmación al proveedor cuando `Enviar_Confirmacion = SI`, controlado por `CONFIRMACION_PROVEEDOR_MODO` en `config.py` (`"borrador"` por defecto).
- **Integración de Reporte OC Antina en la regeneración de reportes** (`reporter.py` y `MENU.bat`):
  - La opción **4** de `MENU.bat` ("Regenerar todos los reportes") ahora actualiza automáticamente también el reporte de órdenes de compra `\\10.10.10.210\Compras\OC TELCOM\Reporte_OC_Antina.html` mediante `compras_oc/procesar_oc_telcom.py`.
  - Ruta centralizada `REPORTE_OC_ANTINA_HTML` agregada en `config.py`.
  - Soporte para ejecución selectiva con `--sin-oc` y `--detallado` en `reporter.py`.
- **Tratamiento automático de facturas VISA en Procesamiento de Lote** (ADR-0014):
  - Autorización directa forzada (`AUTORIZADA`) en Paso 2/3 para facturas con `Tarjeta = SI` o `(VISA CORPO)`.
  - Anteposición automática del monto facturado en el nombre del archivo (`$TOTAL (VISA CORPO) ...`).
  - Ruteo específico: se archivan en `\Compras` y directamente en `\Contabilidad\RESUMENES VISA\2026\facturas visa`, sin ingresar a `AUTORIZACION DE FACTURAS`.
- **Conciliación bancaria mensual VISA** (`conciliacion_visa.py` y `CONCILIAR_VISA.bat`):
  - Extracción y normalización de movimientos desde resúmenes bancarios en PDF (Santander Río y Banco Galicia).
  - Extracción automática de comprobantes de facturas en PDF (número de comprobante y monto total).
  - Motor de conciliación automática (matcheo por importe exacto y proveedor).
  - Generación de Excel mensual editable con fórmulas activas en `Diferencia`, solapas por banco (`Santander Rio`, `Galicia`) y solapa de `Facturas sin resumen`.
  - Integración en `MENU.bat` (opción 7) y ruta centralizada `CARPETA_RESUMENES_VISA` en `config.py`.
  - Pruebas unitarias en `test_conciliacion_visa.py`.

## [3.0.0] — 2026-10-26

### Corregido
- **BUG-01** El mes del nombre del archivo sale de la fecha de emisión de la factura (antes: mes actual).
- **BUG-02** Los recibos ("Documento no válido como factura", Keops, QR de recibo) se rechazan siempre; el remitente confiable solo relaja la exigencia del CAE.
- **BUG-03/MEJ-03** Las aprobadas van directo a `\Compras` (antes `\Compras\fc a subir`).
- **BUG-04** El reporte muestra la fecha de emisión real (`Fecha Emisión`) y aparte la `Fecha Carga`.
- **BUG-05** Eliminado `update_reporter.py` (editaba `reporter.py` en tiempo de ejecución).
- La detección de duplicados contra el historial no funcionaba (`47336` vs `47336.0`) — ADR-0007.
- Faltaba `lxml` en las dependencias (historial vacío en instalaciones limpias).
- Los Pasos 1/2 ya no cierran todos los Excel con `taskkill`; `excel_a_pdf` no cierra el Excel del usuario.
- Downloader: se perdían PDFs extra de Redguard/Aqualine y adjuntos con el mismo nombre; los errores ya no se ocultan.
- El remitente del mail llega al Paso 1 (lista blanca operativa en el flujo por lotes).
- NC con "CRÉDITO" acentuado, extracción de razón social, CUIT con dígito verificador, sector editado en el nombre.
- HTML con escape; JSON de estado con escritura atómica; búsqueda de OC sin regex.

### Agregado
- **MEJ-01** Lectura del QR AFIP (`qr_afip.py`, zxing-cpp).
- **MEJ-02** `Reporte_Detallado.html`: neto, IVA 21/10,5/27, otros impuestos, total, ítems y evolución de precios por proveedor.
- **MEJ-04** El reporte y el monitor consideran solo los PDF sueltos de `\Compras`.
- **MEJ-05** `monitor_compras.py` (sondeo apto para rutas de red).
- Aviso por mail a cada sector (`notificador_sectores.py`), conectado pero desactivado hasta definir el SDD §8.
- `MENU.bat`, `INSTALAR.bat`, `VERIFICAR.bat`, lanzador `scripts\_python.bat`, `.venv`.
- Log de auditoría mensual de Pasos 1 y 2 en `logs\`.
- Tests automáticos (28) y CI en GitHub Actions.
- Documentación: SDD, 13 ADR, RUNBOOK, estado del QA, AGENTS.md, skills y workflows.

### Cambiado
- Repo organizado por dominio: `compras_oc/`, `tesoreria_pagos/`, `datos_maestros/`, `flota_seguros/` (ADR-0002).
- Rutas sin usuario hardcodeado; overrides por PC en `config_local.py`.
- Estado de ejecución y datos generados fuera de git (ADR-0010).
- `REPORTE DE AUTORIZACION/indexar_pdfs.py` y `monitor.py` reemplazados por `reporter.py` / `monitor_compras.py`.
