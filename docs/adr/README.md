# ADR — Registro de decisiones de arquitectura

Formato: Contexto · Decisión · Alternativas · Consecuencias. Para agregar uno: copiar `plantilla.md`, numerar el siguiente y sumarlo a esta tabla.

| ADR | Decisión | Estado |
|---|---|---|
| [0001](0001-registrar-decisiones-con-adr.md) | Registrar decisiones de arquitectura con ADR | Aceptado |
| [0002](0002-monorepo-por-dominios.md) | Monorepo con carpetas por dominio (y no 3 repos) | Aceptado |
| [0003](0003-destino-compras-y-pdf-sueltos.md) | Destino directo a \Compras y reporte solo con PDF sueltos (MEJ-03/04) | Aceptado |
| [0004](0004-qr-afip-local.md) | QR AFIP local como fuente primaria de datos (MEJ-01) | Aceptado |
| [0005](0005-reglas-de-rechazo.md) | Rechazo duro vs. blando; el remitente confiable solo relaja el CAE (BUG-02) | Aceptado |
| [0006](0006-registro-local-de-facturas.md) | Registro local de datos por factura + caché de lecturas (BUG-04, MEJ-02) | Aceptado |
| [0007](0007-lectura-robusta-del-historial.md) | Lectura robusta del historial HTML (duplicados que no se detectaban) | Aceptado |
| [0008](0008-monitor-por-sondeo.md) | Monitor de \Compras por sondeo propio (MEJ-05) | Aceptado |
| [0009](0009-notificacion-a-sectores.md) | Notificación por mail a sectores: conectada pero desactivada | Aceptado |
| [0010](0010-estado-fuera-de-git.md) | Estado de ejecución fuera de git y escritura atómica | Aceptado |
| [0011](0011-lanzador-unico-de-python.md) | Lanzador único de Python y .venv con paquetes del sistema | Aceptado |
| [0012](0012-no-cerrar-excel-a-la-fuerza.md) | No cerrar Excel a la fuerza | Aceptado |
| [0013](0013-entrega-con-script-de-aplicacion.md) | Entrega de la actualización con un script de aplicación | Aceptado |
| [0014](0014-tratamiento-facturas-visa.md) | Tratamiento de facturas VISA | Aceptado |
| [0018](0018-clave-canonica-de-duplicados.md) | Clave canónica de duplicados y huella del PDF (BUG-10) | Aceptado |
| [0019](0019-control-mensual-de-proveedores.md) | Control mensual del maestro de proveedores de Bejerman | Aceptado |
| [0020](0020-excel-de-validacion-en-dos-hojas.md) | Excel de validación en dos hojas y destino único (MEJ-06) | Aceptado |
| [0021](0021-portal-de-autorizacion.md) | Portal web de autorización de facturas (piloto): Google + Tailscale Funnel | Aceptado |
