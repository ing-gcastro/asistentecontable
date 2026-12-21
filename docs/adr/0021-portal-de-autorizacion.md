# ADR-0021: Portal web de autorización de facturas (piloto)

- **Estado:** Aceptado
- **Fecha:** 2026-12-18

## Contexto
Los gerentes autorizan moviendo el PDF a `AUTORIZACION DE FACTURAS\<SECTOR>\AUTORIZADA`: no es cómodo, no
queda quién lo hizo y no hay forma de rechazar con motivo. La empresa no tiene Microsoft 365, no hay
presupuesto, y los gerentes tienen que poder autorizar desde el celular sin VPN. Los PDF tienen que
quedarse en el servidor (SDD v4 §6, "Red y firewall").

## Decisión
- Nueva carpeta `portal_autorizacion/` (FastAPI + SQLite + plantillas HTML, sin build) y `INICIAR_PORTAL.bat`.
- Roles (Gabriela, 18/12/2026): Presidencia autoriza todos los sectores (permiso `*`); cada gerencia autoriza
  su sector y los de `SECTORES_COMPARTIDOS` (GENERAL); AyF / Compras (Gabriela como administradora, Nicolás y
  Ezequiel) ve todo, reasigna de sector y puede autorizar, marcado "Autorizada por AyF en nombre del sector",
  porque a veces el pedido de avanzar llega por otro medio. Consulta por sector ve y comenta, no autoriza.
- Reporte de evolución de precios por proveedor (precio unitario por ítem y neto por mes) a partir de
  `registro_facturas.json` (solo lectura) y las facturas del portal.
- La demo usa copias de las facturas reales de `ROBOTS\PRUEBA` y las lee con el lector del núcleo.
- Estados PENDIENTE, AUTORIZADA, OBSERVADA, RECHAZADA y ANULADA. La carpeta sigue siendo el espejo del estado
  (`AUTORIZADA`, `A REVISION`, nueva `RECHAZADA`), así los reportes y robots no cambian. Un PDF movido a mano
  se detecta por sondeo y queda como "movida en carpeta".
- Una rechazada vuelve a Compras con el motivo; Compras la reasigna o la anula (Gabriela, 18/12/2026).
- Una autorizada se puede pasar a revisión (`A REVISION`) con motivo, por el autorizante del sector o AyF.
  AyF (Compras, Finanzas y Pago a proveedores) ve arriba de su bandeja las facturas en revisión, con el motivo, y
  las rechazadas; la devolución de Compras vuelve la factura a pendiente del sector (Gabriela, 18/12/2026).
- Modo `copia` (`PROBAR_PORTAL_CON_COPIA.bat`): el portal trabaja sobre una copia de la carpeta de autorización,
  con usuarios de prueba y base aparte, para ensayar con las facturas reales sin tocar el servidor.
- Sin tope de monto ni doble firma en la primera versión (Gabriela, 18/12/2026).
- Ingreso con usuario y contraseña (Gabriela, 18/12/2026, reemplaza al ingreso con Google como camino
  principal; Google queda opcional). Huella scrypt con sal de la biblioteca estándar, bloqueo de 15 minutos tras
  5 intentos fallidos, contraseña temporal generada por el administrador que se cambia al primer ingreso.
- Publicación sin costo y sin abrir puertos con Tailscale Funnel; el portal escucha solo en 127.0.0.1.
  Piloto en la PC de Gabriela; luego se migra al servidor (Gabriela, 18/12/2026).
- Historial de acciones que la base no deja modificar ni borrar (triggers).
- Arranca en modo demo, con datos de prueba en `portal_autorizacion\datos\`; `MODO = "real"` en
  `config_portal_local.py` usa `config.CARPETA_AUTORIZACION`.

## Alternativas consideradas
- Microsoft 365 / Entra ID: la empresa no lo tiene.
- Cloudflare Tunnel + Access: gratis hasta 50 usuarios pero necesita un dominio administrado en Cloudflare;
  queda como opción si se usa un subdominio de la empresa.
- Todo en Google Drive / Apps Script: obliga a subir las facturas a la nube.
- Solo red interna con VPN: los gerentes no podrían autorizar desde el celular.
- Solo Google: evita guardar contraseñas, pero a pedido de AyF se prefirió usuario y contraseña propios del
  portal, sin depender de las cuentas personales de Gmail.

## Consecuencias
- Mientras corra en una PC, el portal depende de que esté prendida y conectada a la red o a la VPN.
- Funnel tiene límites de tráfico sin cifras publicadas: medirlo en el piloto.
- Cuando el portal sea el único camino, quitar a los gerentes la escritura en `AUTORIZACION DE FACTURAS`.
- Pendiente: avisos por mail (SDD §8), delegación por vacaciones, pedidos pendientes del ERP (fase 2).
