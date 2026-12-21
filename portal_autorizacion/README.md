# Portal AyF · Autorización de facturas (piloto)

Web para que los gerentes autoricen, rechacen u observen las facturas de sus sectores con el PDF a la
vista, desde la PC o el celular, sin VPN. Cada acción queda registrada con quién, cuándo y por qué.
Diseño completo: documento "Portal de autorización de facturas: diseño funcional" y `docs/SDD.md` §13.

El portal **no reemplaza las carpetas**: cuando alguien autoriza, mueve el PDF a
`AUTORIZACION DE FACTURAS\<SECTOR>\AUTORIZADA`, igual que hoy a mano. Así los reportes y robots siguen igual.

| Estado | Carpeta |
|---|---|
| PENDIENTE | `<SECTOR>\` |
| AUTORIZADA | `<SECTOR>\AUTORIZADA\` |
| OBSERVADA | `<SECTOR>\A REVISION\` |
| RECHAZADA / ANULADA | `<SECTOR>\RECHAZADA\` |

Si alguien mueve un PDF a mano, el portal lo detecta (cada 3 minutos) y lo anota como "movida en carpeta".

## 1. Probarlo con datos de prueba (modo demo)
1. Doble clic en **`INICIAR_PORTAL.bat`** (en la raíz del repo). La primera vez instala lo necesario.
2. Abrí <http://127.0.0.1:8080> en Chrome.
3. Elegí con qué usuario de prueba entrar (Presidencia, cada gerencia, Compras, Finanzas o Pago a
   proveedores), o ingresá con su usuario (por ejemplo `gerencia.rrhh`) y la contraseña `prueba2026`.

La demo copia las facturas **reales** de la carpeta `ROBOTS\PRUEBA` (config `CARPETA_PDF_DEMO`) y lee sus
datos con el lector del núcleo (QR AFIP y texto). Las copias viven en `portal_autorizacion\datos\`: **no se
toca ninguna carpeta real**. Para rearmarla (por ejemplo después de agregar PDF a PRUEBA):
`INICIAR_PORTAL.bat --demo-nueva`.

### Probarlo sobre una copia de la carpeta real (modo copia)
1. Copiá la carpeta `AUTORIZACION DE FACTURAS` entera al Escritorio.
2. Doble clic en **`PROBAR_PORTAL_CON_COPIA.bat`** (raíz del repo). Para otra ubicación:
   `PROBAR_PORTAL_CON_COPIA.bat "D:\otra\AUTORIZACION DE FACTURAS"`.
3. Entrá con los mismos usuarios de prueba. Lo que hagas (autorizar, mandar a revisión, devoluciones)
   **mueve los PDF dentro de la copia**, nunca en la carpeta del servidor. La base de esta prueba va aparte,
   en `datos\copia\`; borrala para empezar de cero. La primera vez lee cada PDF y tarda unos minutos.

Si el mismo PDF está en dos carpetas (por ejemplo en AUTORIZADA y en A REVISION), el portal usa una sola
copia y lo avisa al arrancar y en **Auditoría > Revisar carpetas**.

## 2. Roles
| Rol | Quiénes | Ve | Puede |
|---|---|---|---|
| Autorizante de todos los sectores | Presidencia | Todo | Autorizar, rechazar o mandar a revisión cualquier factura |
| Autorizante de su sector | Gerencias de AyF (ADM), RRHH, Operaciones (también INTERNET), Atención al Cliente (CALL), Redes y Soporte, Programación | Su sector y GENERAL | Autorizar (también varias juntas), rechazar o mandar a revisión con motivo, pasar a revisión una ya autorizada, deshacer lo propio dentro de 24 h. Las de GENERAL las puede autorizar cualquier gerencia (config `SECTORES_COMPARTIDOS`) |
| AyF / Compras | Finanzas (Nicolás), Pago a proveedores (Ezequiel) | Todo | Ven arriba de la bandeja las facturas en revisión (con el motivo y el botón **Dar devolución**) y las rechazadas. Dan la devolución (vuelve a pendiente del sector), reasignan de sector, anulan rechazadas, pasan a revisión una autorizada y autorizan: queda marcado "Autorizada por AyF en nombre del sector" |
| Administrador | Compras (Gabriela) | Todo | Lo mismo que AyF, más usuarios, contraseñas y auditoría |
| Consulta (por sector) | (sin uso por ahora) | Sus sectores | Ver, abrir el PDF y comentar |

Para cargar a todos de una vez: **Usuarios > Bajar plantilla**, completar el mail de cada uno y subirla.

**Ingreso con usuario y contraseña.** En **Usuarios** se le pone a cada uno un usuario (por ejemplo
`gerencia.rrhh`) y con **Dar contraseña** el portal genera una contraseña temporal que se muestra una sola vez:
se la pasás por un medio privado y al primer ingreso tiene que elegir una propia (10 caracteres o más).
Si alguien la olvida, **Nueva contraseña**. Cada uno la cambia cuando quiere desde **Contraseña**, arriba.

## 3. Pasarlo a real
Todo es gratis. Se hace una sola vez.

**a) Primer administrador**
Poné tu mail en `ADMINS_INICIALES` (paso c) y en una consola, dentro de
`portal_autorizacion`, corré `..\.venv\Scripts\python.exe app.py --clave tu.mail@ejemplo.com`: muestra tu
contraseña temporal. Entrá, cambiala y cargá al resto en **Usuarios**. (El ingreso con Google sigue disponible
si algún día se configura `GOOGLE_CLIENT_ID`, pero no hace falta.)

**b) Dirección pública con Tailscale Funnel** (sin abrir puertos ni usar VPN)
1. Instalá Tailscale en la PC del portal (<https://tailscale.com/download>) e iniciá sesión.
2. En una consola: `tailscale funnel --bg 8080`. La primera vez te da un link para habilitar Funnel y HTTPS.
3. `tailscale funnel status` muestra la dirección `https://….ts.net`. Esa es la que usan los gerentes.
   Los gerentes **no** instalan Tailscale ni necesitan cuenta: entran desde el navegador.

**c) Configuración**
Copiá `config_portal_local.example.py` como `config_portal_local.py` y completá: `MODO = "real"`,
`URL_PUBLICA` y tu mail en `ADMINS_INICIALES`.
En modo real la carpeta sale de `Proyecto_facturas_v2/config.py` (`CARPETA_AUTORIZACION`).
Reiniciá el portal, entrá con tu usuario y cargá a los gerentes en **Usuarios**.

> Mientras corra en una PC, el portal funciona solo con esa PC prendida y conectada a la red o a la VPN.
> Para migrarlo al servidor: copiar la carpeta `portal_autorizacion` (con `datos\`), instalar Python y
> Tailscale y darle a la máquina el mismo nombre en Tailscale, así la dirección no cambia.

## 4. Evaluación de precios por proveedor
**Evaluación de precios por proveedor** en el menú. Usa solo las facturas que el usuario ve en
**Ver todas mis facturas** (las del portal, de sus sectores); del registro del núcleo
(`registro_facturas.json`, solo lectura) toma únicamente los ítems de esas mismas facturas.

- **Por concepto**: agrupa las facturas del proveedor por lo que facturan (la descripción del primer ítem
  que leyó el núcleo), así el alquiler se compara con el alquiler anterior y el mantenimiento con el
  mantenimiento. Si no se leyó ningún ítem, la factura queda en "Sin detalle leído".
- **Mes de recepción**: el mes entre paréntesis del nombre del archivo, por ejemplo `(NOVIEMBRE)`.
- **Período del servicio**: se lee del PDF una sola vez, al entrar la factura. Primero el "Período Facturado
  Desde / Hasta" de la factura electrónica de ARCA; si no está, un texto como "PERIODO 08/2026" o "mes de
  agosto 2026". Cuando no incluye el mes de recepción, la factura lleva la marca **de otro mes**.
- **Precio unitario por ítem** y **neto facturado por mes**, como antes. Se descarga para Excel.

El concepto y el período también se ven en la ficha y en las listas, y se puede buscar por concepto.

En la demo, además de las copias de PRUEBA, se copian (solo lectura) las facturas del registro real cuyo PDF
se encuentra en la carpeta real de autorización, con el estado que tienen ahí. Si la carpeta no está a mano,
la demo queda solo con PRUEBA.

## 5. Seguridad
- Escucha solo en `127.0.0.1`: desde la red local no se entra; desde afuera solo por la dirección de Funnel.
- Solo entran los usuarios cargados y activos, con su contraseña. Las contraseñas no se guardan: se guarda
  una huella scrypt con sal. Cinco intentos fallidos bloquean la cuenta 15 minutos. La contraseña que da el
  administrador es temporal y se cambia al primer ingreso. Como el portal es accesible desde internet, cada
  persona debe usar una contraseña que no use en otro sitio.
- Sesión de 8 horas como máximo, se cierra a los 30 minutos sin uso.
- Los PDF se entregan uno por uno y solo a quien tiene permiso sobre ese sector.
- El historial no se puede modificar ni borrar desde la web (lo impide la base).
- Formularios protegidos contra envíos de otros sitios (token CSRF).

## 6. Pendiente para después del piloto
Avisos por mail al sector, delegación por vacaciones, panel de pedidos pendientes del ERP (fase 2).

## Tests
`.venv\Scripts\python.exe -m unittest discover -s portal_autorizacion\tests -t portal_autorizacion`
