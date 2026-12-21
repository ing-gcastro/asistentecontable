"""Ajustes del Portal de autorización de facturas.

Los valores de acá son los de fábrica. Para cambiarlos en una PC sin tocar el repo,
crear `config_portal_local.py` en esta misma carpeta (no se versiona) con solo las
variables a cambiar, por ejemplo:

    MODO = "real"
    URL_PUBLICA = "https://portal-ayf.tu-tailnet.ts.net"
    GOOGLE_CLIENT_ID = "....apps.googleusercontent.com"
    GOOGLE_CLIENT_SECRET = "..."
    ADMINS_INICIALES = ["tu.cuenta@gmail.com"]

Ver README.md de esta carpeta.
"""
import os
import sys
from dataclasses import dataclass, field

BASE_PORTAL = os.path.dirname(os.path.abspath(__file__))
RAIZ_REPO = os.path.dirname(BASE_PORTAL)

# "demo":  usa carpetas y usuarios de prueba (datos\demo_autorizacion).
# "copia": usa una COPIA de la carpeta de autorización (CARPETA_COPIA) con los usuarios de prueba:
#          el portal mueve los PDF dentro de esa copia, nunca en la carpeta real.
# "real":  usa config.CARPETA_AUTORIZACION del núcleo y los usuarios cargados.
# La variable de entorno PORTAL_MODO pisa este valor (la usa PROBAR_PORTAL_CON_COPIA.bat).
MODO = "demo"

# Modo copia: la copia de AUTORIZACION DE FACTURAS (la variable de entorno PORTAL_CARPETA_COPIA la pisa).
CARPETA_COPIA = os.path.join(os.path.expanduser("~"), "Desktop", "AUTORIZACION DE FACTURAS")

# Carpeta de datos del portal (base SQLite, clave de sesión, demo). No se versiona.
CARPETA_DATOS = os.path.join(BASE_PORTAL, "datos")

# Modo demo: carpeta con PDF reales de prueba que se copian a la demo (la carpeta PRUEBA de ROBOTS).
# Si no existe, la demo genera PDF de ejemplo.
CARPETA_PDF_DEMO = os.path.join(os.path.dirname(RAIZ_REPO), "PRUEBA")

# Dónde escucha el portal. 127.0.0.1 = solo esta PC; Tailscale Funnel lo publica hacia afuera.
HOST = "127.0.0.1"
PUERTO = 8080

# Dirección con la que entran los usuarios (la que da Tailscale Funnel). Se usa para el
# regreso del ingreso con Google. En demo alcanza con la local.
URL_PUBLICA = "http://127.0.0.1:8080"

# Ingreso con Google (Google Cloud Console > Credenciales > ID de cliente OAuth, tipo Web).
GOOGLE_CLIENT_ID = ""
GOOGLE_CLIENT_SECRET = ""

# Mails que quedan como administradores al iniciar (si no existen se crean).
ADMINS_INICIALES = []

# Cada cuánto se revisan las carpetas para detectar PDF nuevos o movidos a mano (segundos).
SYNC_INTERVALO_SEG = 180

# Sectores que puede autorizar cualquier gerente autorizante (además del suyo).
SECTORES_COMPARTIDOS = ["GENERAL"]

# Días hábiles de espera a partir de los cuales una pendiente se marca en la bandeja.
DIAS_ALERTA = 5

# Horas en las que un autorizante puede deshacer su propia acción.
HORAS_DESHACER = 24

# Sesión: duración máxima y tiempo sin uso (minutos).
SESION_MAX_MIN = 8 * 60
SESION_INACTIVA_MIN = 30

try:  # overrides locales
    from config_portal_local import *  # noqa: F401,F403
except ImportError:
    pass

MODO = os.environ.get("PORTAL_MODO", "").strip().lower() or MODO
CARPETA_COPIA = os.environ.get("PORTAL_CARPETA_COPIA", "").strip() or CARPETA_COPIA


def _carpeta_autorizacion_real():
    """La ruta real sale del núcleo (regla: toda ruta vive en Proyecto_facturas_v2/config.py)."""
    nucleo = os.path.join(RAIZ_REPO, "Proyecto_facturas_v2")
    if nucleo not in sys.path:
        sys.path.insert(0, nucleo)
    import config  # noqa: E402
    return config.CARPETA_AUTORIZACION, getattr(config, "REGISTRO_FACTURAS", "")


@dataclass
class Ajustes:
    modo: str = "demo"
    carpeta_autorizacion: str = ""
    registro_facturas: str = ""
    registros_reportes: list = field(default_factory=list)
    carpeta_pdf_demo: str = ""
    # Solo demo: la carpeta y el registro reales, de donde se copian (solo lectura) las facturas ya procesadas.
    carpeta_historial_demo: str = ""
    registro_historial_demo: str = ""
    carpeta_datos: str = CARPETA_DATOS
    url_publica: str = URL_PUBLICA
    google_client_id: str = ""
    google_client_secret: str = ""
    admins_iniciales: list = field(default_factory=list)
    sectores_compartidos: list = field(default_factory=lambda: list(SECTORES_COMPARTIDOS))
    sync_intervalo_seg: int = SYNC_INTERVALO_SEG
    dias_alerta: int = DIAS_ALERTA
    horas_deshacer: int = HORAS_DESHACER
    sesion_max_min: int = SESION_MAX_MIN
    sesion_inactiva_min: int = SESION_INACTIVA_MIN

    @property
    def db_path(self):
        return os.path.join(self.carpeta_datos, "portal.sqlite3")

    @property
    def demo(self):
        """Modo de prueba (demo o copia): usuarios de prueba e ingreso directo sin contraseña."""
        return self.modo in ("demo", "copia")


def cargar_ajustes():
    try:
        carpeta_real, registro_real = _carpeta_autorizacion_real()
    except Exception:  # sin el núcleo (por ejemplo en otra PC) la demo igual funciona
        if MODO == "real":
            raise
        carpeta_real, registro_real = "", ""
    datos = CARPETA_DATOS
    if MODO == "real":
        carpeta, registro = carpeta_real, registro_real
    elif MODO == "copia":
        if not os.path.isdir(CARPETA_COPIA):
            raise SystemExit("No encuentro la copia de la carpeta de autorización: %s" % CARPETA_COPIA)
        # el registro del núcleo solo se lee (datos e ítems de cada factura); la base va aparte de la demo
        carpeta, registro, datos = CARPETA_COPIA, registro_real, os.path.join(CARPETA_DATOS, "copia")
    else:
        carpeta = os.path.join(CARPETA_DATOS, "demo_autorizacion")
        registro = os.path.join(CARPETA_DATOS, "registro_demo.json")
    # El reporte de precios usa también el registro del núcleo (todas las facturas procesadas), solo lectura.
    reportes = [r for r in dict.fromkeys([registro, registro_real]) if r]
    return Ajustes(
        modo=MODO, carpeta_autorizacion=carpeta, registro_facturas=registro, registros_reportes=reportes,
        carpeta_pdf_demo=CARPETA_PDF_DEMO,
        carpeta_historial_demo=carpeta_real if MODO == "demo" else "",
        registro_historial_demo=registro_real if MODO == "demo" else "",
        carpeta_datos=datos, url_publica=URL_PUBLICA.rstrip("/"),
        google_client_id=GOOGLE_CLIENT_ID, google_client_secret=GOOGLE_CLIENT_SECRET,
        admins_iniciales=[e.strip().lower() for e in ADMINS_INICIALES],
        sectores_compartidos=[s.upper() for s in SECTORES_COMPARTIDOS],
        sync_intervalo_seg=SYNC_INTERVALO_SEG, dias_alerta=DIAS_ALERTA,
        horas_deshacer=HORAS_DESHACER, sesion_max_min=SESION_MAX_MIN,
        sesion_inactiva_min=SESION_INACTIVA_MIN,
    )
