"""Ingreso con usuario y contraseña (y, si se configura, con Google) y sesión.

Las contraseñas no se guardan: se guarda su huella scrypt con sal propia (biblioteca estándar).
Cinco intentos fallidos bloquean la cuenta 15 minutos. La contraseña que da el administrador
es temporal: hay que cambiarla al primer ingreso.
"""
import hashlib
import hmac
import secrets
import time
from urllib.parse import urlencode

import httpx

URL_AUTORIZACION = "https://accounts.google.com/o/oauth2/v2/auth"
URL_TOKEN = "https://oauth2.googleapis.com/token"
URL_USERINFO = "https://openidconnect.googleapis.com/v1/userinfo"

INTENTOS_MAX = 5
BLOQUEO_MIN = 15
LARGO_MINIMO = 10
_N, _R, _P = 2 ** 14, 8, 1
_SIN_AMBIGUOS = "abcdefghjkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789"


def huella_clave(clave):
    sal = secrets.token_bytes(16)
    h = hashlib.scrypt(clave.encode("utf-8"), salt=sal, n=_N, r=_R, p=_P, dklen=32)
    return "scrypt$%d$%d$%d$%s$%s" % (_N, _R, _P, sal.hex(), h.hex())


def clave_correcta(clave, huella):
    """Compara en tiempo constante. Sin huella guardada también calcula, para no delatar qué usuarios existen."""
    try:
        _, n, r, p, sal, h = (huella or "").split("$")
        n, r, p, sal, h = int(n), int(r), int(p), bytes.fromhex(sal), bytes.fromhex(h)
    except ValueError:
        hashlib.scrypt(b"x", salt=b"0" * 16, n=_N, r=_R, p=_P, dklen=32)
        return False
    calculada = hashlib.scrypt((clave or "").encode("utf-8"), salt=sal, n=n, r=r, p=p, dklen=len(h))
    return hmac.compare_digest(calculada, h)


def clave_temporal():
    return "".join(secrets.choice(_SIN_AMBIGUOS) for _ in range(12))


def problema_clave_nueva(clave, repetida, usuario):
    """'' si la contraseña nueva sirve; si no, el motivo."""
    if clave != repetida:
        return "Las dos contraseñas no coinciden."
    if len(clave) < LARGO_MINIMO:
        return "La contraseña tiene que tener al menos %d caracteres." % LARGO_MINIMO
    if usuario and usuario.lower().split("@")[0] in clave.lower():
        return "La contraseña no puede contener tu usuario."
    if len(set(clave)) < 4:
        return "La contraseña es demasiado simple."
    return ""


def url_ingreso_google(ajustes, sesion):
    estado = secrets.token_urlsafe(24)
    sesion["oauth_state"] = estado
    params = {
        "client_id": ajustes.google_client_id,
        "redirect_uri": ajustes.url_publica + "/auth/google",
        "response_type": "code",
        "scope": "openid email profile",
        "state": estado,
        "prompt": "select_account",
    }
    return URL_AUTORIZACION + "?" + urlencode(params)


def mail_de_google(ajustes, codigo, cliente=None):
    """Cambia el código por el perfil del usuario. Devuelve (email, nombre) o lanza ValueError."""
    cliente = cliente or httpx.Client(timeout=15)
    r = cliente.post(URL_TOKEN, data={
        "code": codigo, "client_id": ajustes.google_client_id, "client_secret": ajustes.google_client_secret,
        "redirect_uri": ajustes.url_publica + "/auth/google", "grant_type": "authorization_code"})
    if r.status_code != 200:
        raise ValueError("Google no aceptó el ingreso")
    token = r.json().get("access_token")
    perfil = cliente.get(URL_USERINFO, headers={"Authorization": "Bearer " + str(token)})
    if perfil.status_code != 200:
        raise ValueError("No se pudo leer la cuenta de Google")
    datos = perfil.json()
    if not datos.get("email") or not datos.get("email_verified"):
        raise ValueError("La cuenta de Google no tiene el mail verificado")
    return datos["email"].strip().lower(), datos.get("name", "")


def iniciar_sesion(sesion, email):
    sesion.clear()
    ahora = int(time.time())
    sesion.update({"email": email, "inicio": ahora, "ultimo": ahora, "csrf": secrets.token_urlsafe(24)})


def sesion_vigente(sesion, ajustes):
    """True si la sesión no venció; actualiza la marca de último uso."""
    if not sesion.get("email"):
        return False
    ahora = int(time.time())
    if ahora - sesion.get("inicio", 0) > ajustes.sesion_max_min * 60:
        return False
    if ahora - sesion.get("ultimo", 0) > ajustes.sesion_inactiva_min * 60:
        return False
    sesion["ultimo"] = ahora
    return True
