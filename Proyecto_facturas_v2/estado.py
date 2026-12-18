# estado.py — Archivos de estado JSON y utilidades de archivos compartidas.
import json
import os
import time
from contextlib import contextmanager
from datetime import datetime

from config import (EXCEL_MAILS_PROVEEDORES, MAILS_PROVEEDORES_PATH,
                    REGISTRO_FACTURAS, REMITENTES_PATH)


def cargar_json(ruta, defecto):
    if not os.path.exists(ruta):
        return defecto
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print(f"⚠️ No se pudo leer {os.path.basename(ruta)} ({e}). Se usa un estado vacío.")
        return defecto


def guardar_json(ruta, data):
    """Escritura atómica: si se corta a mitad de camino, el JSON anterior queda intacto."""
    os.makedirs(os.path.dirname(ruta) or ".", exist_ok=True)
    tmp = ruta + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, ruta)


# ─── REMITENTES (Outlook -> Paso 1) ──────────────────────────────────────────
def cargar_remitentes():
    """{nombre_pdf_en_carpeta_A: email_remitente}"""
    return cargar_json(REMITENTES_PATH, {})


def agregar_remitentes(mapa_nuevo):
    if not mapa_nuevo:
        return
    mapa = cargar_remitentes()
    mapa.update(mapa_nuevo)
    guardar_json(REMITENTES_PATH, mapa)


def podar_remitentes(archivos_presentes):
    """Elimina del mapa los PDFs que ya no están en la Carpeta A."""
    mapa = cargar_remitentes()
    presentes = set(archivos_presentes)
    podado = {k: v for k, v in mapa.items() if k in presentes}
    if len(podado) != len(mapa):
        guardar_json(REMITENTES_PATH, podado)
    return podado


# ─── REGISTRO DE FACTURAS APROBADAS (Paso 2 -> reportes) ─────────────────────
def cargar_registro():
    """{nombre_archivo_final.pdf: {fecha_emision, cuit, total, iva_21, ..., items}}"""
    return cargar_json(REGISTRO_FACTURAS, {})


def registrar_facturas(registros):
    """registros: lista de dicts con al menos la clave 'archivo'."""
    if not registros:
        return
    reg = cargar_registro()
    ahora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    for r in registros:
        nombre = r.get("archivo")
        if not nombre:
            continue
        entrada = dict(reg.get(nombre, {}))
        entrada.update({k: v for k, v in r.items() if v not in (None, "", "nan")})
        entrada.setdefault("fecha_proceso", ahora)
        reg[nombre] = entrada
    guardar_json(REGISTRO_FACTURAS, reg)


# ─── RECOPILACIÓN DE MAILS DE PROVEEDORES ────────────────────────────────────
def limpiar_mail(mail):
    """Normaliza un remitente; devuelve '' si está vacío o es 'desconocido'."""
    s = "" if mail is None else str(mail).strip().lower()
    if s in ("", "nan", "none", "desconocido"):
        return ""
    return s


def es_mail_valido(mail):
    """Validación sintáctica básica de dirección de correo."""
    s = limpiar_mail(mail)
    if not s or " " in s or "@" not in s:
        return False
    usuario, _, dominio = s.partition("@")
    return bool(usuario) and "." in dominio and not dominio.startswith(".") and not dominio.endswith(".")


def cargar_mails_proveedores():
    """{clave_proveedor: {razon_social, cuit, mails, ultimo_mail, ...}}"""
    return cargar_json(MAILS_PROVEEDORES_PATH, {})


def _exportar_excel_mails_proveedores(base):
    if not EXCEL_MAILS_PROVEEDORES:
        return
    if archivo_bloqueado(EXCEL_MAILS_PROVEEDORES):
        print(f"⚠️ {os.path.basename(EXCEL_MAILS_PROVEEDORES)} está abierto: se actualiza en la próxima corrida.")
        return
    import pandas as pd
    filas = []
    for info in sorted(base.values(), key=lambda x: str(x.get("razon_social", "")).upper()):
        filas.append({
            "Razón Social": info.get("razon_social", ""),
            "CUIT": info.get("cuit", ""),
            "Mail Principal": info.get("ultimo_mail", ""),
            "Todos los Mails": "; ".join(info.get("mails") or []),
            "Último Comprobante": info.get("ultimo_comprobante", ""),
            "Última Fecha": info.get("ultima_fecha", ""),
            "Facturas Recopiladas": info.get("cantidad", 0),
        })
    os.makedirs(os.path.dirname(EXCEL_MAILS_PROVEEDORES) or ".", exist_ok=True)
    pd.DataFrame(filas).to_excel(EXCEL_MAILS_PROVEEDORES, index=False)


def registrar_mails_proveedores(entradas):
    """
    Acumula mails válidos por proveedor en mails_proveedores.json y actualiza
    EXCEL_MAILS_PROVEEDORES. Cada entrada es un dict con 'mail', 'razon_social', 'cuit', etc.
    """
    validas = [e for e in (entradas or []) if es_mail_valido(e.get("mail"))]
    if not validas:
        return 0

    base = cargar_mails_proveedores()
    ahora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    actualizados = 0

    for e in validas:
        mail = limpiar_mail(e.get("mail"))
        cuit = "".join(filter(str.isdigit, str(e.get("cuit") or "")))
        razon = str(e.get("razon_social") or "").strip().upper()
        clave = cuit or razon or mail
        if not clave:
            continue

        prev = dict(base.get(clave, {}))
        mails = list(prev.get("mails") or [])
        if mail not in mails:
            mails.append(mail)
        tipo_nro = f"{e.get('tipo', '')} {e.get('numero', '')}".strip()
        base[clave] = {
            "razon_social": razon or prev.get("razon_social", ""),
            "cuit": cuit or prev.get("cuit", ""),
            "mails": mails,
            "ultimo_mail": mail,
            "ultimo_comprobante": tipo_nro or prev.get("ultimo_comprobante", ""),
            "ultima_fecha": ahora,
            "cantidad": int(prev.get("cantidad", 0)) + 1,
        }
        actualizados += 1

    if actualizados:
        guardar_json(MAILS_PROVEEDORES_PATH, base)
        try:
            _exportar_excel_mails_proveedores(base)
        except Exception as exc:
            print(f"⚠️ No se pudo exportar {os.path.basename(EXCEL_MAILS_PROVEEDORES)}: {exc}")
    return actualizados


# ─── LOG DE AUDITORÍA ────────────────────────────────────────────────────────
class _Tee:
    """Duplica la salida de consola a un archivo (sin cambiar lo que ve el usuario)."""

    def __init__(self, consola, archivo):
        self._consola = consola
        self._archivo = archivo
        self.encoding = getattr(consola, "encoding", "utf-8")

    def write(self, texto):
        self._consola.write(texto)
        try:
            self._archivo.write(texto)
            self._archivo.flush()
        except Exception:
            pass
        return len(texto)

    def flush(self):
        self._consola.flush()

    def __getattr__(self, nombre):
        return getattr(self._consola, nombre)


def iniciar_log_auditoria(nombre_proceso):
    """
    Guarda todo lo que el proceso imprime en logs\\<proceso>_AAAA-MM.log (un archivo por mes),
    con usuario y fecha de cada corrida. Sirve para auditar qué se aprobó/rechazó y cuándo.
    """
    import sys
    from config import LOGS_DIR
    try:
        os.makedirs(LOGS_DIR, exist_ok=True)
        ruta = os.path.join(LOGS_DIR, f"{nombre_proceso}_{datetime.now():%Y-%m}.log")
        archivo = open(ruta, "a", encoding="utf-8")
        usuario = os.environ.get("USERNAME", "?")
        archivo.write(f"\n{'=' * 70}\n{datetime.now():%d/%m/%Y %H:%M:%S} | usuario: {usuario} | {nombre_proceso}\n{'=' * 70}\n")
        sys.stdout = _Tee(sys.stdout, archivo)
        return ruta
    except Exception as e:
        print(f"⚠️ No se pudo iniciar el log de auditoría: {e}")
        return None


# ─── BLOQUEO ENTRE PROCESOS (BUG-17) ─────────────────────────────────────────
@contextmanager
def bloqueo(nombre, carpeta=None, espera_seg=0, vencimiento_min=120):
    """
    Evita que dos procesos hagan lo mismo a la vez (la descarga programada y la del menú,
    el monitor y el Paso 2 reescribiendo los reportes). Uso:
        with bloqueo("reportes", carpeta) as ok:
            if not ok: return
    Crea <carpeta>/.<nombre>.lock de forma exclusiva y lo borra al salir. Si está tomado espera
    hasta espera_seg; un lock de más de vencimiento_min minutos (proceso que se cortó) se descarta.
    """
    from config import LOGS_DIR
    carpeta = carpeta or LOGS_DIR
    ruta = os.path.join(carpeta, f".{nombre}.lock")
    limite = time.time() + espera_seg
    tomado = False
    while True:
        try:
            os.makedirs(carpeta, exist_ok=True)
            fd = os.open(ruta, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                f.write(f"{os.environ.get('USERNAME', '?')} pid={os.getpid()} {datetime.now():%d/%m/%Y %H:%M:%S}\n")
            tomado = True
            break
        except FileExistsError:
            try:
                edad_min = (time.time() - os.path.getmtime(ruta)) / 60
            except OSError:
                continue  # lo acaban de liberar: reintentar
            if edad_min > vencimiento_min:
                print(f"⚠️ Se descarta un bloqueo viejo ({edad_min:.0f} min): {ruta}")
                try:
                    os.remove(ruta)
                except OSError:
                    pass
                continue
            if time.time() >= limite:
                break
            time.sleep(2)
        except OSError as e:
            # Sin permiso para crear el lock (p. ej. red caída): seguir sin bloqueo antes que no operar
            print(f"⚠️ No se pudo crear el bloqueo {ruta}: {e}")
            tomado = True
            ruta = None
            break
    if not tomado:
        try:
            with open(ruta, encoding="utf-8") as f:
                quien = f.read().strip()
        except OSError:
            quien = "?"
        print(f"⏳ Otro proceso está trabajando ({nombre}: {quien}).")
    try:
        yield tomado
    finally:
        if tomado and ruta:
            try:
                os.remove(ruta)
            except OSError:
                pass


# ─── ARCHIVOS BLOQUEADOS (Excel abierto) ─────────────────────────────────────
def archivo_bloqueado(ruta):
    if not os.path.exists(ruta):
        return False
    try:
        with open(ruta, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return True


def esperar_archivo_libre(ruta, intentos_max=None):
    """
    Si el Excel está abierto, pide al usuario que lo cierre (en lugar de matar
    TODOS los Excel abiertos con taskkill, que hacía perder trabajo sin guardar).
    Devuelve True cuando el archivo queda libre, False si el usuario cancela.
    """
    intentos = 0
    while archivo_bloqueado(ruta):
        intentos += 1
        if intentos_max is not None and intentos > intentos_max:
            return False
        print(f"\n⚠️ El archivo está abierto en otro programa (¿Excel?):\n   {ruta}")
        resp = input("   Guardalo y cerralo, y presioná ENTER para reintentar (o escribí 'c' para cancelar): ").strip().lower()
        if resp == "c":
            return False
        time.sleep(0.5)
    return True
