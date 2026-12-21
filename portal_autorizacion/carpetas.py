"""Relación entre el portal y las carpetas de AUTORIZACION DE FACTURAS.

La carpeta sigue siendo el espejo del estado, para que los reportes y robots actuales
funcionen igual:
    <SECTOR>\\archivo.pdf               -> PENDIENTE
    <SECTOR>\\AUTORIZADA\\archivo.pdf   -> AUTORIZADA
    <SECTOR>\\A REVISION\\archivo.pdf   -> OBSERVADA
    <SECTOR>\\RECHAZADA\\archivo.pdf    -> RECHAZADA (o ANULADA, que solo vive en la base)
"""
import json
import os
import re
import shutil
import unicodedata
from datetime import datetime

from db import ahora

SUB_ESTADO = {"AUTORIZADA": "AUTORIZADA", "A REVISION": "OBSERVADA", "RECHAZADA": "RECHAZADA"}
CARPETA_DE_ESTADO = {"PENDIENTE": "", "AUTORIZADA": "AUTORIZADA", "OBSERVADA": "A REVISION",
                     "RECHAZADA": "RECHAZADA", "ANULADA": "RECHAZADA"}


def _sin_acentos(s):
    return "".join(ch for ch in unicodedata.normalize("NFD", s) if unicodedata.category(ch) != "Mn")


MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE",
         "NOVIEMBRE", "DICIEMBRE"]
_RUIDO_CONCEPTO = re.compile(r"\b(TARIFA CREADA DESDE COTIZACION COMERCIAL|OT NRO\.?\s*\d*|NRO\.?\s*$)", re.I)


def mes_recepcion_de(nombre):
    """El mes entre paréntesis del nombre, (NOVIEMBRE) o (SETIEMBRE 2026): el mes en que llegó la factura."""
    for grupo in re.findall(r"\(([^)]*)\)", _sin_acentos(nombre).upper()):
        m = re.match(r"^\s*(SETIEMBRE|%s)\b\s*(\d{2,4})?\s*$" % "|".join(MESES), grupo)
        if m:
            mes = "SEPTIEMBRE" if m.group(1) == "SETIEMBRE" else m.group(1)
            return (mes.capitalize() + (" " + m.group(2) if m.group(2) else "")).strip()
    return ""


def concepto_de(items):
    """Qué se factura, según los ítems que leyó el núcleo: la descripción del primer ítem, sin el texto de relleno."""
    descripciones = []
    for it in items or []:
        if isinstance(it, dict) and str(it.get("descripcion") or "").strip():
            d = _RUIDO_CONCEPTO.sub("", _sin_acentos(str(it["descripcion"]))).strip(" -.,")
            d = re.sub(r"\s+", " ", d)
            if d:
                descripciones.append(d)
    if not descripciones:
        return ""
    palabras = [w if re.search(r"[^A-Za-zÑñ]", w) else w.lower() for w in descripciones[0][:70].split()]
    texto = " ".join(palabras)
    texto = texto[:1].upper() + texto[1:]
    return texto + (" y %d ítem(s) más" % (len(descripciones) - 1) if len(descripciones) > 1 else "")


_FECHA = re.compile(r"^(\d{2})/(\d{2})/(\d{4})$")
_MES_TEXTO = re.compile(r"(?i)\b(?:per[ií]odo|mes)(?:\s+de)?\s*:?\s*(?:(\d{1,2})\s*/\s*(20\d{2})|(%s|setiembre)\s*(?:de\s*|/\s*)?(20\d{2}))"
                        % "|".join(m.lower() for m in MESES))


def _fecha_junto_a(palabras, etiqueta):
    """La fecha dd/mm/aaaa a la derecha de la etiqueta (Desde: / Hasta:), en la misma línea del PDF."""
    for w in palabras:
        if _sin_acentos(w[4]).lower().rstrip(":") != etiqueta:
            continue
        x1, y0, y1 = w[2], w[1], w[3]
        cand = [v for v in palabras if _FECHA.match(v[4]) and v[0] >= x1 - 2
                and min(y1, v[3]) - max(y0, v[1]) > (y1 - y0) * 0.4]
        if cand:
            return min(cand, key=lambda v: v[0])[4]
    return ""


def periodo_servicio_texto(palabras, texto):
    """El período del servicio según el PDF, o '' si no lo dice.

    1) Factura electrónica de ARCA: "Período Facturado Desde: dd/mm/aaaa Hasta: dd/mm/aaaa".
    2) Texto libre: "PERIODO 08/2026", "Período: septiembre 2026", "mes de AGOSTO 2026".
    """
    desde, hasta = _fecha_junto_a(palabras, "desde"), _fecha_junto_a(palabras, "hasta")
    if re.search(r"(?i)per[ií]odo\s+facturado", _sin_acentos(texto)) or (desde and hasta):
        if desde and hasta:
            d, h = _FECHA.match(desde).groups(), _FECHA.match(hasta).groups()
            if desde == hasta:  # un solo día: es una venta, no un servicio con período
                return ""
            if d[1:] == h[1:] and d[0] == "01" and int(h[0]) >= 28:
                return "%s %s" % (MESES[int(d[1]) - 1].capitalize(), d[2])
            return "%s al %s" % (desde, hasta)
        if hasta:
            h = _FECHA.match(hasta).groups()
            return "%s %s" % (MESES[int(h[1]) - 1].capitalize(), h[2])
    m = _MES_TEXTO.search(_sin_acentos(texto))
    if m:
        if m.group(1):
            mes = int(m.group(1))
            if 1 <= mes <= 12:
                return "%s %s" % (MESES[mes - 1].capitalize(), m.group(2))
        else:
            nombre = m.group(3).upper()
            return "%s %s" % (("SEPTIEMBRE" if nombre == "SETIEMBRE" else nombre).capitalize(), m.group(4))
    return ""


def es_de_otro_mes(mes_recepcion, periodo):
    """True si el período del servicio no incluye el mes en que llegó la factura (por ejemplo llegó en
    septiembre y factura agosto)."""
    if not mes_recepcion or not periodo:
        return False
    mes = _sin_acentos(mes_recepcion).upper().split()[0]
    if mes not in MESES:
        return False
    numero = "%02d" % (MESES.index(mes) + 1)
    p = _sin_acentos(periodo).upper()
    meses_periodo = {m for m in MESES if m in p} | {MESES[int(x) - 1] for x in re.findall(r"\d{2}/(\d{2})/\d{4}", p)
                                                    if 1 <= int(x) <= 12}
    return bool(meses_periodo) and mes not in meses_periodo and numero not in re.findall(r"/(\d{2})/", p)


def periodo_servicio_pdf(ruta):
    """Lee la primera página del PDF y busca el período del servicio. '' si no se puede o no lo dice."""
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf
        except ImportError:
            return ""
    try:
        with pymupdf.open(ruta) as doc:
            if not doc.page_count:
                return ""
            pagina = doc[0]
            return periodo_servicio_texto(pagina.get_text("words"), pagina.get_text())
    except Exception:
        return ""


def parsear_nombre(nombre):
    """Datos que trae el nombre del archivo: [$monto] [(VISA CORPO)] [(EUROSAT)] (MES) PROVEEDOR TIPO NUMERO SECTOR [-OC n]."""
    stem = os.path.splitext(nombre)[0].strip()
    datos = {"razon_social": stem, "tipo": "", "numero": "", "oc": "", "visa": 0, "mes_recepcion": mes_recepcion_de(stem),
             "empresa": "EUROSAT" if "EUROSAT" in stem.upper() else "TELCOM VENTURES", "total": None}
    if "VISA" in stem.upper():
        datos["visa"] = 1
    m_monto = re.match(r"^\$(\d+(?:[.,]\d+)?)", stem)
    if m_monto:
        try:
            datos["total"] = float(m_monto.group(1).replace(",", "."))
        except ValueError:
            pass
    m_oc = re.search(r"-\s*OC\s*(\d+)", stem, re.IGNORECASE)
    if m_oc:
        datos["oc"] = m_oc.group(1)
    m_tipo = re.search(r"\b(FC|FAC|NC|ND)\b", stem, re.IGNORECASE)
    if m_tipo:
        datos["tipo"] = "FC" if m_tipo.group(1).upper() == "FAC" else m_tipo.group(1).upper()
        izq, der = stem[:m_tipo.start()], stem[m_tipo.end():]
        rs = re.sub(r"^(?:\$\d+(?:[.,]\d+)?\s+|\([^)]+\)\s*)+", "", izq.strip()).strip()
        if rs:
            datos["razon_social"] = rs
        tokens = der.split()
        if tokens and tokens[0].upper() != "-OC":
            datos["numero"] = tokens[0]
    return datos


def _registro(ruta):
    """Datos del registro de facturas del núcleo (registro_facturas.json), por nombre de archivo."""
    if not ruta or not os.path.exists(ruta):
        return {}
    try:
        with open(ruta, encoding="utf-8") as f:
            datos = json.load(f)
        return datos if isinstance(datos, dict) else {}
    except (OSError, ValueError):
        return {}


def _num(v):
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(".", "").replace(",", "."))
    except ValueError:
        return None


def _fecha_iso(v):
    try:
        return datetime.strptime(v, "%d/%m/%Y").strftime("%Y-%m-%d")
    except (TypeError, ValueError):
        return v or ""


def escanear(base):
    """Devuelve [(ruta_rel, sector, estado_carpeta, nombre)] de los PDF de la carpeta de autorización."""
    salida = []
    if not os.path.isdir(base):
        return salida
    for sector in sorted(os.listdir(base)):
        dir_sector = os.path.join(base, sector)
        if not os.path.isdir(dir_sector) or sector.startswith((".", "_")):
            continue
        for nombre in os.listdir(dir_sector):
            ruta = os.path.join(dir_sector, nombre)
            if os.path.isfile(ruta) and nombre.lower().endswith(".pdf"):
                salida.append((os.path.join(sector, nombre), sector.upper(), "PENDIENTE", nombre))
            elif os.path.isdir(ruta):
                estado = SUB_ESTADO.get(_sin_acentos(nombre).upper())
                if not estado:
                    continue
                for archivo in os.listdir(ruta):
                    if archivo.lower().endswith(".pdf") and os.path.isfile(os.path.join(ruta, archivo)):
                        salida.append((os.path.join(sector, nombre, archivo), sector.upper(), estado, archivo))
    return salida


def sincronizar(base_datos, carpeta, registro_facturas=""):
    """Alinea la base con las carpetas. Devuelve un resumen {nuevas, movidas, faltantes}."""
    registro = _registro(registro_facturas)
    resumen = {"nuevas": 0, "movidas": 0, "faltantes": 0, "duplicados": []}
    vistos = set()
    with base_datos.conexion() as c:
        # El mismo PDF en dos carpetas (por ejemplo AUTORIZADA y A REVISION): se toma una sola copia, la que la
        # base ya conocía o la primera, para que no "salte" de una a otra en cada revisión. Se avisa.
        por_nombre = {}
        for item in escanear(carpeta):
            por_nombre.setdefault(item[3], []).append(item)
        encontrados = []
        for nombre, items in por_nombre.items():
            if len(items) > 1:
                resumen["duplicados"].append([i[0] for i in items])
                fila = c.execute("SELECT ruta_rel FROM facturas WHERE archivo = ?", (nombre,)).fetchone()
                conocida = [i for i in items if fila and i[0] == fila["ruta_rel"]]
                items = conocida or items
            encontrados.append(items[0])
        for ruta_rel, sector, estado, nombre in encontrados:
            vistos.add(nombre)
            base_datos.asegurar_sector(c, sector)
            actual = c.execute("SELECT * FROM facturas WHERE archivo = ?", (nombre,)).fetchone()
            if actual is None:
                d = parsear_nombre(nombre)
                r = registro.get(nombre, {})
                total = _num(r.get("total")) if r.get("total") is not None else d["total"]
                iva = sum(x for x in (_num(r.get(k)) for k in ("iva_21", "iva_105", "iva_27")) if x) or None
                cur = c.execute(
                    "INSERT INTO facturas (archivo, ruta_rel, sector, estado, razon_social, cuit, tipo, numero, oc,"
                    " empresa, fecha_emision, neto, iva, total, visa, concepto, mes_recepcion, periodo_servicio, presente, alta, actualizado)"
                    " VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,1,?,?)",
                    (nombre, ruta_rel, sector, estado, r.get("razon_social") or d["razon_social"],
                     r.get("cuit") or "", r.get("tipo") or d["tipo"], r.get("numero") or d["numero"], d["oc"],
                     r.get("empresa") or d["empresa"], _fecha_iso(r.get("fecha_emision") or ""),
                     _num(r.get("neto")), iva, total, d["visa"], concepto_de(r.get("items")), d["mes_recepcion"],
                     periodo_servicio_pdf(os.path.join(carpeta, ruta_rel)),
                     ahora(), ahora()))
                base_datos.registrar(c, cur.lastrowid, "sistema", "ALTA", "", estado,
                                     "Encontrada en la carpeta " + os.path.dirname(ruta_rel))
                resumen["nuevas"] += 1
                continue
            if not actual["concepto"] or not actual["mes_recepcion"] or actual["periodo_servicio"] is None:
                # el núcleo pudo leerla después del alta; el PDF se lee una sola vez (periodo_servicio NULL = sin leer)
                concepto = actual["concepto"] or concepto_de(registro.get(nombre, {}).get("items"))
                mes = actual["mes_recepcion"] or mes_recepcion_de(nombre)
                periodo = actual["periodo_servicio"]
                if periodo is None:
                    periodo = periodo_servicio_pdf(os.path.join(carpeta, ruta_rel))
                c.execute("UPDATE facturas SET concepto = ?, mes_recepcion = ?, periodo_servicio = ? WHERE id = ?",
                          (concepto, mes, periodo, actual["id"]))
            equivalente = estado == actual["estado"] or (estado == "RECHAZADA" and actual["estado"] == "ANULADA")
            if not equivalente or ruta_rel != actual["ruta_rel"] or not actual["presente"]:
                nuevo = actual["estado"] if equivalente else estado
                c.execute("UPDATE facturas SET ruta_rel=?, sector=?, estado=?, presente=1, actualizado=? WHERE id=?",
                          (ruta_rel, sector, nuevo, ahora(), actual["id"]))
                if not equivalente or sector != actual["sector"]:
                    base_datos.registrar(c, actual["id"], "desconocido", "MOVIDA_EN_CARPETA", actual["estado"], nuevo,
                                         "El PDF se movió fuera del portal a " + os.path.dirname(ruta_rel))
                    resumen["movidas"] += 1
        for f in c.execute("SELECT id, archivo, estado FROM facturas WHERE presente = 1").fetchall():
            if f["archivo"] not in vistos:
                c.execute("UPDATE facturas SET presente = 0, actualizado = ? WHERE id = ?", (ahora(), f["id"]))
                base_datos.registrar(c, f["id"], "sistema", "NO_ENCONTRADA", f["estado"], f["estado"],
                                     "El PDF ya no está en la carpeta de autorización")
                resumen["faltantes"] += 1
    return resumen


def ruta_segura(base, ruta_rel):
    """Ruta absoluta dentro de la carpeta base; si se sale de ella, ValueError."""
    base_abs = os.path.realpath(base)
    destino = os.path.realpath(os.path.join(base_abs, ruta_rel))
    if os.path.commonpath([base_abs, destino]) != base_abs:
        raise ValueError("ruta fuera de la carpeta de autorización")
    return destino


def mover(base, ruta_rel, sector, estado):
    """Mueve el PDF a la carpeta que corresponde al estado. Devuelve la nueva ruta relativa."""
    origen = ruta_segura(base, ruta_rel)
    sub = CARPETA_DE_ESTADO[estado]
    dir_rel = os.path.join(sector, sub) if sub else sector
    dir_abs = ruta_segura(base, dir_rel)
    nombre = os.path.basename(origen)
    destino = os.path.join(dir_abs, nombre)
    if os.path.normcase(destino) == os.path.normcase(origen):
        return ruta_rel
    if os.path.exists(destino):
        raise FileExistsError("Ya existe un PDF con ese nombre en " + dir_rel)
    os.makedirs(dir_abs, exist_ok=True)
    shutil.move(origen, destino)
    return os.path.join(dir_rel, nombre)
