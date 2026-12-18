# -*- coding: utf-8 -*-
"""
control_proveedores.py — Control mensual del maestro de proveedores de Bejerman.

Lee los proveedores de Bejerman (SQL de SOLO LECTURA o, si no hay acceso, el
último Excel exportado), los cruza con los padrones oficiales y avisa por mail
qué proveedores están mal cargados.

Controles:
  - CUIT inválido (largo o dígito verificador) y CUIT repetido.
  - CUIT que no figura en el padrón de condición tributaria de ARCA.
  - Situación de IVA y de Ganancias distinta de la que informa ARCA.
  - Situación de IIBB distinta de la que surge de los padrones de AGIP y ARBA.

Uso:
  python control_proveedores.py              # corre el control y avisa según CONTROL_PROV_MODO
  python control_proveedores.py --excel X    # fuerza leer los proveedores desde el Excel X
  python control_proveedores.py --sin-aviso  # solo genera el Excel del reporte

Todas las rutas y opciones están en Proyecto_facturas_v2/config.py (bloque
"CONTROL DE PROVEEDORES"). Diseño: docs/adr/0019-control-mensual-de-proveedores.md
"""
import argparse
import glob
import html
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import zipfile
from datetime import datetime

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Proyecto_facturas_v2"))
import config  # noqa: E402

# ─── Códigos de Bejerman (instructivo "Cómo inicializar / importar proveedores") ──
IVA_BEJ = {1: "Inscripto", 2: "No Inscripto", 4: "No Responsable", 5: "Exento", 6: "Responsable Monotributo", 7: "Sujeto No Categorizado"}
GAN_BEJ = {1: "Inscripto", 2: "No Inscripto", 3: "No Alcanzado", 4: "Exento"}
IIBB_BEJ = {1: "Inscripto Jurisdicción Local", 2: "Inscripto Convenio Multilateral", 3: "No Inscripto", 4: "No Alcanzado",
            5: "Exento", 7: "Sta. Fe - No Inscripto Obligado", 8: "Sta. Fe - No Inscripto No Obligado", 9: "Régimen Simplificado"}

COLUMNAS = ["codigo", "razon_social", "cuit", "sit_iva", "sit_ganancias", "sit_iibb"]
# Encabezados aceptados en el Excel exportado (se comparan sin tildes ni mayúsculas)
SINONIMOS = {
    "codigo": ["codigo de proveedor", "codigo", "cod proveedor", "prov codigo", "cuenta"],
    "razon_social": ["razon social", "prov razon social", "proveedor", "nombre"],
    "cuit": ["cuit", "prov cuit", "nro documento", "numero de documento", "documento"],
    "sit_iva": ["situacion de iva", "situacion iva codigo", "sit iva", "iva"],
    "sit_ganancias": ["situacion de ganancias", "sit ganancias codigo", "sit ganancias", "ganancias"],
    "sit_iibb": ["sit iibb", "sit iibb codigo", "situacion iibb", "situacion de iibb", "iibb"],
}
PALABRAS_PROHIBIDAS_SQL = r"\b(INSERT|UPDATE|DELETE|MERGE|DROP|ALTER|CREATE|TRUNCATE|EXEC|EXECUTE|GRANT|REVOKE|DENY|INTO|BACKUP|RESTORE|DBCC|OPENROWSET|OPENQUERY|SP_\w+|XP_\w+)\b"


def _cfg(nombre, defecto=None):
    return getattr(config, nombre, defecto)


def _norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def _cuit(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\D", "", str(v))


def _entero(v):
    try:
        return int(float(str(v).strip()))
    except (TypeError, ValueError):
        return None


def cuit_valido(c):
    """Largo 11 y dígito verificador correcto (módulo 11)."""
    if len(c) != 11 or not c.isdigit():
        return False
    pesos = [5, 4, 3, 2, 7, 6, 5, 4, 3, 2]
    r = 11 - sum(int(c[i]) * pesos[i] for i in range(10)) % 11
    r = 0 if r == 11 else r
    return r == int(c[10]) or (r == 10 and c[10] in "49")


# ─── LECTURA DE PROVEEDORES ─────────────────────────────────────────────────
def validar_consulta_solo_lectura(sql):
    """Acepta solo un SELECT (o WITH ... SELECT) sin sentencias que escriban."""
    limpio = re.sub(r"--[^\n]*|/\*.*?\*/", " ", sql or "", flags=re.S).strip()
    if not re.match(r"^(SELECT|WITH)\b", limpio, flags=re.I):
        raise ValueError("La consulta de Bejerman tiene que empezar con SELECT o WITH.")
    if ";" in limpio.rstrip(";"):
        raise ValueError("La consulta de Bejerman no puede tener más de una sentencia.")
    m = re.search(PALABRAS_PROHIBIDAS_SQL, limpio, flags=re.I)
    if m:
        raise ValueError(f"La consulta de Bejerman tiene una palabra no permitida en modo lectura: {m.group(0)}")
    return limpio.rstrip(";")


def leer_proveedores_sql(conexion, consulta):
    import pyodbc  # import tardío: solo hace falta si se usa SQL
    sql = validar_consulta_solo_lectura(consulta)
    cn = pyodbc.connect(conexion, autocommit=True, readonly=True, timeout=30)
    try:
        cur = cn.cursor()
        cur.execute("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED")
        cur.execute(sql)
        nombres = [c[0].lower() for c in cur.description]
        faltan = [c for c in COLUMNAS if c not in nombres]
        if faltan:
            raise ValueError(f"La consulta de Bejerman no devuelve las columnas: {', '.join(faltan)}")
        return [dict(zip(nombres, fila)) for fila in cur.fetchall()]
    finally:
        cn.close()


def _mapear_encabezados(encabezados):
    idx = {}
    normalizados = [_norm(h) for h in encabezados]
    for col, opciones in SINONIMOS.items():
        for op in opciones:
            if op in normalizados and normalizados.index(op) not in idx.values():
                idx[col] = normalizados.index(op)
                break
    return idx


def leer_proveedores_excel(ruta):
    import pandas as pd
    hoja = pd.read_excel(ruta, sheet_name=None, dtype=str)
    nombre = next((h for h in hoja if _norm(h) == "proveedores"), next(iter(hoja)))
    df = hoja[nombre]
    idx = _mapear_encabezados(list(df.columns))
    faltan = [c for c in ("razon_social", "cuit", "sit_iva") if c not in idx]
    if faltan:
        raise ValueError(f"El Excel {os.path.basename(ruta)} no tiene las columnas: {', '.join(faltan)}")
    filas = []
    for _, r in df.iterrows():
        fila = {c: (r.iloc[idx[c]] if c in idx else None) for c in COLUMNAS}
        if not str(fila.get("razon_social") or "").strip() or str(fila.get("razon_social")) == "nan":
            continue
        filas.append(fila)
    return filas


def ultimo_excel(carpeta):
    archivos = [a for a in glob.glob(os.path.join(carpeta or "", "*.xls*")) if not os.path.basename(a).startswith("~$")]
    return max(archivos, key=os.path.getmtime) if archivos else None


def leer_proveedores(excel_forzado=None):
    """Devuelve (proveedores, origen). SQL primero; si falla o no está configurado, el Excel."""
    if excel_forzado:
        return leer_proveedores_excel(excel_forzado), f"Excel {excel_forzado}"
    conexion, consulta = _cfg("BEJERMAN_SQL_CONEXION"), _cfg("BEJERMAN_SQL_CONSULTA")
    motivo = "SQL no configurado"
    if conexion and consulta:
        try:
            return leer_proveedores_sql(conexion, consulta), "SQL de Bejerman (solo lectura)"
        except Exception as e:  # sin acceso, sin driver, consulta inválida
            motivo = f"SQL no disponible ({e})"
    ruta = ultimo_excel(_cfg("CARPETA_EXPORT_BEJERMAN"))
    if not ruta:
        raise FileNotFoundError(f"{motivo} y no hay Excel exportado en {_cfg('CARPETA_EXPORT_BEJERMAN')}")
    print(f"   ⚠️ {motivo}: se usa el Excel {os.path.basename(ruta)}")
    return leer_proveedores_excel(ruta), f"Excel {os.path.basename(ruta)} ({motivo})"


# ─── PADRONES ───────────────────────────────────────────────────────────────
def _abrir_textos(ruta, patron):
    """Genera (nombre, stream de texto) de los TXT que coinciden con el patrón, desde .txt, .zip o .rar."""
    ext = os.path.splitext(ruta)[1].lower()
    if ext == ".txt":
        if re.search(patron, os.path.basename(ruta), re.I):
            yield os.path.basename(ruta), open(ruta, encoding="latin-1", newline="")
        return
    if ext == ".zip":
        z = zipfile.ZipFile(ruta)
        for n in z.namelist():
            if re.search(patron, os.path.basename(n), re.I):
                yield n, io.TextIOWrapper(z.open(n), encoding="latin-1", newline="")
        return
    if ext == ".rar":
        destino = tempfile.mkdtemp(prefix="padron_")
        try:
            for cmd in (["tar", "-xf", ruta, "-C", destino], ["7z", "x", "-y", f"-o{destino}", ruta]):
                try:
                    subprocess.run(cmd, check=True, capture_output=True, timeout=600)
                    break
                except (OSError, subprocess.SubprocessError):
                    continue
            txts = [t for t in glob.glob(os.path.join(destino, "**", "*.txt"), recursive=True) + glob.glob(os.path.join(destino, "**", "*.TXT"), recursive=True)]
            if not txts:
                raise RuntimeError(f"No se pudo descomprimir {os.path.basename(ruta)}: descomprimilo a mano en la misma carpeta")
            for t in sorted(set(txts)):
                if re.search(patron, os.path.basename(t), re.I):
                    with open(t, encoding="latin-1", newline="") as f:
                        yield os.path.basename(t), f
        finally:
            shutil.rmtree(destino, ignore_errors=True)


def _archivo_mas_nuevo(carpeta, patron_nombre):
    cands = [a for a in glob.glob(os.path.join(carpeta or "", "*")) if re.search(patron_nombre, os.path.basename(a), re.I)
             and os.path.splitext(a)[1].lower() in (".txt", ".zip", ".rar")]
    return max(cands, key=os.path.getmtime) if cands else None


def leer_padron_arca(ruta, cuits):
    """Archivo de condición tributaria de ARCA (con o sin denominación). {cuit: (gan, iva, mono, emp)}."""
    out = {}
    for _, f in _abrir_textos(ruta, r"."):
        for linea in f:
            c = linea[:11]
            if c in cuits:
                resto = linea.rstrip("\r\n")
                # con denominación: 11 + 30 de nombre; sin denominación: 11
                cod = resto[41:51] if len(resto) >= 51 else resto[11:21]
                out[c] = {"gan": cod[0:2], "iva": cod[2:4], "mono": cod[4:6].strip(), "emp": cod[7:8]}
    return out


def leer_padron_agip(ruta, cuits):
    """Padrón de regímenes generales AGIP (ARDJU008). {cuit: {tipo, percepcion, retencion}}."""
    out = {}
    for _, f in _abrir_textos(ruta, r"ARDJU|\.txt$"):
        for linea in f:
            p = linea.rstrip("\r\n").split(";")
            if len(p) > 8 and p[3] in cuits:
                out[p[3]] = {"tipo": p[4], "percepcion": p[7], "retencion": p[8]}
    return out


def leer_padron_arba(ruta, cuits):
    """Padrón RGS de ARBA (PadronRGSPer / PadronRGSRet). {cuit: {tipo, percepcion, retencion}}."""
    out = {}
    for nombre, f in _abrir_textos(ruta, r"PadronRGS(Per|Ret)"):
        clave = "percepcion" if re.search(r"Per", nombre, re.I) else "retencion"
        for linea in f:
            p = linea.rstrip("\r\n").split(";")
            if len(p) > 8 and p[4] in cuits:
                d = out.setdefault(p[4], {"tipo": p[5]})
                d[clave] = p[8]
    return out


# ─── CONTROLES ──────────────────────────────────────────────────────────────
def esperado_arca(a):
    """Situación de IVA y Ganancias (códigos Bejerman) que corresponde según ARCA."""
    mono = a["iva"] == "NI" and a["mono"] not in ("", "NI")
    if mono:
        iva = 6
    else:
        iva = {"AC": 1, "EX": 5, "XN": 5, "NA": 4, "AN": 4, "NI": 2}.get(a["iva"])
    gan = 3 if mono else {"AC": 1, "NI": 2, "EX": 4, "NC": 3}.get(a["gan"])
    return iva, gan


def esperado_iibb(agip, arba):
    tipos = {x.get("tipo") for x in (agip, arba) if x}
    if "C" in tipos:
        return 2
    if "D" in tipos:
        return 1
    return None


def controlar(proveedores, arca, agip, arba):
    """Devuelve la lista de observaciones. Cada una: proveedor, control, valor cargado, valor esperado, gravedad."""
    obs = []
    vistos = {}
    for p in proveedores:
        c = _cuit(p.get("cuit"))
        base = {"codigo": str(p.get("codigo") or "").strip(), "razon_social": str(p.get("razon_social") or "").strip(), "cuit": c}

        def nota(control, cargado, esperado, gravedad, fuente=""):
            obs.append({**base, "control": control, "cargado": cargado, "esperado": esperado, "gravedad": gravedad, "fuente": fuente})

        if c in ("", "0"):
            nota("Sin CUIT", c or "(vacío)", "CUIT de 11 dígitos, o CUIT país si es del exterior", "Revisar")
            continue
        if not cuit_valido(c):
            nota("CUIT inválido", c, "11 dígitos con dígito verificador correcto", "Error")
            continue
        if c in vistos:
            nota("CUIT repetido", c, f"un solo proveedor por CUIT (también está en {vistos[c]})", "Error")
        vistos.setdefault(c, base["codigo"] or base["razon_social"])

        iva, gan, iib = _entero(p.get("sit_iva")), _entero(p.get("sit_ganancias")), _entero(p.get("sit_iibb"))
        a = arca.get(c)
        if a is None:
            nota("No figura en el padrón de ARCA", "-", "pedir constancia de inscripción (puede estar dada de baja)", "Revisar", "ARCA")
        else:
            e_iva, e_gan = esperado_arca(a)
            if e_iva and iva != e_iva:
                nota("Situación de IVA", f"{iva} - {IVA_BEJ.get(iva, '?')}", f"{e_iva} - {IVA_BEJ[e_iva]}", "Error", f"ARCA (IVA {a['iva']}, monotributo {a['mono'] or '-'})")
            if e_gan and gan is not None and gan != e_gan:
                nota("Situación de Ganancias", f"{gan} - {GAN_BEJ.get(gan, '?')}", f"{e_gan} - {GAN_BEJ[e_gan]}", "Error", f"ARCA (Ganancias {a['gan']})")
        e_iib = esperado_iibb(agip.get(c), arba.get(c))
        if iib is not None:
            if e_iib and iib != e_iib and iib not in (5, 9):
                nota("Situación de IIBB", f"{iib} - {IIBB_BEJ.get(iib, '?')}", f"{e_iib} - {IIBB_BEJ[e_iib]}", "Error", "Padrones AGIP / ARBA")
            elif not e_iib and iib in (1, 2) and (agip or arba):
                nota("IIBB: no figura en los padrones", f"{iib} - {IIBB_BEJ.get(iib, '?')}", "confirmar inscripción (CM05 o constancia local)", "Revisar", "Padrones AGIP / ARBA")
    return obs


# ─── SALIDAS ────────────────────────────────────────────────────────────────
def _clave(o):
    return f"{o['cuit']}|{o['codigo']}|{o['control']}|{o['cargado']}"


def marcar_nuevas(obs, ruta_estado):
    previas = set()
    if ruta_estado and os.path.exists(ruta_estado):
        try:
            with open(ruta_estado, encoding="utf-8") as f:
                previas = set(json.load(f).get("claves", []))
        except (OSError, ValueError):
            previas = set()
    for o in obs:
        o["nueva"] = "Sí" if _clave(o) not in previas else "No"
    if ruta_estado:
        os.makedirs(os.path.dirname(ruta_estado), exist_ok=True)
        with open(ruta_estado, "w", encoding="utf-8") as f:
            json.dump({"fecha": datetime.now().isoformat(timespec="seconds"), "claves": sorted(_clave(o) for o in obs)}, f, ensure_ascii=False, indent=1)
    return obs


def guardar_excel(obs, resumen, carpeta):
    import pandas as pd
    os.makedirs(carpeta, exist_ok=True)
    ruta = os.path.join(carpeta, f"control_proveedores_{datetime.now():%Y%m%d_%H%M}.xlsx")
    cols = ["nueva", "gravedad", "control", "codigo", "razon_social", "cuit", "cargado", "esperado", "fuente"]
    nombres = ["Nueva", "Gravedad", "Control", "Código", "Razón social", "CUIT", "Cargado en Bejerman", "Debería ser", "Fuente"]
    df = pd.DataFrame(obs, columns=cols) if obs else pd.DataFrame(columns=cols)
    df = df.sort_values(["nueva", "gravedad", "control"], ascending=[False, True, True])
    df.columns = nombres
    with pd.ExcelWriter(ruta, engine="openpyxl") as w:
        pd.DataFrame(list(resumen.items()), columns=["Dato", "Valor"]).to_excel(w, sheet_name="Resumen", index=False)
        df.to_excel(w, sheet_name="Observaciones", index=False)
        for ws in w.sheets.values():
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(70, max(10, max(len(str(c.value or "")) for c in col[:300]) + 2))
            ws.freeze_panes = "A2"
    return ruta


def construir_email(obs, resumen):
    nuevas = [o for o in obs if o.get("nueva") == "Sí"]
    asunto = f"Control de proveedores Bejerman - {len(nuevas)} observación(es) nueva(s) - {datetime.now():%d/%m/%Y}"
    filas = "".join(
        f"<tr><td>{html.escape(o['gravedad'])}</td><td>{html.escape(o['control'])}</td><td>{html.escape(o['codigo'])}</td>"
        f"<td><b>{html.escape(o['razon_social'])}</b></td><td>{html.escape(o['cuit'])}</td>"
        f"<td>{html.escape(str(o['cargado']))}</td><td>{html.escape(str(o['esperado']))}</td></tr>"
        for o in sorted(nuevas, key=lambda x: (x["gravedad"], x["control"]))[:200])
    extra = "<p>Se muestran las primeras 200; el resto está en el Excel adjunto.</p>" if len(nuevas) > 200 else ""
    datos = "".join(f"<li>{html.escape(k)}: <b>{html.escape(str(v))}</b></li>" for k, v in resumen.items())
    cuerpo = f"""<html><body style="font-family:Segoe UI,Arial,sans-serif;font-size:13px">
<p>Resultado del control del maestro de proveedores de Bejerman.</p><ul>{datos}</ul>
<table cellpadding="5" cellspacing="0" border="1" style="border-collapse:collapse;border-color:#ccc">
<tr style="background:#0d6efd;color:#fff"><th>Gravedad</th><th>Control</th><th>Código</th><th>Proveedor</th><th>CUIT</th><th>Cargado</th><th>Debería ser</th></tr>
{filas}</table>{extra}
<p style="color:#777">Generado por el Asistente Contable. Solo lee Bejerman: las correcciones se hacen a mano en el sistema.</p>
</body></html>"""
    return asunto, cuerpo


def avisar(obs, resumen, ruta_excel, modo=None):
    modo = (modo or _cfg("CONTROL_PROV_MODO", "desactivado")).lower()
    nuevas = [o for o in obs if o.get("nueva") == "Sí"]
    if not nuevas:
        print("   ✅ Sin observaciones nuevas: no se manda aviso.")
        return "sin_novedades"
    asunto, cuerpo = construir_email(obs, resumen)
    destinatarios = [d for d in (_cfg("CONTROL_PROV_DESTINATARIOS") or []) if d]
    if modo not in ("borrador", "enviar") or not destinatarios:
        carpeta = os.path.join(_cfg("LOGS_DIR"), "control_proveedores")
        os.makedirs(carpeta, exist_ok=True)
        ruta = os.path.join(carpeta, f"aviso_{datetime.now():%Y%m%d_%H%M%S}.html")
        with open(ruta, "w", encoding="utf-8") as f:
            f.write(f"<!-- Asunto: {html.escape(asunto)} -->\n{cuerpo}")
        print(f"   ✉️  Aviso desactivado o sin destinatarios: vista previa en {ruta}")
        return "preview"
    import win32com.client  # import tardío: solo Windows con Outlook
    mail = win32com.client.Dispatch("Outlook.Application").CreateItem(0)
    mail.To = "; ".join(destinatarios)
    mail.Subject = asunto
    mail.HTMLBody = cuerpo
    mail.Attachments.Add(ruta_excel)
    if modo == "enviar":
        mail.Send()
    else:
        mail.Save()
    print(f"   ✉️  Aviso {'enviado' if modo == 'enviar' else 'guardado en Borradores'} para {', '.join(destinatarios)}")
    return modo


def main(argv=None):
    ap = argparse.ArgumentParser(description="Control mensual de proveedores de Bejerman")
    ap.add_argument("--excel", help="leer los proveedores desde este Excel en vez de SQL")
    ap.add_argument("--sin-aviso", action="store_true", help="no mandar el aviso por mail")
    ap.add_argument("--sin-pausa", action="store_true", help=argparse.SUPPRESS)  # lo usa el .bat
    args = ap.parse_args(argv)

    print("🔎 Control de proveedores de Bejerman")
    proveedores, origen = leer_proveedores(args.excel)
    cuits = {_cuit(p.get("cuit")) for p in proveedores} - {"", "0"}
    print(f"   {len(proveedores)} proveedores leídos desde {origen}")

    carpeta = _cfg("CARPETA_PADRONES")
    usados = {}
    padrones = {}
    for nombre, patron, lector in (("ARCA", r"apellidoNombreDenominacion|condicion", leer_padron_arca),
                                   ("AGIP", r"ARDJU|IIBB CABA|AGIP", leer_padron_agip),
                                   ("ARBA", r"PadronRGS", leer_padron_arba)):
        ruta = _archivo_mas_nuevo(carpeta, patron)
        if not ruta:
            print(f"   ⚠️ No hay padrón de {nombre} en {carpeta}: ese control se saltea")
            padrones[nombre] = {}
            usados[f"Padrón {nombre}"] = "no encontrado"
            continue
        padrones[nombre] = lector(ruta, cuits)
        usados[f"Padrón {nombre}"] = f"{os.path.basename(ruta)} ({datetime.fromtimestamp(os.path.getmtime(ruta)):%d/%m/%Y})"
        print(f"   {nombre}: {len(padrones[nombre])} proveedores encontrados en {os.path.basename(ruta)}")

    obs = controlar(proveedores, padrones["ARCA"], padrones["AGIP"], padrones["ARBA"])
    estado = os.path.join(_cfg("LOGS_DIR"), "control_proveedores", "ultimo_control.json")
    marcar_nuevas(obs, estado)
    resumen = {"Fecha": f"{datetime.now():%d/%m/%Y %H:%M}", "Origen de los proveedores": origen,
               "Proveedores controlados": len(proveedores), **usados,
               "Observaciones": len(obs), "Observaciones nuevas": sum(o["nueva"] == "Sí" for o in obs),
               "Errores": sum(o["gravedad"] == "Error" for o in obs)}
    ruta_excel = guardar_excel(obs, resumen, _cfg("CARPETA_REPORTES_CONTROL_PROV") or os.path.join(_cfg("LOGS_DIR"), "control_proveedores"))
    print(f"   📄 Reporte: {ruta_excel}")
    if not args.sin_aviso:
        avisar(obs, resumen, ruta_excel)
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
