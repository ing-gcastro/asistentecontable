"""Genera datos de prueba: carpetas por sector con PDF de ejemplo y usuarios demo.

No toca ninguna carpeta real. Todo queda en portal_autorizacion\\datos\\.
Uso:  python crear_demo.py   (borra y vuelve a crear la demo)
"""
import json
import os
import shutil
import sys
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from db import Base  # noqa: E402

USUARIOS_DEMO = [
    # email, nombre, rol global, permisos por sector ("*" = todos)
    ("presidencia@demo.local", "Presidencia", "", {"*": "AUTORIZANTE"}),
    ("gerencia.ayf@demo.local", "Gerencia de Administración y Finanzas", "", {"ADM": "AUTORIZANTE"}),
    ("gerencia.rrhh@demo.local", "Gerencia de RRHH", "", {"RRHH": "AUTORIZANTE"}),
    ("gerencia.operaciones@demo.local", "Gerencia de Operaciones", "", {"OPERACIONES": "AUTORIZANTE", "INTERNET": "AUTORIZANTE"}),
    ("gerencia.atencion@demo.local", "Gerencia de Atención al Cliente", "", {"CALL": "AUTORIZANTE"}),
    ("gerencia.redes@demo.local", "Gerencia de Redes y Soporte", "",
     {"REDES Y SOPORTE": "AUTORIZANTE"}),
    ("gerencia.programacion@demo.local", "Gerencia de Programación", "", {"PROGRAMACION": "AUTORIZANTE"}),
    ("gabriela@demo.local", "Compras", "ADMIN", {}),
    ("nicolas@demo.local", "Finanzas", "COMPRAS", {}),
    ("ezequiel@demo.local", "Pago a proveedores", "COMPRAS", {}),
]

SECTORES = ["REDES Y SOPORTE", "RRHH", "OPERACIONES", "PROGRAMACION", "ADM", "PRESIDENCIA", "INTERNET",
            "GENERAL", "CALL"]

# proveedor, cuit, tipo, número, sector, neto, días de antigüedad, carpeta (estado)
FACTURAS_DEMO = [
    ("LIMPIEZA DEL SUR SA", "30711111118", "FC", "1501", "RRHH", 152000.00, 9, ""),
    ("MEDICINA LABORAL NORTE SRL", "30722222229", "FC", "877", "RRHH", 98500.50, 3, ""),
    ("CAPACITACIONES DEMO SA", "30733333330", "NC", "45", "RRHH", 12000.00, 1, ""),
    ("REDES DEMO SRL", "30744444441", "FC", "3020", "OPERACIONES", 845000.00, 7, ""),
    ("TORRES Y ENLACES SA", "30755555552", "FC", "12045", "OPERACIONES", 1250000.00, 2, ""),
    ("SOPORTE TECNICO DEMO SA", "30766666663", "FC", "981", "REDES Y SOPORTE", 310000.00, 4, ""),
    ("FIBRA DEMO SA", "30777777774", "FC", "554", "REDES Y SOPORTE", 77000.00, 12, ""),
    ("PAPELERA DEMO SRL", "30788888885", "FC", "220", "ADM", 45600.00, 6, ""),
    ("LIMPIEZA DEL SUR SA", "30711111118", "FC", "1488", "RRHH", 150000.00, 20, "AUTORIZADA"),
    ("REDES DEMO SRL", "30744444441", "FC", "2999", "OPERACIONES", 830000.00, 25, "AUTORIZADA"),
    ("TORRES Y ENLACES SA", "30755555552", "FC", "12001", "OPERACIONES", 990000.00, 15, "A REVISION"),
    ("LIMPIEZA DEL SUR SA", "30711111118", "FC", "1450", "RRHH", 138000.00, 50, "AUTORIZADA"),
    ("LIMPIEZA DEL SUR SA", "30711111118", "FC", "1420", "RRHH", 121000.00, 80, "AUTORIZADA"),
    ("SEGURIDAD DEMO SA", "30799999996", "FC", "3301", "GENERAL", 410000.00, 5, ""),
]

# Subir este número cuando cambien los usuarios o las facturas de la demo: el portal la rearma solo.
VERSION_DEMO = 6
CLAVE_PRUEBA = "prueba2026"  # solo usuarios de prueba (@demo.local)


def sembrar_usuarios(base):
    """Carga los usuarios de prueba con su usuario (lo que va antes de @) y la contraseña de prueba."""
    import autenticacion
    for email, nombre, rol, permisos in USUARIOS_DEMO:
        base.guardar_usuario(email, nombre, rol, True, permisos, usuario=email.split("@")[0])
        base.fijar_clave(email, autenticacion.huella_clave(CLAVE_PRUEBA), False)

MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE",
         "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]


def pdf_simple(lineas):
    """PDF de una página con texto (Helvetica). Solo ASCII."""
    texto = ["BT", "/F1 11 Tf", "60 780 Td", "16 TL"]
    for i, l in enumerate(lineas):
        l = l.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        if i == 0:
            texto += ["/F1 16 Tf", "(%s) Tj" % l, "/F1 11 Tf", "T*", "T*"]
        else:
            texto += ["(%s) Tj" % l, "T*"]
    texto.append("ET")
    contenido = "\n".join(texto).encode("latin-1")
    objetos = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R "
        b"/Resources << /Font << /F1 5 0 R >> >> >>",
        b"<< /Length %d >>\nstream\n" % len(contenido) + contenido + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    salida, offsets = bytearray(b"%PDF-1.4\n"), []
    for n, obj in enumerate(objetos, 1):
        offsets.append(len(salida))
        salida += b"%d 0 obj\n" % n + obj + b"\nendobj\n"
    xref = len(salida)
    salida += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objetos) + 1)
    for o in offsets:
        salida += b"%010d 00000 n \n" % o
    salida += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objetos) + 1, xref)
    return bytes(salida)


def _sector_de(nombre):
    stem = os.path.splitext(nombre)[0].upper()
    for sec in SECTORES:
        if stem.endswith(" " + sec) or (" " + sec + " ") in stem + " " or (" " + sec + " -") in stem:
            return sec
    return "GENERAL"


def _extractor():
    """Lector de facturas del núcleo (QR AFIP + texto), si está instalado. Si no, None."""
    nucleo = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Proyecto_facturas_v2")
    if not os.path.isdir(nucleo):
        return None
    sys.path.insert(0, nucleo)
    try:
        import procesador_core  # noqa: E402
        return procesador_core.extraer_datos_pdf
    except Exception as e:
        print("No se pudo usar el lector del núcleo (%s): los datos salen del nombre del archivo." % e)
        return None


def _num(v):
    try:
        return round(float(v), 2) if v not in (None, "") else None
    except (TypeError, ValueError):
        return None


def _copiar_reales(ajustes, registro):
    """Copia los PDF reales de la carpeta de prueba a la demo. Devuelve cuántos copió."""
    origen = ajustes.carpeta_pdf_demo
    if not origen or not os.path.isdir(origen):
        return 0
    archivos = []
    for raiz, _, nombres in os.walk(origen):
        for n in sorted(nombres):
            if n.lower().endswith(".pdf"):
                archivos.append((os.path.join(raiz, n), "AUTORIZADA" in raiz.upper()))
    extraer = _extractor()
    import carpetas
    hoy = datetime.now()
    for i, (ruta, ya_autorizada) in enumerate(archivos):
        nombre = os.path.basename(ruta)
        sector = _sector_de(nombre)
        sub = "AUTORIZADA" if ya_autorizada or i % 6 == 5 else ("A REVISION" if i % 11 == 7 else "")
        destino = os.path.join(ajustes.carpeta_autorizacion, sector, sub) if sub else \
            os.path.join(ajustes.carpeta_autorizacion, sector)
        os.makedirs(destino, exist_ok=True)
        copia = os.path.join(destino, nombre)
        shutil.copy2(ruta, copia)
        dias = (i * 3) % 13  # antigüedad simulada en la bandeja: de 0 a 12 días
        stamp = (hoy - timedelta(days=dias, hours=i)).timestamp()
        os.utime(copia, (stamp, stamp))
        d = carpetas.parsear_nombre(nombre)
        r = {"archivo": nombre, "razon_social": d["razon_social"], "tipo": d["tipo"], "numero": d["numero"],
             "sector": sector, "empresa": d["empresa"]}
        if extraer:
            import contextlib
            import io
            try:
                with contextlib.redirect_stdout(io.StringIO()):
                    ok, datos = extraer(ruta)
            except Exception:
                ok, datos = False, {}
            if ok and isinstance(datos, dict):
                r.update({"cuit": datos.get("cuit") or "", "fecha_emision": datos.get("fecha_emision") or "",
                          "total": _num(datos.get("total")), "neto": _num(datos.get("neto")),
                          "iva_21": _num(datos.get("iva_21")), "iva_105": _num(datos.get("iva_105")),
                          "iva_27": _num(datos.get("iva_27")), "items": datos.get("items") or []})
        registro[nombre] = r
    return len(archivos)


MAX_HISTORIAL = 600
MAX_BYTES_PDF = 15 * 1024 * 1024


def _copiar_historial(ajustes, registro):
    """Copia a la demo las facturas reales que el núcleo ya procesó, con el estado que tienen en su carpeta.

    Solo lee: busca cada archivo del registro real en <SECTOR>, AUTORIZADA, A REVISION y RECHAZADA de la carpeta
    real (o en la ruta que anotó el núcleo) y copia el PDF. Si la carpeta no está a mano (otra PC, sin red),
    no copia nada. Devuelve cuántas copió.
    """
    import carpetas
    origen, ruta_registro = ajustes.carpeta_historial_demo, ajustes.registro_historial_demo
    if not origen or not os.path.isdir(origen) or not ruta_registro or not os.path.exists(ruta_registro):
        return 0
    try:
        with open(ruta_registro, encoding="utf-8") as f:
            real = json.load(f)
    except (OSError, ValueError):
        return 0
    copiadas = 0
    print("Demo: copiando las facturas ya procesadas desde %s ..." % origen, flush=True)
    for nombre, r in (real.items() if isinstance(real, dict) else []):
        if copiadas >= MAX_HISTORIAL or nombre in registro or not isinstance(r, dict):
            continue
        if os.path.basename(nombre) != nombre or not nombre.lower().endswith(".pdf"):
            continue
        sector = str(r.get("sector") or "").upper() or _sector_de(nombre)
        encontrado = None
        for sub in ("", "AUTORIZADA", "A REVISION", "RECHAZADA"):
            candidato = os.path.join(origen, sector, sub, nombre) if sub else os.path.join(origen, sector, nombre)
            if os.path.isfile(candidato):
                encontrado = (candidato, sub)
                break
        if not encontrado and r.get("ruta_sector") and os.path.isfile(str(r["ruta_sector"])):
            encontrado = (str(r["ruta_sector"]), "")
        if not encontrado:
            continue
        ruta, sub = encontrado
        try:
            if os.path.getsize(ruta) > MAX_BYTES_PDF:
                continue
            destino = os.path.join(ajustes.carpeta_autorizacion, sector, sub) if sub else \
                os.path.join(ajustes.carpeta_autorizacion, sector)
            os.makedirs(destino, exist_ok=True)
            shutil.copy2(ruta, os.path.join(destino, nombre))
        except OSError:
            continue
        d = carpetas.parsear_nombre(nombre)
        registro[nombre] = {k: r.get(k) for k in ("razon_social", "cuit", "tipo", "numero", "fecha_emision",
                                                  "empresa", "total", "neto", "iva_21", "iva_105", "iva_27",
                                                  "items") if r.get(k) not in (None, "")}
        registro[nombre].update({"archivo": nombre, "sector": sector})
        for k in ("razon_social", "tipo", "numero", "empresa"):
            registro[nombre][k] = registro[nombre].get(k) or d[k]
        copiadas += 1
        if copiadas % 25 == 0:
            print("  %d copiadas..." % copiadas, flush=True)
    return copiadas


def _generar_ejemplos(ajustes, registro):
    hoy = datetime.now()
    for prov, cuit, tipo, num, sector, neto, dias, sub in FACTURAS_DEMO:
        fecha = hoy - timedelta(days=dias)
        nombre = "(%s) %s %s %s %s.pdf" % (MESES[fecha.month - 1], prov, tipo, num, sector)
        destino = os.path.join(ajustes.carpeta_autorizacion, sector, sub) if sub else \
            os.path.join(ajustes.carpeta_autorizacion, sector)
        os.makedirs(destino, exist_ok=True)
        iva = round(neto * 0.21, 2)
        lineas = ["FACTURA DE PRUEBA - NO VALIDA", "",
                  "Proveedor: %s   CUIT %s" % (prov, cuit),
                  "Comprobante: %s 0001-%08d" % (tipo, int(num)),
                  "Fecha de emision: %s" % fecha.strftime("%d/%m/%Y"),
                  "Cliente: EMPRESA DEMO", "",
                  "Neto gravado: %.2f" % neto, "IVA 21%%: %.2f" % iva, "Total: %.2f" % (neto + iva), "",
                  "Documento generado para probar el Portal AyF."]
        ruta = os.path.join(destino, nombre)
        with open(ruta, "wb") as f:
            f.write(pdf_simple(lineas))
        stamp = fecha.timestamp()
        os.utime(ruta, (stamp, stamp))
        registro[nombre] = {"archivo": nombre, "razon_social": prov, "cuit": cuit, "tipo": tipo, "numero": num,
                            "fecha_emision": fecha.strftime("%d/%m/%Y"), "sector": sector,
                            "empresa": "TELCOM VENTURES", "neto": neto, "iva_21": iva, "total": round(neto + iva, 2)}


def desactualizada(ajustes):
    ruta = os.path.join(ajustes.carpeta_datos, "demo_version.txt")
    if not os.path.isdir(ajustes.carpeta_autorizacion) or not os.path.exists(ruta):
        return True
    with open(ruta, encoding="utf-8") as f:
        return f.read().strip() != str(VERSION_DEMO)


def crear(ajustes, reales=True):
    """Arma la demo. Con reales=True usa los PDF de ajustes.carpeta_pdf_demo si existen."""
    carpeta = ajustes.carpeta_autorizacion
    if os.path.isdir(carpeta):
        shutil.rmtree(carpeta)
    if os.path.exists(ajustes.db_path):
        os.remove(ajustes.db_path)
    for sec in SECTORES:
        os.makedirs(os.path.join(carpeta, sec), exist_ok=True)
    registro = {}
    copiados = _copiar_reales(ajustes, registro) if reales else 0
    historial = _copiar_historial(ajustes, registro) if reales else 0
    if not copiados:
        _generar_ejemplos(ajustes, registro)
    os.makedirs(ajustes.carpeta_datos, exist_ok=True)
    with open(ajustes.registro_facturas, "w", encoding="utf-8") as f:
        json.dump(registro, f, ensure_ascii=False, indent=1)
    base = Base(ajustes.db_path)
    sembrar_usuarios(base)
    import carpetas
    carpetas.sincronizar(base, carpeta, ajustes.registro_facturas)
    # la antigüedad de la demo: la fecha de alta copia la del archivo
    with base.conexion() as c:
        for f in c.execute("SELECT id, ruta_rel FROM facturas").fetchall():
            mtime = datetime.fromtimestamp(os.path.getmtime(os.path.join(carpeta, f["ruta_rel"])))
            c.execute("UPDATE facturas SET alta = ?, actualizado = ? WHERE id = ?",
                      (mtime.strftime("%Y-%m-%d %H:%M:%S"),) * 2 + (f["id"],))
    with open(os.path.join(ajustes.carpeta_datos, "demo_version.txt"), "w", encoding="utf-8") as f:
        f.write(str(VERSION_DEMO))
    print("Demo: %s" % ("%d facturas reales copiadas de %s" % (copiados, ajustes.carpeta_pdf_demo)
                        if copiados else "facturas de ejemplo generadas"))
    if historial:
        print("Demo: %d facturas ya procesadas copiadas (solo lectura) de %s" % (historial, ajustes.carpeta_historial_demo))
    return base


if __name__ == "__main__":
    import config_portal
    aj = config_portal.cargar_ajustes()
    if not aj.demo:
        print("config_portal.MODO no es 'demo': no se crea nada para no tocar datos reales.")
        sys.exit(1)
    crear(aj)
    print("Demo creada en", aj.carpeta_autorizacion)
