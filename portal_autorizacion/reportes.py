"""Reporte de evolución de precios por proveedor.

Fuente: las facturas del portal que el usuario puede ver, las mismas de "Ver todas mis facturas". Del
registro del núcleo (solo lectura) se toman los ítems de esas facturas. Se compara el neto de cada factura
(o el total si no hay neto) dentro de cada concepto y, si el lector detectó ítems, el precio unitario.
"""
import json
import os
import re
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime
from html import escape


def _norm(s):
    s = "".join(ch for ch in unicodedata.normalize("NFD", str(s or "")) if unicodedata.category(ch) != "Mn")
    return re.sub(r"[^A-Z0-9]+", " ", s.upper()).strip()


def _fecha(v):
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(v)[:10], fmt)
        except (TypeError, ValueError):
            pass
    return None


def _num(v):
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(".", "").replace(",", "."))
    except ValueError:
        return None


def _items_por_archivo(rutas):
    """Ítems que leyó el núcleo, por nombre de archivo (registro_facturas.json, solo lectura)."""
    salida = {}
    for ruta in rutas or []:
        if not ruta or not os.path.exists(ruta):
            continue
        try:
            with open(ruta, encoding="utf-8") as f:
                datos = json.load(f)
        except (OSError, ValueError):
            continue
        if isinstance(datos, dict):
            for nombre, r in datos.items():
                if isinstance(r, dict) and r.get("items"):
                    salida[nombre] = r["items"]
    return salida


def cargar(base, sectores=None, rutas_registro=None):
    """Las facturas del portal que el usuario puede ver (las mismas de "Ver todas mis facturas"), con fecha e importe.

    sectores=None: todos. Los registros del núcleo solo aportan los ítems de esas mismas facturas.
    """
    items = _items_por_archivo(rutas_registro)
    salida = []
    for f in base.facturas(sectores=sectores, limite=100000):
        fecha = _fecha(f.get("fecha_emision"))
        neto, total = _num(f.get("neto")), _num(f.get("total"))
        rs = str(f.get("razon_social") or "").strip()
        if not fecha or not (neto or total) or not rs or _norm(rs) == "NO FACTURA":
            continue
        cuit = re.sub(r"\D", "", str(f.get("cuit") or ""))
        salida.append({"archivo": f["archivo"], "clave": cuit or _norm(rs), "razon_social": rs, "cuit": cuit,
                       "tipo": str(f.get("tipo") or "FC").upper(), "numero": str(f.get("numero") or ""),
                       "sector": str(f.get("sector") or "").upper(), "fecha": fecha, "neto": neto,
                       "total": total, "importe": neto if neto else total, "items": items.get(f["archivo"]) or [],
                       "concepto": f.get("concepto") or "", "mes_recepcion": f.get("mes_recepcion") or "",
                       "periodo": f.get("periodo_servicio") or "",
                       "estado": f.get("estado") or "", "id_portal": f["id"]})
    return salida


def por_concepto(fs):
    """Agrupa las facturas de un proveedor por concepto, para comparar alquiler con alquiler y no con mantenimiento.

    [{concepto, facturas (de la más nueva a la más vieja), ultimo, anterior, variacion}], el concepto con más
    facturas primero. Las notas de crédito quedan aparte, sin variación.
    """
    grupos = defaultdict(list)
    for f in fs:
        grupos[(f["concepto"] or "Sin detalle leído", f["tipo"] == "NC")].append(f)
    salida = []
    for (concepto, es_nc), lista in grupos.items():
        lista = sorted(lista, key=lambda f: (f["fecha"], f["numero"]), reverse=True)
        ultimo = lista[0]
        anterior = lista[1] if len(lista) > 1 else None
        variacion = None
        if anterior and anterior["importe"] and not es_nc:
            variacion = (ultimo["importe"] - anterior["importe"]) / anterior["importe"] * 100
        salida.append({"concepto": concepto + (" (notas de crédito)" if es_nc else ""), "facturas": lista,
                       "ultimo": ultimo, "anterior": anterior, "variacion": variacion})
    return sorted(salida, key=lambda g: (-len(g["facturas"]), g["concepto"]))


def proveedores(facturas, sectores=None):
    """[(clave, nombre, cantidad)] ordenado por cantidad de facturas. sectores=None: todos."""
    grupos = defaultdict(list)
    for f in facturas:
        if sectores is None or f["sector"] in sectores:
            grupos[f["clave"]].append(f)
    filas = []
    for clave, fs in grupos.items():
        nombre = Counter(f["razon_social"] for f in fs).most_common(1)[0][0]
        filas.append((clave, nombre, len(fs)))
    return sorted(filas, key=lambda x: (-x[2], x[1]))


def serie(facturas, clave, sectores=None):
    fs = sorted((f for f in facturas if f["clave"] == clave and (sectores is None or f["sector"] in sectores)),
                key=lambda f: (f["fecha"], f["numero"]))
    anterior = {}  # la variación se mide contra la factura anterior del mismo concepto
    for f in fs:
        f["variacion"] = None
        if f["tipo"] != "NC":
            previa = anterior.get(f["concepto"])
            if previa and previa["importe"]:
                f["variacion"] = (f["importe"] - previa["importe"]) / previa["importe"] * 100
            anterior[f["concepto"]] = f
    return fs


def por_mes(fs):
    """[(primer día del mes, neto del mes)] restando las notas de crédito, meses sin facturas en 0."""
    if not fs:
        return []
    tot = defaultdict(float)
    for f in fs:
        signo = -1 if f["tipo"] == "NC" else 1
        tot[(f["fecha"].year, f["fecha"].month)] += signo * (f["importe"] or 0)
    y, m = min(tot)
    fin = max(tot)
    salida = []
    while (y, m) <= fin:
        salida.append((datetime(y, m, 1), tot.get((y, m), 0.0)))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return salida


def resumen(fs):
    meses = por_mes(fs)
    con_gasto = [(d, v) for d, v in meses if v > 0]
    if not con_gasto:
        return None
    r = {"cantidad": len(fs), "promedio_mes": sum(v for _, v in con_gasto) / len(con_gasto),
         "desde": con_gasto[0][0], "hasta": con_gasto[-1][0], "variacion": None}
    if len(con_gasto) >= 2 and con_gasto[0][1]:
        r["variacion"] = (con_gasto[-1][1] - con_gasto[0][1]) / con_gasto[0][1] * 100
    return r


def items(fs):
    """Ítems con precio unitario en 2 o más facturas: [{descripcion, puntos, primero, ultimo, variacion}]."""
    grupos = defaultdict(list)
    nombres = {}
    for f in fs:
        for it in f["items"]:
            if not isinstance(it, dict):
                continue
            precio = _num(it.get("precio_unitario"))
            desc = str(it.get("descripcion") or "").strip()
            if not precio or not desc:
                continue
            k = _norm(desc)[:60]
            nombres.setdefault(k, desc[:90])
            grupos[k].append((f["fecha"], precio))
    salida = []
    for k, puntos in grupos.items():
        if len(puntos) < 2:
            continue
        puntos.sort()
        primero, ultimo = puntos[0], puntos[-1]
        salida.append({"descripcion": nombres[k], "puntos": puntos, "primero": primero, "ultimo": ultimo,
                       "variacion": (ultimo[1] - primero[1]) / primero[1] * 100})
    return sorted(salida, key=lambda x: -abs(x["variacion"]))


def _corto(v):
    if v >= 1e6:
        return ("$ %.1f M" % (v / 1e6)).replace(".", ",")
    if v >= 1e3:
        return "$ %d mil" % round(v / 1e3)
    return "$ %d" % round(v)


MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]


def grafico(fs, titulo):
    """SVG de barras con el neto facturado por mes. '' si hay menos de 2 meses."""
    meses = por_mes(fs)
    if len(meses) < 2:
        return ""
    W, H, izq, der, arr, aba = 760, 280, 76, 16, 44, 36
    vmax = max(v for _, v in meses) or 1
    vmax *= 1.12
    paso = 10 ** (len(str(int(vmax / 4))) - 1) or 1
    paso = next(p * paso for p in (1, 2, 2.5, 5, 10, 20) if vmax / (p * paso) <= 5)
    vmax = paso * int(vmax / paso + 0.999)
    ancho = (W - izq - der) / len(meses)

    def Y(v):
        return arr + (1 - max(v, 0) / vmax) * (H - arr - aba)

    partes = ['<svg viewBox="0 0 %d %d" role="img" aria-label="%s" class="grafico">' % (W, H, escape(titulo)),
              '<text x="24" y="22" class="g-titulo">%s</text>' % escape(titulo)]
    v = 0
    while v <= vmax + 1:
        y = Y(v)
        partes.append('<line x1="%d" x2="%d" y1="%.1f" y2="%.1f" class="g-grilla"/>' % (izq, W - der, y, y))
        partes.append('<text x="%d" y="%.1f" class="g-eje" text-anchor="end">%s</text>' % (izq - 8, y + 4, _corto(v)))
        v += paso
    salto = max(1, len(meses) // 12)
    for i, (d, val) in enumerate(meses):
        x = izq + i * ancho + ancho * 0.18
        w = ancho * 0.64
        y = Y(val)
        ultimo = i == len(meses) - 1
        partes.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" rx="3" class="%s"><title>%s %d · %s</title></rect>'
                      % (x, y, w, Y(0) - y, "g-barra-ultima" if ultimo else "g-barra", MESES[d.month - 1], d.year,
                         _corto(val)))
        if i % salto == 0 or ultimo:
            partes.append('<text x="%.1f" y="%d" class="g-eje" text-anchor="middle">%s %s</text>'
                          % (x + w / 2, H - 12, MESES[d.month - 1], str(d.year)[2:]))
        if ultimo and val > 0:
            partes.append('<text x="%.1f" y="%.1f" class="g-valor" text-anchor="middle">%s</text>'
                          % (x + w / 2, y - 8, _corto(val)))
    partes.append("</svg>")
    return "".join(partes)
