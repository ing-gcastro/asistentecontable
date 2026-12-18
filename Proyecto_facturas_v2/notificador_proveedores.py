# notificador_proveedores.py — Confirmación de recepción de factura por mail al proveedor.
#
# Se dispara desde 2_procesar_lote.py SOLO para las facturas aprobadas cuya
# columna 'Enviar_Confirmacion' (hoja Datos de Validacion_Lote.xlsx) tenga 'SI' y un mail válido.
import html
import os
import re
from datetime import datetime

from config import (CONFIRMACION_PROVEEDOR_CC, CONFIRMACION_PROVEEDOR_MODO, LOGS_DIR)
from estado import es_mail_valido, limpiar_mail

MODOS_VALIDOS = ("desactivado", "borrador", "enviar")
DIR_PREVIEW = os.path.join(LOGS_DIR, "confirmaciones")


def _monto(v):
    try:
        return f"$ {float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except (TypeError, ValueError):
        return ""


def construir_confirmacion(registro):
    """Devuelve (asunto, cuerpo_html) para confirmar la recepción al proveedor."""
    empresa = str(registro.get("empresa") or "TELCOM VENTURES").strip()
    razon = str(registro.get("razon_social") or "Proveedor").strip()
    tipo = str(registro.get("tipo") or "FC").strip()
    numero = str(registro.get("numero") or "").strip()
    fecha = str(registro.get("fecha_emision") or "").strip()
    oc = str(registro.get("oc") or "").strip()
    total_fmt = _monto(registro.get("total"))

    comp_txt = f"{tipo} {numero}".strip()
    asunto = f"Confirmación de recepción - {comp_txt} ({empresa})"

    detalles = [f"<li><b>Comprobante:</b> {html.escape(comp_txt)}</li>"]
    if fecha:
        detalles.append(f"<li><b>Fecha de emisión:</b> {html.escape(fecha)}</li>")
    if total_fmt:
        detalles.append(f"<li><b>Importe total:</b> {html.escape(total_fmt)}</li>")
    if oc:
        detalles.append(f"<li><b>Orden de Compra:</b> {html.escape(oc)}</li>")

    cuerpo = f"""<html><body style="font-family:Segoe UI,Arial,sans-serif;font-size:13px">
<p>Estimados <b>{html.escape(razon)}</b>,</p>
<p>Confirmamos que se recibió y procesó correctamente su comprobante en <b>{html.escape(empresa)}</b>:</p>
<ul>
{''.join(detalles)}
</ul>
<p style="color:#777">Mensaje automático generado por el sistema de Administración y Finanzas.</p>
</body></html>"""
    return asunto, cuerpo


def _guardar_preview(destinatario, registro, asunto, cuerpo):
    os.makedirs(DIR_PREVIEW, exist_ok=True)
    comp = f"{registro.get('tipo', '')}_{registro.get('numero', '')}"
    base = re.sub(r"[^A-Za-z0-9_-]+", "_", f"{datetime.now():%Y%m%d_%H%M%S}_{comp}")
    ruta = os.path.join(DIR_PREVIEW, base + ".html")
    with open(ruta, "w", encoding="utf-8") as f:
        f.write(f"<!-- Para: {html.escape(destinatario)} | Asunto: {html.escape(asunto)} -->\n{cuerpo}")
    return ruta


def _outlook(destinatario, asunto, cuerpo, modo):
    import win32com.client  # import tardío: solo Windows con Outlook
    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = destinatario
    if CONFIRMACION_PROVEEDOR_CC:
        mail.CC = "; ".join(CONFIRMACION_PROVEEDOR_CC)
    mail.Subject = asunto
    mail.HTMLBody = cuerpo
    if modo == "enviar":
        mail.Send()
    else:
        mail.Save()


def enviar_confirmaciones(registros, modo=None):
    """
    Procesa la lista de registros marcados con Enviar_Confirmacion = SI.
    Devuelve [(archivo, destinatario, estado)].
    """
    modo = (modo or CONFIRMACION_PROVEEDOR_MODO or "desactivado").lower()
    if modo not in MODOS_VALIDOS:
        print(f"⚠️ CONFIRMACION_PROVEEDOR_MODO inválido ('{modo}'). Se usa 'desactivado'.")
        modo = "desactivado"

    resultados = []
    for r in registros or []:
        archivo = r.get("archivo", "")
        destinatario = limpiar_mail(r.get("remitente"))
        if not es_mail_valido(destinatario):
            print(f"   ⚠️ [{archivo}] Confirmación omitida: sin mail remitente válido.")
            resultados.append((archivo, "", "sin_mail"))
            continue

        asunto, cuerpo = construir_confirmacion(r)
        if modo == "desactivado":
            ruta = _guardar_preview(destinatario, r, asunto, cuerpo)
            print(f"   ✉️  [{archivo}] Vista previa confirmación ({destinatario}): {ruta}")
            resultados.append((archivo, destinatario, "preview"))
            continue

        try:
            _outlook(destinatario, asunto, cuerpo, modo)
            accion_txt = "enviada" if modo == "enviar" else "en Borradores"
            print(f"   ✉️  [{archivo}] Confirmación {accion_txt} para {destinatario}")
            resultados.append((archivo, destinatario, modo))
        except Exception as e:
            ruta = _guardar_preview(destinatario, r, asunto, cuerpo)
            print(f"   ⚠️ [{archivo}] Outlook falló al confirmar ({e}). Vista previa en {ruta}")
            resultados.append((archivo, destinatario, "error"))
    return resultados

