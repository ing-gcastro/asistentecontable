# 1_preparar_lote.py — PASO 1: analiza los PDFs de la Carpeta A y arma el Excel de validación.
import os
import re
import sys

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from config import ARCHIVO_PROVEEDORES, CARPETA_A, CARPETA_ADJUNTOS, LOTE_DATOS_PATH, REPORTE_MAESTRO_HTML
from estado import esperar_archivo_libre, guardar_json, limpiar_mail, podar_remitentes
from procesador_core import (carpeta_adjuntos, extraer_datos_pdf, formatear_monto_prefijo, huella_archivo,
                             nombre_base_factura, pdfs_adjuntos)
from proveedores import buscar_proveedor, cargar_excel_proveedores
from reporter import (SECTORES_VALIDOS, _comprobante, clasificar_duplicado, clave_razon, obtener_indice_duplicados,
                      proveedor_confirma_recepcion, proveedor_sin_tarjeta, proveedores_con_tarjeta)

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

# 📍 El Excel se ubica directamente en la carpeta de entrada
EXCEL_VALIDACION = os.path.join(CARPETA_A, "Validacion_Lote.xlsx")
NUMEROS_INVALIDOS = ["SinNumero", "N/A", "S_N"]
# CUITs a nombre de los cuales tiene que estar emitida la factura (TELCOM y EUROSAT)
from pdf_rules import REGLAS_EXTRACCION as _R
CUITS_PROPIOS = {_R["cuit_propio"], _R["cuit_eurosat"]}


def controles_fiscales(datos, nombre_final, base_prov):
    """
    BUG-18 (SDD v4 §10.4): avisos que mandan la factura a REVISION.
    - El QR AFIP dice que el receptor es otro CUIT (factura emitida a otra empresa).
    - El CUIT del emisor no está en el maestro pero el nombre coincide con otro proveedor
      (posible CUIT mal leído o proveedor con dos CUIT).
    Devuelve la lista de avisos (vacía si todo está bien).
    """
    avisos = []
    receptor = "".join(ch for ch in str(datos.get("cuit_receptor") or "") if ch.isdigit())
    if receptor and len(receptor) == 11 and receptor not in CUITS_PROPIOS:
        avisos.append(f"Emitida a otro CUIT ({receptor}), no a TELCOM ni a EUROSAT")
    cuit = "".join(ch for ch in str(datos.get("cuit") or "") if ch.isdigit())
    if cuit and base_prov and cuit not in base_prov:
        otros = [c for c, d in base_prov.items() if d.get("nombre") == nombre_final]
        if otros:
            avisos.append(f"El CUIT {cuit} no está en el maestro; el nombre coincide con el CUIT {otros[0]}")
    return avisos
# BUG-13: un proveedor cuenta como "pagado con tarjeta" si al menos este porcentaje de sus
# facturas registradas (y al menos 2) fueron VISA. Por debajo, solo se avisa en Motivo.
PROPORCION_TARJETA_FUERTE = 0.8
_RX_TARJETA_ARCHIVO = re.compile(r"\b(visa|visacorpo|visa corpo|tarjeta)\b", re.IGNORECASE)
_RELLENO_REVISAR = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")


def evaluar_tarjeta(archivo, datos, cuit, nombre_proveedor, historial_tarjeta):
    """
    Decide si la factura se marca como VISA (Tarjeta = SI, autorizada directo, ADR-0014).
    BUG-13: antes bastaba con que el PDF dijera "visa" o "tarjeta" en cualquier parte
    (ej. medios de pago en el pie) y la factura salteaba la autorización del sector.
    Devuelve (es_tarjeta, nota). Solo hay SI con señal fuerte; las pistas débiles van a la nota.
    """
    if proveedor_sin_tarjeta(cuit, nombre_proveedor):
        return False, "Tarjeta: NO, el proveedor se paga por transferencia (config.PROVEEDORES_SIN_TARJETA)"
    if _RX_TARJETA_ARCHIVO.search(archivo):
        return True, "Tarjeta: el nombre del archivo indica VISA"
    visa, total = 0, 0
    for clave in (cuit, clave_razon(nombre_proveedor)):
        if clave and clave in historial_tarjeta:
            visa, total = historial_tarjeta[clave]
            break
    if visa >= 2 and visa / total >= PROPORCION_TARJETA_FUERTE:
        return True, f"Tarjeta: proveedor pagado con tarjeta ({visa} de {total} facturas)"
    if visa:
        return False, f"Tarjeta: revisar, el proveedor se pagó con tarjeta {visa} de {total} veces"
    if datos.get("es_tarjeta"):
        return False, "Tarjeta: revisar, el PDF menciona VISA o tarjeta"
    return False, ""

# ─── Excel de validación (MEJ-06): dos hojas ─────────────────────────────────
# "Revisar": lo único que hay que mirar o decidir. Lo que se edita acá manda.
# "Datos" (oculta): datos fiscales e informativos, la misma fila por Archivo_Original.
#   Se puede mostrar (clic derecho en la pestaña > Mostrar) para corregir algo puntual.
HOJA_REVISAR = "Revisar"
HOJA_DATOS = "Datos"
HOJA_LISTAS = "Listas"
DESTINOS = ["SECTOR", "DIRECTA", "VISA"]   # SECTOR: va a autorizar | DIRECTA: ya autorizada | VISA: tarjeta
COLUMNAS_REVISAR = [
    "Ver_PDF", "Acción", "Alerta", "Proveedor", "Comprobante", "Total", "Sector", "OC", "Destino",
    "Archivo_Original",
]
COLUMNAS_DATOS = [
    "Archivo_Original", "Empresa", "Tipo", "Nro_Comprobante", "Fecha_Emision", "Subtotal",
    "CUIT", "Punto_Venta", "Letra", "Neto", "IVA_21", "IVA_10_5", "IVA_27", "Otros_Impuestos",
    "Items_Detectados", "QR_AFIP", "Estado_Historial", "Motivo",
    "Mail_Remitente", "Enviar_Confirmacion",
    # Nombre_Previsto: cómo se va a llamar el archivo (el Paso 2 lo vuelve a armar con lo editado).
    # Nombre_Manual: completar solo para forzar otro nombre.
    "Nombre_Previsto", "Nombre_Manual",
    # Rutas extra separadas por coma (compatibilidad; lo normal es la carpeta ADJUNTOS).
    "Adjuntos_Extra",
]
_ORDEN_ACCION = {"REVISION": 0, "RECHAZAR": 1, "APROBAR": 2}
_COLORES_ACCION = {"REVISION": "FFF2CC", "RECHAZAR": "F8CBAD", "APROBAR": "E2EFDA"}


def _fila_base(archivo, link_formula):
    return {"Archivo_Original": archivo, "Ver_PDF": link_formula, "Destino": "SECTOR",
            "Enviar_Confirmacion": "NO"}


def _fila_rechazo(archivo, link_formula, motivo, mail_remitente=""):
    fila = _fila_base(archivo, link_formula)
    fila.update({
        "Empresa": "TELCOM VENTURES",
        "Proveedor": "NO FACTURA",
        "Sector": "GENERAL",
        "Tipo": "N/A",
        "Nro_Comprobante": "N/A",
        "Nombre_Previsto": "NO FACTURA",
        "Estado_Historial": "NO ES FACTURA / RECHAZAR",
        "Acción": "RECHAZAR",
        "Motivo": motivo,
        "Mail_Remitente": mail_remitente,
    })
    return fila


def _alerta(fila):
    """Junta en una sola celda lo que hay que mirar: estado del historial, motivos y adjuntos."""
    partes = []
    estado_h = fila.get("Estado_Historial") or ""
    if estado_h and estado_h != "NUEVA":
        partes.append(estado_h)
    if fila.get("Motivo"):
        partes.append(fila["Motivo"])
    adjuntos = pdfs_adjuntos(fila["Archivo_Original"])
    if adjuntos:
        partes.append(f"Adjuntos: {len(adjuntos)} PDF en {os.path.basename(carpeta_adjuntos(fila['Archivo_Original']))}")
    return " | ".join(partes)


def _escribir_hoja(ws, columnas, filas):
    ws.append(columnas)
    for fila in filas:
        ws.append([fila.get(c, "") if fila.get(c) is not None else "" for c in columnas])
    for celda in ws[1]:
        celda.font = Font(bold=True)


def _anchos(ws, maximo=50):
    for col in ws.columns:
        largo = 0
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            largo = max(largo, 10 if val.startswith("=HYPERLINK") else len(val))
        ws.column_dimensions[col[0].column_letter].width = min(max(largo + 2, 10), maximo)


def _formatear_revisar(ws, filas, hoja_listas):
    indices = {str(c.value).strip(): i for i, c in enumerate(ws[1], 1)}
    ultima = max(ws.max_row, 2)
    letra = {c: get_column_letter(i) for c, i in indices.items()}

    for r_idx in range(2, ws.max_row + 1):
        ws.cell(row=r_idx, column=indices["Ver_PDF"]).font = Font(color="0000FF", underline="single")
        ws.cell(row=r_idx, column=indices["Total"]).number_format = "#,##0.00"
        ws.cell(row=r_idx, column=indices["Archivo_Original"]).font = Font(color="808080")
        # BUG-13: la decisión de tarjeta se resalta para que alguien la mire antes del Paso 2
        if "Tarjeta:" in str(filas[r_idx - 2].get("Motivo") or ""):
            ws.cell(row=r_idx, column=indices["Destino"]).fill = _RELLENO_REVISAR

    listas = {
        "Acción": '"APROBAR,RECHAZAR,REVISION"',
        "Destino": '"' + ",".join(DESTINOS) + '"',
        "Sector": f"{hoja_listas.title}!$A$1:$A${hoja_listas.max_row}",
    }
    for col, formula in listas.items():
        dv = DataValidation(type="list", formula1=formula, allow_blank=False,
                            showErrorMessage=True, error="Elegí un valor de la lista.")
        ws.add_data_validation(dv)
        dv.add(f"{letra[col]}2:{letra[col]}{ultima}")

    # Color de fila según la Acción (sigue a la celda si el usuario la cambia)
    rango = f"A2:{get_column_letter(ws.max_column)}{ultima}"
    for accion, color in _COLORES_ACCION.items():
        ws.conditional_formatting.add(rango, FormulaRule(
            formula=[f'${letra["Acción"]}2="{accion}"'],
            fill=PatternFill(start_color=color, end_color=color, fill_type="solid")))

    _anchos(ws)
    ws.column_dimensions[letra["Alerta"]].width = 60
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    ws.freeze_panes = "C2"


def guardar_excel_validacion(ruta, filas):
    """Escribe Validacion_Lote.xlsx: hoja Revisar (ordenada por prioridad) + Datos y Listas ocultas."""
    for fila in filas:
        fila["Alerta"] = _alerta(fila)
        fila["Comprobante"] = f"{fila.get('Tipo') or ''} {fila.get('Nro_Comprobante') or ''}".strip()
    filas = sorted(filas, key=lambda f: (_ORDEN_ACCION.get(f.get("Acción"), 9),
                                         str(f.get("Proveedor") or ""), f["Archivo_Original"]))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = HOJA_REVISAR
    _escribir_hoja(ws, COLUMNAS_REVISAR, filas)

    ws_listas = wb.create_sheet(HOJA_LISTAS)
    for sector in sorted(set(SECTORES_VALIDOS) | {"GENERAL"} | {f.get("Sector") for f in filas if f.get("Sector")}):
        ws_listas.append([sector])
    ws_listas.sheet_state = "hidden"
    _formatear_revisar(ws, filas, ws_listas)

    ws_datos = wb.create_sheet(HOJA_DATOS)
    _escribir_hoja(ws_datos, COLUMNAS_DATOS, filas)
    _anchos(ws_datos)
    ws_datos.freeze_panes = "B2"
    ws_datos.sheet_state = "hidden"
    wb.active = 0
    wb.save(ruta)


def generar_excel_lote():
    print("Iniciando Preparación de Lote (Paso 1)...")

    if not os.path.exists(CARPETA_A):
        print(f"❌ La carpeta de entrada no existe: {CARPETA_A}")
        return

    archivos = sorted(f for f in os.listdir(CARPETA_A) if f.lower().endswith(".pdf"))
    if not archivos:
        print("📂 No hay facturas pendientes en la bandeja de entrada para procesar.")
        return

    if not esperar_archivo_libre(EXCEL_VALIDACION):
        print("❌ Cancelado: el Excel de validación sigue abierto.")
        return

    print("📥 Cargando bases de proveedores, sectores e historial...")
    base_prov = cargar_excel_proveedores(ARCHIVO_PROVEEDORES)
    indice_historial = obtener_indice_duplicados(REPORTE_MAESTRO_HTML)
    historial_tarjeta = proveedores_con_tarjeta()
    print(f"🛡️ Historial cargado: {len(indice_historial)} comprobantes registrados previamente.")
    remitentes = podar_remitentes(archivos)
    if remitentes:
        print(f"📧 Remitentes de Outlook conocidos para {len(remitentes)} PDF(s).")

    datos_excel = []
    datos_lote = {}
    vistos_en_lote = []   # comprobantes de este lote, mismo formato que el índice del historial

    for archivo in archivos:
        ruta_completa = os.path.join(CARPETA_A, archivo)
        ruta_abs = os.path.abspath(ruta_completa)
        link_formula = f'=HYPERLINK("{ruta_abs}", "Ver PDF")'
        url_pdf = "file:///" + ruta_abs.replace("\\", "/")
        print(f"  Analizando: {archivo}")
        print(f"   └─ Link al PDF: {url_pdf}")

        mail_remitente = limpiar_mail(remitentes.get(archivo, ""))
        sha256 = huella_archivo(ruta_completa)
        exito, datos = extraer_datos_pdf(ruta_completa, remitente=mail_remitente)

        # ─── CASO 1: NO ES FACTURA O ES CATÁLOGO (>3 PÁGS) ────────────────
        if not exito:
            print(f"  ⚠️ Documento no válido/descartado ({datos}). Marcando para RECHAZAR.")
            datos_excel.append(_fila_rechazo(archivo, link_formula, str(datos), mail_remitente))
            continue

        # ─── CASO 2: DOCUMENTO VÁLIDO -> BUSCAR PROVEEDOR ─────────────────
        nombre_final, sector, es_lista_negra = buscar_proveedor(datos["cuit"], datos["razon_social"], base_prov)

        tipo_str = datos["tipo"] or "FC"
        nro_str = str(datos["numero"] or "S_N").strip()

        # BUG-01: el mes sale de la fecha de emisión (nombre_base_factura)
        sector_str = sector if sector else "GENERAL"

        oc_extraida_limpia = str(datos.get("oc_extraida", "")).strip()
        if oc_extraida_limpia.endswith('.0'):
            oc_extraida_limpia = oc_extraida_limpia[:-2]

        es_tarjeta, nota_tarjeta = evaluar_tarjeta(archivo, datos, datos.get("cuit", ""), nombre_final, historial_tarjeta)
        prefijo_tarjeta = "(VISA CORPO) " if es_tarjeta else ""
        prefijo_monto = (formatear_monto_prefijo(datos.get("total")) + " ") if (es_tarjeta and formatear_monto_prefijo(datos.get("total"))) else ""
        es_eurosat = datos.get("es_eurosat", False)
        empresa_str = "EUROSAT" if es_eurosat else "TELCOM VENTURES"
        prefijo_empresa = "(EUROSAT) " if es_eurosat else ""

        nombre_sugerido = prefijo_monto + prefijo_tarjeta + prefijo_empresa + nombre_base_factura(
            datos.get("fecha_emision"), nombre_final, tipo_str, nro_str, sector_str, oc_extraida_limpia)

        # ─── CASO 3: DETECCIÓN DE DUPLICADAS (HISTORIAL + EN MISMO LOTE) ──
        # BUG-10: clave canónica CUIT + tipo + letra + punto de venta + número, y huella del PDF.
        razon_limpia = re.sub(r'^(\([^)]+\)\s*)+', '', nombre_final).strip().upper()
        numero_valido = nro_str not in NUMEROS_INVALIDOS
        comprobante = {"rs": razon_limpia, "nro": nro_str if numero_valido else "", "tipo": tipo_str,
                       "cuit": datos.get("cuit", ""), "pv": datos.get("punto_venta", ""),
                       "letra": datos.get("letra", ""), "sha256": sha256}

        nivel_h, origen_h = clasificar_duplicado(comprobante, indice_historial)
        nivel_l, origen_l = (None, None) if nivel_h == "seguro" else clasificar_duplicado(comprobante, vistos_en_lote)
        es_duplicada_historico = nivel_h == "seguro"
        es_duplicada_lote = nivel_l == "seguro"
        es_posible_duplicada = not (es_duplicada_historico or es_duplicada_lote) and "posible" in (nivel_h, nivel_l)
        origen_duplicado = origen_h if nivel_h else origen_l
        vistos_en_lote.append(_comprobante(**comprobante, origen=f"este lote ({archivo})"))

        fila = _fila_base(archivo, link_formula)
        fila.update({
            "Empresa": empresa_str,
            "Proveedor": nombre_final,
            "Sector": sector_str,
            "Tipo": tipo_str,
            "Nro_Comprobante": nro_str,
            "Fecha_Emision": datos.get("fecha_emision", ""),
            "Subtotal": datos.get("subtotal", ""),
            "Total": datos.get("total"),
            "OC": oc_extraida_limpia,
            "Destino": "VISA" if es_tarjeta else "SECTOR",
            "CUIT": datos.get("cuit", ""),
            "Punto_Venta": datos.get("punto_venta", ""),
            "Letra": datos.get("letra", ""),
            "Neto": datos.get("neto"),
            "IVA_21": datos.get("iva_21"),
            "IVA_10_5": datos.get("iva_105"),
            "IVA_27": datos.get("iva_27"),
            "Otros_Impuestos": datos.get("otros_impuestos"),
            "Items_Detectados": len(datos.get("items", [])),
            "QR_AFIP": "SI" if datos.get("qr_afip") else "NO",
            "Mail_Remitente": mail_remitente,
            "Enviar_Confirmacion": "SI" if (mail_remitente and proveedor_confirma_recepcion(
                datos.get("cuit", ""), nombre_final)) else "NO",
        })

        if es_duplicada_historico:
            print(f"  🛑 DUPLICADA EN HISTORIAL: {nombre_final} {nro_str} ya fue procesada ({origen_duplicado}).")
            fila.update({"Nombre_Previsto": f"{nombre_sugerido} [DUPLICADA HISTORIAL]",
                         "Estado_Historial": "YA PROCESADA (HISTORIAL)", "Acción": "RECHAZAR",
                         "Motivo": f"Duplicada: {origen_duplicado}"})
        elif es_posible_duplicada:
            print(f"  ⚠️ POSIBLE DUPLICADA: {nombre_final} {nro_str} se parece a {origen_duplicado}. A revisión.")
            fila.update({"Nombre_Previsto": nombre_sugerido, "Estado_Historial": "POSIBLE DUPLICADA",
                         "Acción": "REVISION", "Motivo": f"Posible duplicado: {origen_duplicado}"})
        elif es_duplicada_lote:
            print(f"  🛑 DUPLICADA EN LOTE: {nombre_final} {nro_str} aparece varias veces en la misma carpeta.")
            fila.update({"Nombre_Previsto": f"{nombre_sugerido} [DUPLICADA EN LOTE]",
                         "Estado_Historial": "DUPLICADA EN MISMO LOTE", "Acción": "RECHAZAR"})
        else:
            fila.update({"Nombre_Previsto": nombre_sugerido, "Estado_Historial": "NUEVA",
                         "Acción": "RECHAZAR" if es_lista_negra else "APROBAR",
                         "Motivo": "PROVEEDOR EN LISTA NEGRA" if es_lista_negra else ""})

        avisos = controles_fiscales(datos, nombre_final, base_prov)
        if avisos and fila["Acción"] == "APROBAR":
            fila["Acción"] = "REVISION"
        for nota in avisos + ([nota_tarjeta] if nota_tarjeta else []):
            fila["Motivo"] = f"{fila['Motivo']} | {nota}" if fila.get("Motivo") else nota
        datos_excel.append(fila)
        datos_lote[archivo] = {k: datos.get(k) for k in
                               ("cuit", "fecha_emision", "subtotal", "neto", "iva_21", "iva_105", "iva_27",
                                "otros_impuestos", "total", "items", "qr_afip", "cae", "punto_venta", "letra")}
        datos_lote[archivo]["remitente"] = mail_remitente
        datos_lote[archivo]["sha256"] = sha256

    try:
        os.makedirs(CARPETA_ADJUNTOS, exist_ok=True)
        guardar_excel_validacion(EXCEL_VALIDACION, datos_excel)
        guardar_json(LOTE_DATOS_PATH, datos_lote)

        print("\n✅ ¡Lote generado con éxito!")
        print(f"👉 Excel generado en: '{EXCEL_VALIDACION}'")
        print("👉 Hoja 'Revisar': arriba están las filas a mirar (amarillo = REVISION, rojo = RECHAZAR).")
        print("👉 Cambiá Acción, Sector, OC o Destino (SECTOR / DIRECTA / VISA) si hace falta, guardá y cerrá.")
        print(f"👉 PDF extra para una factura: dejalos en {os.path.join(CARPETA_ADJUNTOS, '<nombre del PDF sin .pdf>')}")
        print("👉 Luego, ejecuta el Paso 2 (Aplicar Lote).")
    except Exception as e:
        print(f"❌ Error al guardar el Excel: {e}")


if __name__ == "__main__":
    from estado import iniciar_log_auditoria
    iniciar_log_auditoria("paso1_preparar_lote")
    generar_excel_lote()
    input("\nPresiona ENTER para salir...")
