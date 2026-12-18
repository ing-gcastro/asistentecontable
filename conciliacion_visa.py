# -*- coding: utf-8 -*-
"""
conciliacion_visa.py — Conciliación Bancaria Mensual de Tarjetas VISA
Procesa los resúmenes bancarios (Santander Río y Banco Galicia) y las facturas en PDF
de la carpeta del mes, generando una planilla Excel editable con fórmulas activas.
"""

import os
import sys
import re
import argparse
import datetime
from pathlib import Path
import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Importar configuración del proyecto si está disponible
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "Proyecto_facturas_v2"))
try:
    import config
    CARPETA_RESUMENES_VISA_DEFAULT = getattr(config, "CARPETA_RESUMENES_VISA", r"\\10.10.10.210\AyF_Trabajoadistancia\Contabilidad\RESUMENES VISA")
except Exception:
    CARPETA_RESUMENES_VISA_DEFAULT = r"\\10.10.10.210\AyF_Trabajoadistancia\Contabilidad\RESUMENES VISA"


GASTOS_IMPUESTOS_A_IGNORAR = [
    'COMI.MANT', 'COMISION MANT', 'COMISIÓN MANT', 'MANT.MENSUAL', 'MANT DE CTA',
    'DB IVA', 'IVA $ RESP INSC', 'PERCEP.IVA', 'RG2408', 'RG 2408',
    'IIBB PERCEP', 'PERCEP-CABA', 'DB.RG', 'RG 5617', 'RG5617', 'IMPUESTO PAIS'
]


def es_gasto_fijo_o_impuesto(texto):
    """
    Identifica si una línea del resumen bancario corresponde a comisiones,
    mantenimiento o impuestos que no requieren comprobante de compra.
    """
    t = str(texto).upper()
    return any(k.upper() in t for k in GASTOS_IMPUESTOS_A_IGNORAR)


def inferir_proveedor(ref):
    """
    Deduce la Razón Social o nombre del proveedor a partir del texto de la referencia.
    """
    r = str(ref).upper()
    mapeo = [
        ('CAMINO PQUE B AY', 'CAMINO DEL BUEN AYRE (CEAMSE)'),
        ('RUTAS SUR ATLANT', 'RUTAS AL SUR S.A.'),
        ('AUTOPISTAS URBAN', 'AUTOPISTAS URBANAS S.A. (AUSA)'),
        ('CORREDORES VIALE', 'CORREDORES VIALES S.A.'),
        ('AUTOVIA DEL MERC', 'AUTOVIA DEL MERCOSUR S.A.'),
        ('AUBASA', 'AUTOPISTAS DE BUENOS AIRES (AUBASA) SA'),
        ('AUTOPISTA DEL OE', 'GRUPO CONCESIONARIO DEL OESTE S.A.'),
        ('AUTOPISTAS DEL S', 'AUTOPISTAS DEL SOL S.A.'),
        ('PAXAPOGA', 'PAXAPOGA'),
        ('TELEPEAJE PLUS', 'TELEPEAJE PLUS'),
        ('TELEPEAJE EZE', 'TELEPEAJE EZEIZA'),
        ('TELEPEAJE', 'TELEPEAJE'),
        ('DISNEY', 'DISNEY PLUS'),
        ('CORREOOFICIAL', 'CORREO OFICIAL'),
        ('VISTAGE', 'VISTAGE SA'),
        ('PROSEGUR', 'PROSEGUR'),
        ('TECNOFAST', 'TECNOFAST'),
        ('TELECENTRO', 'TELECENTRO SA'),
        ('ADT', 'ADT SECURITY SERVICES S.A.'),
        ('DIRECTV', 'DIRECTV'),
        ('PERSONAL', 'PERSONAL (TELECOM ARGENTINA S.A.)'),
        ('BATCHGEO', 'BATCHGEO'),
        ('DHLEXPRESS', 'DHL EXPRESS ARGENTINA'),
        ('EMUBI', 'EMUBI'),
        ('TEAMVIEWER', 'TEAMVIEWER GERMANY GMBH'),
        ('GITHUB', 'GITHUB, INC.'),
        ('MICROSOFT', 'MICROSOFT')
    ]
    for k, prov in mapeo:
        if k in r:
            return prov
    limpio = re.sub(r'\b\d{11,}\b', '', ref)
    return limpio.strip()


def normalizar_importe(val):
    """
    Convierte una representación de importe a float, soportando tanto formato
    latino (1.425,50) como anglosajón (1,425.50) y simples (10016,39 / 99.00).
    """
    if val is None:
        return None
    val_str = str(val).strip()
    # Signo: "-1.234,56", "1.234,56-" o "(1.234,56)" son créditos/devoluciones (antes se perdía el signo)
    negativo = val_str.startswith('-') or val_str.endswith('-') or (val_str.startswith('(') and val_str.endswith(')'))
    val_str = re.sub(r'[^0-9\.,]', '', val_str)
    if not val_str:
        return None
    if ',' in val_str and '.' in val_str:
        if val_str.rfind(',') > val_str.rfind('.'):
            # Latino: 1.425,50
            val_str = val_str.replace('.', '').replace(',', '.')
        else:
            # Anglosajón: 1,425.50
            val_str = val_str.replace(',', '')
    elif ',' in val_str:
        val_str = val_str.replace(',', '.')
    elif val_str.count('.') > 1 or (val_str.count('.') == 1 and len(val_str.split('.')[-1]) == 3):
        # "1.425" o "12.345.678": punto de miles (mismo criterio que procesador_core.parsear_monto)
        val_str = val_str.replace('.', '')
    try:
        valor = float(val_str)
    except Exception:
        return None
    return -valor if negativo else valor


# ─── PARSER SANTANDER RÍO ─────────────────────────────────────────────────────

def parsear_resumen_santander(pdf_path):
    """
    Parsea el PDF del resumen de Santander Río (Visa Super Pyme).
    Retorna lista de diccionarios con movimientos.
    """
    months_map = {
        'enero': '01', 'febrer': '02', 'febrero': '02', 'marzo': '03', 'abril': '04',
        'mayo': '05', 'junio': '06', 'julio': '07', 'agosto': '08', 'setiem': '09',
        'septiem': '09', 'octubr': '10', 'octubre': '10', 'noviem': '11', 'diciem': '12'
    }
    movimientos = []
    current_year = str(datetime.datetime.now().year)
    current_month = "09"

    ignorar_frases = [
        'SU PAGO EN PESOS', 'SU PAGO EN USD', 'SALDO ANTERIOR', 'Total Consumos',
        'TNA', 'LIMITES:', 'EL PRESENTE', 'PLAZA ALEMANIA', 'TELCOM', 'AV CORDOBA',
        'CAPITAL', 'CAP.FEDERAL', 'Cierre', 'Prox.', 'Sucursal:', 'Grupo:',
        'Fecha Comprobante', 'Santander', 'RESUMEN', 'VISA', 'SALDO ACTUAL',
        'PAGO MINIMO', 'AT:', '______', 'Los intereses', 'USTED DISPONE'
    ]

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue
            lines = text.split('\n')
            for line in lines:
                if any(k in line for k in ignorar_frases) or es_gasto_fijo_o_impuesto(line):
                    continue

                # Detectar cambio de mes (ej: '26 Agosto  21' o '26 Setiem. 01')
                m_month = re.search(r'(\d{2})\s+([A-Za-z]+)\.?\s+(\d{1,2})', line)
                if m_month:
                    y_short, m_name, d_str = m_month.groups()
                    current_year = '20' + y_short
                    for k, v in months_map.items():
                        if k in m_name.lower():
                            current_month = v
                            break
                    day_str = d_str.zfill(2)
                    rest = line[m_month.end():]
                else:
                    m_day = re.search(r'^\s*(\d{1,2})\s+', line)
                    if m_day:
                        day_str = m_day.group(1).zfill(2)
                        rest = line[m_day.end():]
                    else:
                        continue

                date_formatted = f'{day_str}/{current_month}/{current_year}'

                # Buscar importes con coma decimal al final de la línea
                amts = re.findall(r'(\d{1,3}(?:\.\d{3})*,\d{2})', rest)
                if not amts:
                    continue

                # Comprobante: número de 6 dígitos
                m_comp = re.search(r'^\s*(\d{6})\s*(?:\*|K)?\s*', rest)
                if m_comp:
                    comprobante = m_comp.group(1)
                    rest_ref = rest[m_comp.end():]
                else:
                    comprobante = ''
                    rest_ref = rest.strip()

                amt_str = amts[-1]
                ref = rest_ref
                for a in amts:
                    ref = ref.replace(a, '')
                ref = re.sub(r'\s+', ' ', ref).strip()

                # Omitir comisiones o impuestos bancarios
                if es_gasto_fijo_o_impuesto(ref):
                    continue

                pesos = normalizar_importe(amt_str)

                movimientos.append({
                    'Fecha': date_formatted,
                    'Referencia': ref,
                    'nro comprobante': comprobante,
                    'Pesos': pesos,
                    'Dolares': None,
                    'PROVEEDOR': inferir_proveedor(ref),
                    'numero de factura': '',
                    'Monto total': None,
                    'matched': False
                })

    return movimientos


# ─── PARSER BANCO GALICIA ─────────────────────────────────────────────────────

def parsear_resumen_galicia(pdf_path):
    """
    Parsea el PDF del resumen de Banco Galicia (Visa Business).
    Retorna lista de diccionarios con movimientos en Pesos y USD.
    """
    movimientos = []
    ignorar_frases = [
        'SALDO ANTERIOR', 'SU PAGO EN PESOS', 'SU PAGO EN USD', 'Total Consumos',
        'TOTAL A PAGAR', 'Cuotas a vencer', 'Las nuevas comisiones', 'TASAS',
        'CONSOLIDADO', 'DETALLE DEL CONSUMO', 'FECHA REFERENCIA', 'PAGO MINIMO'
    ]

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue
            lines = text.split('\n')
            for line in lines:
                if any(k in line for k in ignorar_frases) or es_gasto_fijo_o_impuesto(line):
                    continue

                m_date = re.match(r'^\s*(\d{2})-(\d{2})-(\d{2})\s+(.*)$', line)
                if not m_date:
                    continue

                d, m, y, rest = m_date.groups()
                date_formatted = f'{d}/{m}/20{y}'

                # 1. Caso Dólares: 'USD <amt> <comprobante> <amt>'
                m_usd = re.search(r'USD\s+([\d\.,]+)\s+(\d{6})\s+([\d\.,]+)\s*$', rest)
                if m_usd:
                    usd_amt = normalizar_importe(m_usd.group(3))
                    comp = m_usd.group(2)
                    ref = rest[:m_usd.start()].strip()
                    ref = re.sub(r'^[FK\*]\s*', '', ref).strip()
                    if es_gasto_fijo_o_impuesto(ref):
                        continue
                    movimientos.append({
                        'Fecha': date_formatted,
                        'Referencia': ref,
                        'nro comprobante': comp,
                        'Pesos': None,
                        'Dolares': usd_amt,
                        'PROVEEDOR': inferir_proveedor(ref),
                        'numero de factura': '',
                        'Monto total': None,
                        'matched': False
                    })
                    continue

                # 2. Caso Pesos compra con comprobante de 6 dígitos
                m_comp_amt = re.search(r'(\d{6})\s+([\d\.,]+)\s*$', rest)
                if m_comp_amt:
                    comp = m_comp_amt.group(1)
                    amt_str = m_comp_amt.group(2)
                    pesos = normalizar_importe(amt_str)
                    ref = rest[:m_comp_amt.start()].strip()
                    ref = re.sub(r'\s+\d{2}/\d{2}$', '', ref)  # quita cuotas ej. 03/12
                    ref = re.sub(r'^[FK\*]\s*', '', ref).strip()
                    if es_gasto_fijo_o_impuesto(ref):
                        continue
                    movimientos.append({
                        'Fecha': date_formatted,
                        'Referencia': ref,
                        'nro comprobante': comp,
                        'Pesos': pesos,
                        'Dolares': None,
                        'PROVEEDOR': inferir_proveedor(ref),
                        'numero de factura': '',
                        'Monto total': None,
                        'matched': False
                    })
                    continue

                # 3. Comisiones, impuestos y percepciones (se omiten por pedido contable)
                m_tax = re.search(r'([\d\.,]+)\s*$', rest)
                if m_tax:
                    amt_str = m_tax.group(1)
                    pesos = normalizar_importe(amt_str)
                    amts = re.findall(r'(\d{1,3}(?:\.\d{3})*,\d{2})', rest)
                    ref = rest
                    for a in amts:
                        ref = ref.replace(a, '')
                    ref = re.sub(r'\s+', ' ', ref).strip()
                    ref = re.sub(r'^[FK\*]\s*', '', ref).strip()

                    # Omitir si es comisión o impuesto
                    if es_gasto_fijo_o_impuesto(ref):
                        continue

                    movimientos.append({
                        'Fecha': date_formatted,
                        'Referencia': ref,
                        'nro comprobante': '',
                        'Pesos': pesos,
                        'Dolares': None,
                        'PROVEEDOR': inferir_proveedor(ref),
                        'numero de factura': '',
                        'Monto total': None,
                        'matched': False
                    })

    return movimientos


# ─── PARSER FACTURAS PDF ──────────────────────────────────────────────────────

def parsear_factura(pdf_path):
    """
    Extrae número de factura, importe total, fecha y proveedor de una factura PDF.
    """
    fn = os.path.basename(pdf_path)
    inv_num = ''
    amt = None
    moneda = 'ARS'
    fecha = ''
    proveedor = ''

    try:
        with pdfplumber.open(pdf_path) as pdf:
            text = '\n'.join([p.extract_text() or '' for p in pdf.pages])
    except Exception as e:
        print(f"[AVISO] No se pudo leer {fn}: {e}")
        text = ''

    # 1. Número de comprobante: buscar patrón 00050-05482674, 0840-00708127, etc.
    m_full = re.search(r'\b(\d{4,5}[-\s]\d{6,8})\b', text)
    if m_full:
        inv_num = m_full.group(1).replace(' ', '')
    else:
        # En el nombre de archivo (ej: 'FC 5482674')
        m_fn = re.search(r'(?:FC|NC)\s*(\d+)', fn, re.IGNORECASE)
        if m_fn:
            inv_num = m_fn.group(1)
        else:
            m_digits = re.search(r'\b(\d{6,8})\b', fn)
            if m_digits:
                inv_num = m_digits.group(1)

    # 2. Importe total
    for line in text.split('\n'):
        # AUSA
        if '1er Vencimiento' in line:
            m = re.findall(r'\b\d{1,3}(?:\.\d{3})*,\d{2}\b', line)
            if m:
                amt = normalizar_importe(m[0])
        # Autopistas del Sol
        elif 'Esta liquidación vence' in line or 'Esta liquidaci' in line:
            m = re.findall(r'\b\d{1,3}(?:\.\d{3})*,\d{2}\b', line)
            if m:
                amt = normalizar_importe(m[0])
        # TOTAL A PAGAR estándar
        elif 'TOTAL A PAGAR' in line.upper():
            m = re.findall(r'\b\d{1,3}(?:\.\d{3})*,\d{2}\b|\b\d+,\d{2}\b', line)
            if m:
                amt = normalizar_importe(m[0])
        # TOTAL: al final
        elif 'TOTAL:' in line.upper() and amt is None:
            m = re.findall(r'\b\d{1,3}(?:\.\d{3})*,\d{2}\b|\b\d+,\d{2}\b', line)
            if m:
                amt = normalizar_importe(m[0])
        elif 'TOTAL USD' in line.upper() or 'TOTAL $USD' in line.upper():
            m = re.findall(r'(\d{1,3}(?:\.\d{3})*,\d{2}|\d+\.\d{2})', line)
            if m:
                amt = normalizar_importe(m[0])
                moneda = 'USD'
    if re.search(r'\bMoneda\s*:?\s*(?:USD|D[OÓ]LAR)', text, re.IGNORECASE):
        moneda = 'USD'


    # 3. Proveedor / Razón Social identificado
    m_prov_fn = re.search(r'\([^\)]+\)\s*\([^\)]+\)\s*([^\(]+?)\s+(?:FC|NC|\d{5,})', fn, re.IGNORECASE)
    if m_prov_fn:
        proveedor = m_prov_fn.group(1).strip()
    else:
        proveedores_comunes = [
            'AUBASA', 'AUTOPISTAS DEL SOL', 'AUTOPISTAS URBANAS', 'AUTOVIA DEL MERCOSUR',
            'GRUPO CONCESIONARIO DEL OESTE', 'ADT', 'TELECENTRO', 'VISTAGE', 'PERSONAL',
            'DIRECTV', 'DISNEY', 'BATCHGEO', 'GITHUB', 'MICROSOFT', 'PROSEGUR', 'WEINSTOCK'
        ]
        for p in proveedores_comunes:
            if p in fn.upper() or p in text.upper():
                proveedor = p
                break
    if not proveedor:
        proveedor = fn.replace('.pdf', '')

    # 4. Fecha de emisión
    m_fecha = re.search(r'Fecha(?:\s*de\s*Emisi[oó]n)?[:\s]+(\d{2}/\d{2}/\d{4}|\d{2}-\d{2}-\d{4})', text, re.IGNORECASE)
    if m_fecha:
        fecha = m_fecha.group(1).replace('-', '/')

    return {
        'filename': fn,
        'path': pdf_path,
        'inv_num': inv_num,
        'amount': amt,
        'moneda': moneda,
        'proveedor': proveedor,
        'fecha': fecha,
        'matched': False
    }


# ─── MOTOR DE CONCILIACIÓN ────────────────────────────────────────────────────

def conciliar_movimientos(movimientos, facturas):
    """
    Asocia comprobantes de factura con los movimientos del resumen.
    1. Coincidencia por importe exacto + proveedor en referencia.
    2. Coincidencia por importe exacto único.
    """
    # Normalizar palabras clave de proveedores para cruce
    alias = {
        'AUBASA': ['AUBASA'],
        'AUTOPISTAS DEL SOL': ['AUTOPISTAS DEL S', 'AUTOPISTA DEL SOL', 'DEL SOL', 'AUSOL'],
        'AUTOPISTAS URBANAS': ['AUTOPISTAS URBAN', 'AUSA', 'URBANAS'],
        'AUTOVIA DEL MERCOSUR': ['AUTOVIA DEL MERC', 'AUTOVIA', 'MERCOSUR'],
        'GRUPO CONCESIONARIO DEL OESTE': ['AUTOPISTA DEL OE', 'GRUPO CONCESIONARIO', 'OESTE', 'GCO'],
        'DISNEY': ['DISNEY'],
        'VISTAGE': ['VISTAGE'],
        'PROSEGUR': ['PROSEGUR'],
        'TELECENTRO': ['TELECENTRO'],
        'ADT': ['ADT'],
        'DIRECTV': ['DIRECTV'],
        'PERSONAL': ['PERSONAL'],
        'BATCHGEO': ['BATCHGEO'],
        'GITHUB': ['GITHUB'],
        'MICROSOFT': ['MICROSOFT']
    }

    def _moneda(mov):
        return 'ARS' if mov.get('Pesos') is not None else 'USD'

    def _misma_moneda(fac, mov):
        # BUG-19: antes un cargo en USD podía conciliarse con una factura en pesos del mismo número
        return fac.get('moneda', 'ARS') == _moneda(mov)

    def _menciona(ref, kw):
        return re.search(r'(?<![A-Z0-9])' + re.escape(kw.upper()) + r'(?![A-Z0-9])', ref) is not None

    # PASO 1: Matcheo estricto (Importe + Proveedor)
    for mov in movimientos:
        if mov.get('matched'):
            continue
        m_amt = mov['Pesos'] if mov['Pesos'] is not None else mov['Dolares']
        if m_amt is None or m_amt == 0:
            continue

        ref_upper = mov['Referencia'].upper()

        for fac in facturas:
            if fac['matched'] or fac['amount'] is None or not _misma_moneda(fac, mov):
                continue

            # Verificar importe (tolerancia de 5 centavos)
            if abs(fac['amount'] - m_amt) <= 0.05:
                # Verificar si coincide el proveedor
                prov = fac['proveedor'].upper()
                keywords = alias.get(prov, [prov])
                if any(_menciona(ref_upper, kw) for kw in keywords):
                    mov['PROVEEDOR'] = fac['proveedor'] or mov['PROVEEDOR']
                    mov['numero de factura'] = fac['inv_num']
                    mov['Monto total'] = fac['amount']
                    mov['matched'] = True
                    fac['matched'] = True
                    break

    # PASO 2: Matcheo por importe exacto si hay única opción disponible
    for mov in movimientos:
        if mov.get('matched'):
            continue
        m_amt = mov['Pesos'] if mov['Pesos'] is not None else mov['Dolares']
        if m_amt is None or m_amt == 0:
            continue

        candidatas = [f for f in facturas if not f['matched'] and f['amount'] is not None
                      and _misma_moneda(f, mov) and abs(f['amount'] - m_amt) <= 0.05]
        if len(candidatas) == 1:
            fac = candidatas[0]
            mov['PROVEEDOR'] = fac['proveedor'] or mov['PROVEEDOR']
            mov['numero de factura'] = fac['inv_num']
            mov['Monto total'] = fac['amount']
            mov['matched'] = True
            fac['matched'] = True


# ─── GENERACIÓN DE EXCEL CON OPENPYXL ─────────────────────────────────────────

def aplicar_estilos_hoja(ws, movimientos, nombre_banco):
    """
    Formatea una pestaña de banco con encabezados, fórmulas, formatos numéricos y anchos.
    """
    color_banco = "1B365D" if "Santander" in nombre_banco else "0F4C81"

    # Fuentes y estilos
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color=color_banco, end_color=color_banco, fill_type="solid")
    font_data = Font(name="Calibri", size=10)
    font_bold = Font(name="Calibri", size=10, bold=True)
    fill_total = PatternFill(start_color="F2F4F7", end_color="F2F4F7", fill_type="solid")

    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    total_border = Border(
        top=Side(style='thin', color='000000'),
        bottom=Side(style='double', color='000000')
    )

    columnas = [
        "Fecha", "Referencia", "nro comprobante", "Pesos",
        "Dolares", "PROVEEDOR", "numero de factura", "Monto total", "Diferencia"
    ]

    # Escribir encabezados
    ws.append(columnas)
    for col_idx in range(1, len(columnas) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.row_dimensions[1].height = 26

    # Escribir datos
    for idx, mov in enumerate(movimientos, start=2):
        # Fórmula activa para Diferencia (Columna I)
        # Diferencia = Resumen - Monto total
        # Si hay pesos: D - H; si hay dólares: E - H
        formula_dif = f'=IF(D{idx}<>"", D{idx}-IF(H{idx}<>"", H{idx}, 0), IF(E{idx}<>"", E{idx}-IF(H{idx}<>"", H{idx}, 0), -IF(H{idx}<>"", H{idx}, 0)))'

        row_vals = [
            mov['Fecha'],
            mov['Referencia'],
            mov['nro comprobante'],
            mov['Pesos'],
            mov['Dolares'],
            mov.get('PROVEEDOR') or '',
            mov['numero de factura'],
            mov['Monto total'],
            formula_dif
        ]
        ws.append(row_vals)

        # Formatos por celda
        ws.cell(row=idx, column=1).alignment = Alignment(horizontal="center")
        ws.cell(row=idx, column=2).alignment = Alignment(horizontal="left")
        ws.cell(row=idx, column=3).alignment = Alignment(horizontal="center")

        cell_pesos = ws.cell(row=idx, column=4)
        cell_pesos.number_format = '"$ "#,##0.00;[Red]("$ "#,##0.00);"-"'
        cell_pesos.alignment = Alignment(horizontal="right")

        cell_usd = ws.cell(row=idx, column=5)
        cell_usd.number_format = '"U$S "#,##0.00;[Red]("U$S "#,##0.00);"-"'
        cell_usd.alignment = Alignment(horizontal="right")

        ws.cell(row=idx, column=6).alignment = Alignment(horizontal="left")
        ws.cell(row=idx, column=7).alignment = Alignment(horizontal="center")

        cell_fc = ws.cell(row=idx, column=8)
        cell_fc.number_format = '"$ "#,##0.00;[Red]("$ "#,##0.00);"-"'
        cell_fc.alignment = Alignment(horizontal="right")

        cell_dif = ws.cell(row=idx, column=9)
        cell_dif.number_format = '"$ "#,##0.00;[Red]("$ "#,##0.00);"-"'
        cell_dif.alignment = Alignment(horizontal="right")

        for col_idx in range(1, 10):
            cell = ws.cell(row=idx, column=col_idx)
            cell.font = font_data
            cell.border = thin_border

    # Fila de Totales
    total_row = len(movimientos) + 2
    if len(movimientos) > 0:
        ws.cell(row=total_row, column=1, value="")
        cell_lbl = ws.cell(row=total_row, column=2, value="TOTAL GENERAL")
        cell_lbl.font = font_bold
        cell_lbl.alignment = Alignment(horizontal="right")

        ws.cell(row=total_row, column=3, value="")

        # Suma Pesos
        c_p = ws.cell(row=total_row, column=4, value=f"=SUM(D2:D{total_row-1})")
        c_p.number_format = '"$ "#,##0.00;[Red]("$ "#,##0.00);"-"'
        c_p.font = font_bold

        # Suma Dólares
        c_u = ws.cell(row=total_row, column=5, value=f"=SUM(E2:E{total_row-1})")
        c_u.number_format = '"U$S "#,##0.00;[Red]("U$S "#,##0.00);"-"'
        c_u.font = font_bold

        ws.cell(row=total_row, column=6, value="")
        ws.cell(row=total_row, column=7, value="")

        # Suma Facturas
        c_f = ws.cell(row=total_row, column=8, value=f"=SUM(H2:H{total_row-1})")
        c_f.number_format = '"$ "#,##0.00;[Red]("$ "#,##0.00);"-"'
        c_f.font = font_bold

        # Suma Diferencias
        c_d = ws.cell(row=total_row, column=9, value=f"=SUM(I2:I{total_row-1})")
        c_d.number_format = '"$ "#,##0.00;[Red]("$ "#,##0.00);"-"'
        c_d.font = font_bold

        for col_idx in range(1, 10):
            c = ws.cell(row=total_row, column=col_idx)
            c.border = total_border
            c.fill = fill_total

    # Autoajustar ancho de columnas
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val_str = str(cell.value or '')
            if val_str.startswith('='):
                val_str = "123,456.78"
            max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 3, 14)

    ws.column_dimensions['B'].width = 38  # Referencia amplia
    ws.column_dimensions['F'].width = 34  # PROVEEDOR
    ws.column_dimensions['G'].width = 18  # Nro factura
    ws.column_dimensions['H'].width = 16  # Monto total
    ws.column_dimensions['I'].width = 16  # Diferencia


def aplicar_estilos_pendientes(ws, facturas_pendientes):
    """
    Formatea la pestaña de facturas no conciliadas en el resumen.
    """
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="5A6B7C", end_color="5A6B7C", fill_type="solid")
    font_data = Font(name="Calibri", size=10)
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9')
    )

    columnas = ["Fecha", "PROVEEDOR", "numero de factura", "Monto total", "Archivo PDF", "Observación"]
    ws.append(columnas)
    for col_idx in range(1, len(columnas) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[1].height = 24

    for idx, fac in enumerate(facturas_pendientes, start=2):
        row_vals = [
            fac.get('fecha') or "",
            fac.get('proveedor') or "",
            fac.get('inv_num') or "",
            fac.get('amount') or 0.0,
            fac.get('filename') or "",
            "Factura en carpeta sin movimiento en resumen (posible próximo mes)"
        ]
        ws.append(row_vals)

        ws.cell(row=idx, column=1).alignment = Alignment(horizontal="center")
        ws.cell(row=idx, column=2).alignment = Alignment(horizontal="left")
        ws.cell(row=idx, column=3).alignment = Alignment(horizontal="center")

        cell_amt = ws.cell(row=idx, column=4)
        cell_amt.number_format = '"$ "#,##0.00;[Red]("$ "#,##0.00);"-"'
        cell_amt.alignment = Alignment(horizontal="right")

        ws.cell(row=idx, column=5).alignment = Alignment(horizontal="left")
        ws.cell(row=idx, column=6).alignment = Alignment(horizontal="left")

        for col_idx in range(1, 7):
            cell = ws.cell(row=idx, column=col_idx)
            cell.font = font_data
            cell.border = thin_border

    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = max(len(str(cell.value or '')) for cell in col)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 15)


def generar_excel_conciliacion(ruta_salida, movs_santander, movs_galicia, facturas_pendientes):
    """
    Crea el libro Excel con solapas para Santander, Galicia y Facturas pendientes.
    """
    wb = openpyxl.Workbook()

    # Hoja 1: Santander
    ws_santander = wb.active
    ws_santander.title = "Santander Rio"
    aplicar_estilos_hoja(ws_santander, movs_santander, "Santander Rio")

    # Hoja 2: Galicia
    ws_galicia = wb.create_sheet(title="Galicia")
    aplicar_estilos_hoja(ws_galicia, movs_galicia, "Banco Galicia")

    # Hoja 3: Facturas no conciliadas
    if facturas_pendientes:
        ws_pend = wb.create_sheet(title="Facturas sin resumen")
        aplicar_estilos_pendientes(ws_pend, facturas_pendientes)

    wb.save(ruta_salida)
    print(f"\n[OK] Planilla de conciliación generada exitosamente en:\n     {ruta_salida}")


# ─── DISCOVERY Y MENÚ INTERACTIVO ─────────────────────────────────────────────

def listar_meses_disponibles(base_dir=CARPETA_RESUMENES_VISA_DEFAULT, anio=None):
    """
    Devuelve lista ordenada de tuplas (año, nombre_mes, ruta_completa).
    Por defecto toma el año actual / más reciente para una selección ágil.
    """
    if not os.path.exists(base_dir):
        print(f"[ERROR] No se puede acceder a la ruta base:\n        {base_dir}")
        return []

    anios = [d for d in os.listdir(base_dir) if os.path.isdir(os.path.join(base_dir, d)) and d.isdigit()]
    anios.sort()

    if anio:
        anios = [a for a in anios if str(a) == str(anio)]
    else:
        # Año más reciente por defecto (ej. 2026)
        if anios:
            anios = [anios[-1]]

    meses = []
    for a in anios:
        p_anio = os.path.join(base_dir, a)
        subdirs = [d for d in os.listdir(p_anio) if os.path.isdir(os.path.join(p_anio, d))]
        subdirs.sort()
        for s in subdirs:
            meses.append((a, s, os.path.join(p_anio, s)))

    return meses


def procesar_carpeta_mes(carpeta_mes):
    """
    Ejecuta el flujo completo de conciliación para una carpeta dada.
    """
    print(f"\n-> Procesando carpeta:\n   {carpeta_mes}")
    if not os.path.exists(carpeta_mes):
        print(f"[ERROR] La carpeta no existe: {carpeta_mes}")
        return False

    archivos = os.listdir(carpeta_mes)
    resumenes = [f for f in archivos if f.lower().endswith('.pdf') and 'resumen' in f.lower()]
    facturas_archivos = [f for f in archivos if f.lower().endswith('.pdf') and 'resumen' not in f.lower()]

    print(f"-> Encontrados {len(resumenes)} resúmenes y {len(facturas_archivos)} facturas PDF.")

    # 1. Parsear Resúmenes
    movs_santander = []
    movs_galicia = []

    for r in resumenes:
        path_r = os.path.join(carpeta_mes, r)
        r_upper = r.upper()
        if '222400233' in r_upper or 'RIO' in r_upper or 'SANTANDER' in r_upper:
            print(f"   [+] Parseando resumen Santander: {r}")
            movs_santander.extend(parsear_resumen_santander(path_r))
        elif 'GALICIA' in r_upper or 'TARJETAS' in r_upper:
            print(f"   [+] Parseando resumen Galicia: {r}")
            movs_galicia.extend(parsear_resumen_galicia(path_r))
        else:
            # Detección por contenido si el nombre no es concluyente
            try:
                with pdfplumber.open(path_r) as test_pdf:
                    c = test_pdf.pages[0].extract_text() or ''
                    if 'Santander' in c or 'PLAZA ALEMANIA' in c:
                        print(f"   [+] Detectado Santander por contenido: {r}")
                        movs_santander.extend(parsear_resumen_santander(path_r))
                    elif 'Galicia' in c or 'VISA BUSINESS' in c:
                        print(f"   [+] Detectado Galicia por contenido: {r}")
                        movs_galicia.extend(parsear_resumen_galicia(path_r))
            except Exception:
                pass

    print(f"   Total movimientos Santander: {len(movs_santander)}")
    print(f"   Total movimientos Galicia:   {len(movs_galicia)}")

    # 2. Parsear Facturas
    facturas = []
    for f in facturas_archivos:
        path_f = os.path.join(carpeta_mes, f)
        fac_data = parsear_factura(path_f)
        facturas.append(fac_data)

    print(f"   Facturas procesadas: {len(facturas)}")

    # 3. Conciliar
    # Primero Santander (peajes y compras corporativas)
    conciliar_movimientos(movs_santander, facturas)
    # Luego Galicia (servicios, suscripciones, etc.)
    conciliar_movimientos(movs_galicia, facturas)

    matcheadas = [f for f in facturas if f['matched']]
    pendientes = [f for f in facturas if not f['matched']]

    print(f"\n-> Resumen del matcheo:")
    print(f"   - Facturas conciliadas con el resumen: {len(matcheadas)}")
    print(f"   - Facturas pendientes / próximo mes:   {len(pendientes)}")

    # 4. Generar archivo Excel
    nombre_carpeta = os.path.basename(os.path.normpath(carpeta_mes))
    anio_carpeta = os.path.basename(os.path.dirname(os.path.normpath(carpeta_mes)))

    # Extraer etiqueta de mes ej '09 - SEPTIEMBRE' -> '2026_09'
    m_code = re.search(r'^(\d{2})', nombre_carpeta)
    mes_num = m_code.group(1) if m_code else "00"
    nombre_excel = f"Conciliacion_VISA_{anio_carpeta}_{mes_num}.xlsx"
    ruta_salida = os.path.join(carpeta_mes, nombre_excel)

    generar_excel_conciliacion(ruta_salida, movs_santander, movs_galicia, pendientes)
    return True


# ─── MAIN ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Conciliación bancaria mensual de tarjetas VISA.")
    parser.add_argument("--carpeta", type=str, help="Ruta completa de la carpeta del mes a procesar.")
    parser.add_argument("--anio", type=str, help="Año a filtrar (ej: 2026).")
    parser.add_argument("--mes", type=str, help="Texto o número de mes (ej: '09' o 'SEPTIEMBRE').")
    parser.add_argument("--ultimo", action="store_true", help="Procesa automáticamente el mes más reciente.")
    parser.add_argument("--sin-pausa", action="store_true", help="No solicita confirmación por teclado al terminar.")

    args = parser.parse_args()

    print("=" * 70)
    print("      CONCILIACIÓN BANCARIA MENSUAL - TARJETAS VISA")
    print("=" * 70)

    # 1. Carpeta directa por argumento
    if args.carpeta:
        carpeta_seleccionada = args.carpeta
    else:
        # 2. Descubrir meses disponibles
        meses = listar_meses_disponibles(anio=args.anio)
        if not meses:
            print("[ERROR] No se encontraron carpetas de meses en el repositorio.")
            if not args.sin_pausa:
                input("\nPresione Enter para salir...")
            sys.exit(1)

        if args.ultimo:
            # El último mes disponible
            carpeta_seleccionada = meses[-1][2]
        elif args.mes:
            # Filtrar por texto de mes
            coincidencias = [m for m in meses if args.mes.upper() in m[1].upper()]
            if coincidencias:
                carpeta_seleccionada = coincidencias[-1][2]
            else:
                print(f"[ERROR] No se encontró ningún mes coincidente con '{args.mes}'.")
                sys.exit(1)
        else:
            # Menú interactivo
            print("\nMeses disponibles para conciliar:")
            for idx, (a, m, p) in enumerate(meses, start=1):
                print(f"  [{idx}] {a} - {m}")

            default_idx = len(meses)  # último por defecto
            opc = input(f"\nSeleccione número de mes [{default_idx}]: ").strip()
            if not opc:
                idx_sel = default_idx - 1
            else:
                try:
                    idx_sel = int(opc) - 1
                    if idx_sel < 0 or idx_sel >= len(meses):
                        print("[ERROR] Opción inválida.")
                        sys.exit(1)
                except ValueError:
                    print("[ERROR] Debe ingresar un número.")
                    sys.exit(1)

            carpeta_seleccionada = meses[idx_sel][2]

    # Ejecutar conciliación
    exito = procesar_carpeta_mes(carpeta_seleccionada)

    print("\n" + "=" * 70)
    if exito:
        print("  PROCESO FINALIZADO CON ÉXITO")
    else:
        print("  EL PROCESO FINALIZÓ CON ADVERTENCIAS O ERRORES")
    print("=" * 70)

    if not args.sin_pausa:
        input("\nPresione Enter para continuar...")


if __name__ == "__main__":
    main()
