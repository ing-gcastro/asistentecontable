"""
Script de comparación entre Reporte ARCA ("Mis Comprobantes") y Libro de Compras Global.
Genera un Excel con los comprobantes que no se encuentran en cada sistema.
"""

import os
import sys
import re
import datetime
from pathlib import Path
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def limpiar_texto(valor):
    if pd.isna(valor):
        return ""
    return str(valor).strip()


def extraer_cuit(texto):
    """Extrae 11 dígitos numéricos de CUIT de una cadena."""
    if not texto:
        return ""
    texto_limpio = re.sub(r'[^0-9]', '', str(texto))
    m = re.search(r'(\d{11})', texto_limpio)
    return m.group(1) if m else ""


def parsear_letra_tipo(tipo_str):
    """Extrae la letra (A, B, C, M) de una descripción de tipo de comprobante."""
    tipo_str = str(tipo_str).upper()
    m = re.search(r'\b([A-C|M])\b', tipo_str)
    return m.group(1) if m else ""


def leer_libro_global(ruta_archivo):
    """
    Lee el archivo de Libro Compras Global (.xls o .xlsx).
    Detecta automáticamente la fila de encabezados y extrae los comprobantes.
    """
    print(f"-> Leyendo Libro Compras Global: {ruta_archivo}")
    
    # Leemos sin encabezados primero para ubicar la fila correcta
    df_raw = pd.read_excel(ruta_archivo, sheet_name=0, header=None)
    
    header_idx = None
    for idx, row in df_raw.iterrows():
        fila_str = " ".join([str(val) for val in row.dropna().tolist()])
        if "Comprobante" in fila_str and ("Fecha" in fila_str or "Cuenta" in fila_str):
            header_idx = idx
            break
            
    if header_idx is None:
        raise ValueError("No se pudo detectar la fila de encabezado en Libro Compras Global (falta columna 'Comprobante').")
        
    df = pd.read_excel(ruta_archivo, sheet_name=0, header=header_idx)
    
    # Identificar columnas
    col_fecha = None
    col_comp = None
    col_tipo = None
    col_fcomp = None
    col_cuenta_cod = None
    col_proveedor = None
    col_cuit = None
    col_total = None
    
    for i, col_name in enumerate(df.columns):
        c_str = str(col_name).strip()
        c_lower = c_str.lower()
        if c_lower == 'fecha' and col_fecha is None:
            col_fecha = c_str
        elif 'comprobante' in c_lower and col_comp is None:
            col_comp = c_str
        elif c_lower == 'tipo' and col_tipo is None:
            col_tipo = c_str
        elif 'f. comp' in c_lower or 'f.comp' in c_lower:
            col_fcomp = c_str
        elif 'cuenta' in c_lower and col_cuenta_cod is None:
            col_cuenta_cod = c_str
            # Generalmente la columna siguiente es el nombre del proveedor
            if i + 1 < len(df.columns):
                col_proveedor = df.columns[i + 1]
        elif 'condici' in c_lower or 'iva' in c_lower:
            col_cuit = c_str
        elif 'total' in c_lower and col_total is None:
            col_total = c_str

    items = []
    for idx, row in df.iterrows():
        comp_str = limpiar_texto(row.get(col_comp, ""))
        if not comp_str:
            continue
            
        # Parsear comprobante tipo A-0001-00001022
        m_comp = re.match(r'^([A-Za-z])-(\d+)-(\d+)$', comp_str)
        if not m_comp:
            # Intentar formato sin guión inicial o con espacios
            m_comp = re.match(r'^([A-Za-z]?)[ -]?(\d{1,5})[- ](\d{1,8})$', comp_str)
            if not m_comp:
                continue
                
        letra = m_comp.group(1).upper() if m_comp.group(1) else ""
        pv = int(m_comp.group(2))
        nro = int(m_comp.group(3))
        
        # CUIT
        cuit_raw = str(row.get(col_cuit, ""))
        cuit = extraer_cuit(cuit_raw)
        
        # Fechas
        fecha_reg = row.get(col_fecha, "")
        if pd.notna(fecha_reg) and isinstance(fecha_reg, (datetime.datetime, pd.Timestamp)):
            fecha_reg_str = fecha_reg.strftime("%d/%m/%Y")
        else:
            fecha_reg_str = str(fecha_reg)[:10] if pd.notna(fecha_reg) else ""
            
        f_comp = row.get(col_fcomp, "")
        if pd.notna(f_comp) and isinstance(f_comp, (datetime.datetime, pd.Timestamp)):
            f_comp_str = f_comp.strftime("%d/%m/%Y")
        else:
            f_comp_str = str(f_comp)[:10] if pd.notna(f_comp) else ""

        # Total
        try:
            total_val = float(row.get(col_total, 0.0))
        except (ValueError, TypeError):
            total_val = 0.0

        proveedor = limpiar_texto(row.get(col_proveedor, ""))
        tipo_sistema = limpiar_texto(row.get(col_tipo, ""))
        
        comp_formateado = f"{letra}-{pv:04d}-{nro:08d}" if letra else f"{pv:04d}-{nro:08d}"
        
        items.append({
            'cuit': cuit,
            'pv': pv,
            'nro': nro,
            'letra': letra,
            'comprobante': comp_formateado,
            'tipo_sistema': tipo_sistema,
            'fecha_registro': fecha_reg_str,
            'fecha_comprobante': f_comp_str,
            'proveedor': proveedor,
            'total': total_val,
            'origen': 'Global',
            'row_idx': idx
        })
        
    print(f"   -> {len(items)} comprobantes válidos leídos de Global.")
    return items


def leer_reporte_arca(ruta_archivo):
    """
    Lee el archivo de Mis Comprobantes ARCA (.xlsx o .xls).
    Detecta automáticamente los encabezados y extrae los comprobantes recibidos.
    """
    print(f"-> Leyendo Reporte ARCA: {ruta_archivo}")
    
    df_raw = pd.read_excel(ruta_archivo, sheet_name=0, header=None)
    header_idx = None
    for idx, row in df_raw.iterrows():
        fila_str = " ".join([str(val) for val in row.dropna().tolist()])
        if "Punto de Venta" in fila_str or "Emisor" in fila_str or "Imp. Total" in fila_str:
            header_idx = idx
            break
            
    if header_idx is None:
        raise ValueError("No se pudo detectar la fila de encabezado en Reporte ARCA (falta 'Punto de Venta' / 'Emisor').")
        
    df = pd.read_excel(ruta_archivo, sheet_name=0, header=header_idx)
    
    # Encontrar columnas
    col_fecha = None
    col_tipo = None
    col_pv = None
    col_nro = None
    col_cae = None
    col_cuit = None
    col_emisor = None
    col_neto = None
    col_iva = None
    col_total = None
    
    for c in df.columns:
        c_str = str(c).strip()
        c_lower = c_str.lower()
        if c_lower == 'fecha' and col_fecha is None:
            col_fecha = c
        elif c_lower == 'tipo' and col_tipo is None:
            col_tipo = c
        elif 'punto de venta' in c_lower:
            col_pv = c
        elif 'desde' in c_lower or 'mero desde' in c_lower:
            col_nro = c
        elif 'autorizaci' in c_lower or 'cae' in c_lower:
            col_cae = c
        elif 'doc. emisor' in c_lower or 'doc emisor' in c_lower:
            col_cuit = c
        elif 'denominaci' in c_lower or ('emisor' in c_lower and 'doc' not in c_lower):
            col_emisor = c
        elif 'neto gravado total' in c_lower or 'neto grav' in c_lower:
            if col_neto is None or 'total' in c_lower:
                col_neto = c
        elif 'total iva' in c_lower:
            col_iva = c
        elif 'imp. total' in c_lower or c_lower == 'total':
            col_total = c

    items = []
    for idx, row in df.iterrows():
        cuit_raw = str(row.get(col_cuit, ""))
        cuit = extraer_cuit(cuit_raw)
        if not cuit:
            continue
            
        pv_val = str(row.get(col_pv, "")).split('.')[0].strip()
        nro_val = str(row.get(col_nro, "")).split('.')[0].strip()
        if not pv_val.isdigit() or not nro_val.isdigit():
            continue
            
        pv = int(pv_val)
        nro = int(nro_val)
        
        tipo_str = limpiar_texto(row.get(col_tipo, ""))
        letra = parsear_letra_tipo(tipo_str)
        emisor = limpiar_texto(row.get(col_emisor, ""))
        
        fecha_val = row.get(col_fecha, "")
        if pd.notna(fecha_val) and isinstance(fecha_val, (datetime.datetime, pd.Timestamp)):
            fecha_str = fecha_val.strftime("%d/%m/%Y")
        else:
            fecha_str = str(fecha_val).strip()
            
        try:
            total_val = float(row.get(col_total, 0.0))
        except (ValueError, TypeError):
            total_val = 0.0
            
        try:
            neto_val = float(row.get(col_neto, 0.0))
        except (ValueError, TypeError):
            neto_val = 0.0
            
        try:
            iva_val = float(row.get(col_iva, 0.0))
        except (ValueError, TypeError):
            iva_val = 0.0
            
        cae_str = str(row.get(col_cae, "")).split('.')[0].strip()
        if cae_str == 'nan':
            cae_str = ""
            
        comp_formateado = f"{letra}-{pv:04d}-{nro:08d}" if letra else f"{pv:04d}-{nro:08d}"

        items.append({
            'cuit': cuit,
            'pv': pv,
            'nro': nro,
            'letra': letra,
            'tipo_comprobante': tipo_str,
            'comprobante': comp_formateado,
            'fecha_emision': fecha_str,
            'emisor': emisor,
            'total': total_val,
            'neto_gravado': neto_val,
            'total_iva': iva_val,
            'cae': cae_str,
            'origen': 'ARCA',
            'row_idx': idx
        })
        
    print(f"   -> {len(items)} comprobantes válidos leídos de ARCA.")
    return items


def comparar_comprobantes(items_arca, items_global):
    """
    Compara ambos listados utilizando la clave (CUIT, Punto de Venta, Número de Comprobante).
    """
    map_global = {(item['cuit'], item['pv'], item['nro']): item for item in items_global}
    map_arca = {(item['cuit'], item['pv'], item['nro']): item for item in items_arca}
    
    # Comprobantes de ARCA que no están en Global (Faltan subir al sistema)
    faltantes_en_global = []
    # Comprobantes de Global que no están en ARCA
    solo_en_global = []
    # Coincidentes
    coincidentes = []
    
    for key, item_arca in map_arca.items():
        if key not in map_global:
            faltantes_en_global.append(item_arca)
        else:
            item_g = map_global[key]
            diferencia_letra = ""
            if item_arca['letra'] and item_g['letra'] and item_arca['letra'] != item_g['letra']:
                diferencia_letra = f"Letra difiere: ARCA({item_arca['letra']}) vs Global({item_g['letra']})"
            coincidentes.append({
                'item_arca': item_arca,
                'item_global': item_g,
                'diferencia_letra': diferencia_letra
            })
            
    for key, item_global in map_global.items():
        if key not in map_arca:
            solo_en_global.append(item_global)
            
    return faltantes_en_global, solo_en_global, coincidentes


def estilizar_celda(cell, font=None, fill=None, alignment=None, border=None, number_format=None):
    if font: cell.font = font
    if fill: cell.fill = fill
    if alignment: cell.alignment = alignment
    if border: cell.border = border
    if number_format: cell.number_format = number_format


def autoajustar_columnas(ws, min_width=12, max_width=50):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = str(cell.value or '')
            if cell.number_format and '$' in cell.number_format:
                max_len = max(max_len, 14)
            else:
                max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = max(min(max_len + 3, max_width), min_width)


def generar_excel_resultado(faltantes_en_global, solo_en_global, coincidentes, ruta_salida, resumen_meta):
    """
    Genera un archivo Excel profesional con openpyxl conteniendo:
    - Hoja 1: Faltantes en Global (Comprobantes en ARCA no encontrados en sistema)
    - Hoja 2: Solo en Global (Comprobantes en sistema no encontrados en ARCA)
    - Hoja 3: Resumen Ejecutivo
    """
    wb = openpyxl.Workbook()
    # Eliminar hoja por defecto
    wb.remove(wb.active)
    
    # Estilos compartidos
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=11, bold=True)
    font_regular = Font(name="Calibri", size=10)
    font_subtotal = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    
    fill_header_arca = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid") # Azul
    fill_header_global = PatternFill(start_color="2D5016", end_color="2D5016", fill_type="solid") # Verde oscuro
    fill_zebra = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
    fill_total = PatternFill(start_color="EAEEF3", end_color="EAEEF3", fill_type="solid")
    
    border_thin = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    border_total = Border(
        top=Side(style='thin', color='1F4E78'),
        bottom=Side(style='double', color='1F4E78')
    )
    
    align_center = Alignment(horizontal='center', vertical='center')
    align_left = Alignment(horizontal='left', vertical='center')
    align_right = Alignment(horizontal='right', vertical='center')
    
    # -------------------------------------------------------------
    # HOJA 1: Faltantes en Global (En ARCA pero NO cargados)
    # -------------------------------------------------------------
    ws_arca = wb.create_sheet(title="Faltantes en Global")
    ws_arca.views.sheetView[0].showGridLines = True
    
    headers_arca = [
        "Fecha Emisión", "Tipo Comprobante", "Punto Venta", "Nro Comprobante",
        "Comprobante Completo", "CUIT Emisor", "Razón Social / Emisor",
        "Neto Gravado", "Total IVA", "Importe Total", "CAE"
    ]
    
    ws_arca.append(headers_arca)
    for col_num in range(1, len(headers_arca) + 1):
        cell = ws_arca.cell(row=1, column=col_num)
        estilizar_celda(cell, font=font_header, fill=fill_header_arca, alignment=align_center)
    ws_arca.row_dimensions[1].height = 26
    
    row_curr = 2
    for item in sorted(faltantes_en_global, key=lambda x: (x['fecha_emision'], x['emisor'])):
        ws_arca.append([
            item['fecha_emision'],
            item['tipo_comprobante'],
            f"{item['pv']:04d}",
            f"{item['nro']:08d}",
            item['comprobante'],
            item['cuit'],
            item['emisor'],
            item['neto_gravado'],
            item['total_iva'],
            item['total'],
            item['cae']
        ])
        fill_row = fill_zebra if row_curr % 2 == 0 else None
        
        ws_arca.cell(row=row_curr, column=1).alignment = align_center
        ws_arca.cell(row=row_curr, column=2).alignment = align_left
        ws_arca.cell(row=row_curr, column=3).alignment = align_center
        ws_arca.cell(row=row_curr, column=4).alignment = align_center
        ws_arca.cell(row=row_curr, column=5).alignment = align_center
        ws_arca.cell(row=row_curr, column=6).alignment = align_center
        ws_arca.cell(row=row_curr, column=7).alignment = align_left
        
        for c_idx in [8, 9, 10]:
            c_num = ws_arca.cell(row=row_curr, column=c_idx)
            c_num.alignment = align_right
            c_num.number_format = '$#,##0.00'
            
        ws_arca.cell(row=row_curr, column=11).alignment = align_center
        
        for c_idx in range(1, len(headers_arca) + 1):
            c_cell = ws_arca.cell(row=row_curr, column=c_idx)
            c_cell.font = font_regular
            c_cell.border = border_thin
            if fill_row:
                c_cell.fill = fill_row
                
        row_curr += 1
        
    # Fila de Totales
    if len(faltantes_en_global) > 0:
        ws_arca.cell(row=row_curr, column=7, value="TOTAL FALTANTES:").alignment = align_right
        ws_arca.cell(row=row_curr, column=7).font = font_subtotal
        
        for col_idx, col_let in [(8, 'H'), (9, 'I'), (10, 'J')]:
            c_tot = ws_arca.cell(row=row_curr, column=col_idx, value=f"=SUM({col_let}2:{col_let}{row_curr-1})")
            c_tot.font = font_subtotal
            c_tot.alignment = align_right
            c_tot.number_format = '$#,##0.00'
            c_tot.border = border_total
            c_tot.fill = fill_total
        ws_arca.row_dimensions[row_curr].height = 22
        
    ws_arca.auto_filter.ref = f"A1:{get_column_letter(len(headers_arca))}{max(row_curr-1, 1)}"
    autoajustar_columnas(ws_arca)
    
    # -------------------------------------------------------------
    # HOJA 2: Solo en Global (En Sistema pero NO en ARCA)
    # -------------------------------------------------------------
    ws_glob = wb.create_sheet(title="Solo en Global")
    ws_glob.views.sheetView[0].showGridLines = True
    
    headers_glob = [
        "Fecha Registro", "Fecha Comprobante", "Tipo", "Comprobante",
        "CUIT Emisor", "Proveedor / Razón Social", "Total"
    ]
    
    ws_glob.append(headers_glob)
    for col_num in range(1, len(headers_glob) + 1):
        cell = ws_glob.cell(row=1, column=col_num)
        estilizar_celda(cell, font=font_header, fill=fill_header_global, alignment=align_center)
    ws_glob.row_dimensions[1].height = 26
    
    row_curr_g = 2
    for item in sorted(solo_en_global, key=lambda x: (x['fecha_comprobante'], x['proveedor'])):
        ws_glob.append([
            item['fecha_registro'],
            item['fecha_comprobante'],
            item['tipo_sistema'],
            item['comprobante'],
            item['cuit'],
            item['proveedor'],
            item['total']
        ])
        fill_row = fill_zebra if row_curr_g % 2 == 0 else None
        
        ws_glob.cell(row=row_curr_g, column=1).alignment = align_center
        ws_glob.cell(row=row_curr_g, column=2).alignment = align_center
        ws_glob.cell(row=row_curr_g, column=3).alignment = align_center
        ws_glob.cell(row=row_curr_g, column=4).alignment = align_center
        ws_glob.cell(row=row_curr_g, column=5).alignment = align_center
        ws_glob.cell(row=row_curr_g, column=6).alignment = align_left
        
        c_tot = ws_glob.cell(row=row_curr_g, column=7)
        c_tot.alignment = align_right
        c_tot.number_format = '$#,##0.00'
        
        for c_idx in range(1, len(headers_glob) + 1):
            c_cell = ws_glob.cell(row=row_curr_g, column=c_idx)
            c_cell.font = font_regular
            c_cell.border = border_thin
            if fill_row:
                c_cell.fill = fill_row
                
        row_curr_g += 1
        
    if len(solo_en_global) > 0:
        ws_glob.cell(row=row_curr_g, column=6, value="TOTAL SOLO EN GLOBAL:").alignment = align_right
        ws_glob.cell(row=row_curr_g, column=6).font = font_subtotal
        c_tot = ws_glob.cell(row=row_curr_g, column=7, value=f"=SUM(G2:G{row_curr_g-1})")
        c_tot.font = font_subtotal
        c_tot.alignment = align_right
        c_tot.number_format = '$#,##0.00'
        c_tot.border = border_total
        c_tot.fill = fill_total
        ws_glob.row_dimensions[row_curr_g].height = 22

    ws_glob.auto_filter.ref = f"A1:{get_column_letter(len(headers_glob))}{max(row_curr_g-1, 1)}"
    autoajustar_columnas(ws_glob)
    
    # -------------------------------------------------------------
    # HOJA 3: Resumen Ejecutivo
    # -------------------------------------------------------------
    ws_res = wb.create_sheet(title="Resumen")
    ws_res.views.sheetView[0].showGridLines = True
    
    # Título principal
    ws_res.merge_cells("A1:E1")
    title_cell = ws_res.cell(row=1, column=1, value="CONTROL Y COMPARACIÓN: ARCA VS LIBRO COMPRAS GLOBAL")
    title_cell.font = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    title_cell.alignment = align_left
    ws_res.row_dimensions[1].height = 30
    
    ws_res.cell(row=2, column=1, value=f"Fecha de procesamiento: {datetime.datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
    ws_res.cell(row=2, column=1).font = Font(name="Calibri", size=10, italic=True, color="595959")
    
    # Tabla resumen
    ws_res.cell(row=4, column=1, value="Concepto").font = font_header
    ws_res.cell(row=4, column=1).fill = fill_header_arca
    ws_res.cell(row=4, column=2, value="Cantidad").font = font_header
    ws_res.cell(row=4, column=2).fill = fill_header_arca
    ws_res.cell(row=4, column=2).alignment = align_center
    ws_res.cell(row=4, column=3, value="Monto Total").font = font_header
    ws_res.cell(row=4, column=3).fill = fill_header_arca
    ws_res.cell(row=4, column=3).alignment = align_right
    ws_res.cell(row=4, column=4, value="Estado / Acción").font = font_header
    ws_res.cell(row=4, column=4).fill = fill_header_arca
    
    ws_res.row_dimensions[4].height = 24
    
    total_monto_arca = sum(x['total'] for x in resumen_meta['items_arca'])
    total_monto_global = sum(x['total'] for x in resumen_meta['items_global'])
    total_monto_faltantes = sum(x['total'] for x in faltantes_en_global)
    total_monto_solo_global = sum(x['total'] for x in solo_en_global)
    total_monto_coincidentes = sum(x['item_arca']['total'] for x in coincidentes)
    
    metricas = [
        ("Total Comprobantes en ARCA", len(resumen_meta['items_arca']), total_monto_arca, "Universo emitido por proveedores en AFIP/ARCA"),
        ("Total Comprobantes en Libro Global", len(resumen_meta['items_global']), total_monto_global, "Universo registrado en el sistema contable"),
        ("Comprobantes Coincidentes", len(coincidentes), total_monto_coincidentes, "OK: Correctamente cargados en el sistema"),
        ("Faltantes en Global (Están en ARCA)", len(faltantes_en_global), total_monto_faltantes, "PENDIENTE: Facturas en ARCA sin cargar en sistema"),
        ("Solo en Global (No están en ARCA)", len(solo_en_global), total_monto_solo_global, "REVISAR: En sistema pero no figuran en este período de ARCA"),
    ]
    
    for r_i, (conc, cant, monto, acc) in enumerate(metricas, start=5):
        ws_res.cell(row=r_i, column=1, value=conc).font = font_bold if "Faltantes" in conc or "Total" in conc else font_regular
        c_cant = ws_res.cell(row=r_i, column=2, value=cant)
        c_cant.font = font_bold if "Faltantes" in conc else font_regular
        c_cant.alignment = align_center
        
        c_monto = ws_res.cell(row=r_i, column=3, value=monto)
        c_monto.font = font_bold if "Faltantes" in conc else font_regular
        c_monto.alignment = align_right
        c_monto.number_format = '$#,##0.00'
        
        c_acc = ws_res.cell(row=r_i, column=4, value=acc)
        c_acc.font = font_regular
        
        for c_j in range(1, 5):
            ws_res.cell(row=r_i, column=c_j).border = border_thin
            if "Faltantes" in conc:
                ws_res.cell(row=r_i, column=c_j).fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid") # Alerta amarillo tenue
        ws_res.row_dimensions[r_i].height = 20
        
    autoajustar_columnas(ws_res, min_width=15, max_width=60)
    
    # Guardar workbook con manejo de bloqueo si el usuario lo tiene abierto
    try:
        wb.save(ruta_salida)
        print(f"\n[OK] Reporte generado exitosamente en:\n     {ruta_salida}")
        return ruta_salida
    except PermissionError:
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        alt_ruta = str(ruta_salida).replace(".xlsx", f"_{ts}.xlsx")
        wb.save(alt_ruta)
        print(f"\n[AVISO] El archivo principal estaba en uso/bloqueado. Se guardó como:\n     {alt_ruta}")
        return alt_ruta


def main():
    print("=" * 70)
    print("   COMPARADOR DE COMPROBANTES: ARCA vs LIBRO COMPRAS GLOBAL")
    print("=" * 70)
    
    # Directorio base: si se ejecuta desde red o local
    script_dir = Path(__file__).resolve().parent
    
    # Rutas por defecto
    ruta_red_base = Path(r"\\10.10.10.210\AyF_Trabajoadistancia\Compras\Reportes arca-global")
    
    # Determinar si estamos corriendo en la carpeta de red o si usamos rutas fijas
    if (script_dir / "Libro compras global.xls").exists() or (script_dir / "reporte arca.xlsx").exists():
        directorio_trabajo = script_dir
    elif ruta_red_base.exists():
        directorio_trabajo = ruta_red_base
    else:
        directorio_trabajo = script_dir

    print(f"Directorio de trabajo: {directorio_trabajo}")
    
    # Buscar archivo Global
    archivo_global = None
    for cand in ["Libro compras global.xls", "Libro compras global.xlsx", "libro compras global.xls", "libro compras global.xlsx"]:
        p = directorio_trabajo / cand
        if p.exists():
            archivo_global = p
            break
            
    if not archivo_global:
        # Buscar cualquier archivo que contenga 'global' o 'libro'
        for f in directorio_trabajo.glob("*.xls*"):
            if "global" in f.name.lower() or "libro" in f.name.lower():
                archivo_global = f
                break

    # Buscar archivo ARCA
    archivo_arca = None
    for cand in ["reporte arca.xlsx", "reporte arca.xls", "Reporte arca.xlsx", "Reporte arca.xls"]:
        p = directorio_trabajo / cand
        if p.exists():
            archivo_arca = p
            break
            
    if not archivo_arca:
        for f in directorio_trabajo.glob("*.xls*"):
            if "arca" in f.name.lower() and "compar" not in f.name.lower() and "diferencia" not in f.name.lower():
                archivo_arca = f
                break

    if not archivo_global or not archivo_global.exists():
        print(f"[ERROR] No se encontró 'Libro compras global.xls' en {directorio_trabajo}")
        sys.exit(1)
        
    if not archivo_arca or not archivo_arca.exists():
        print(f"[ERROR] No se encontró 'reporte arca.xlsx' en {directorio_trabajo}")
        sys.exit(1)

    items_global = leer_libro_global(archivo_global)
    items_arca = leer_reporte_arca(archivo_arca)
    
    faltantes_global, solo_global, coincidentes = comparar_comprobantes(items_arca, items_global)
    
    print("\n" + "-" * 50)
    print("RESULTADOS DE LA COMPARACIÓN:")
    print(f"   • Total comprobantes ARCA:             {len(items_arca)}")
    print(f"   • Total comprobantes Libro Global:     {len(items_global)}")
    print(f"   • Comprobantes Coincidentes (cargados):{len(coincidentes)}")
    print(f"   • FALTANTES EN GLOBAL (por cargar):    {len(faltantes_global)}")
    print(f"   • SOLO EN GLOBAL (no en ARCA):         {len(solo_global)}")
    print("-" * 50)
    
    # Nombre de salida
    ruta_salida = directorio_trabajo / "Comprobantes_Faltantes_ARCA_vs_Global.xlsx"
    
    resumen_meta = {
        'items_arca': items_arca,
        'items_global': items_global
    }
    
    archivo_generado = generar_excel_resultado(
        faltantes_global, solo_global, coincidentes, ruta_salida, resumen_meta
    )
    
    print(f"\nListo. Puede abrir el archivo:\n{archivo_generado}")


if __name__ == "__main__":
    main()
