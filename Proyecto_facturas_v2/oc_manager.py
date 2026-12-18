import os
import json
import pandas as pd
from config import CARPETA_B, OC_DB_PATH, ESTADO_OC_PATH, CONSUMIDAS_PATH, CARPETA_OC

def cargar_estado_oc():
    if os.path.exists(ESTADO_OC_PATH):
        try:
            with open(ESTADO_OC_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            print(f"⚠️ Error cargando estado_oc.json: {e}")
            return {}
    return {}

def guardar_estado_oc(estado):
    from estado import guardar_json
    guardar_json(ESTADO_OC_PATH, estado)

def leer_oc_disponibles(proveedor_cuit, proveedor_nombre):
    """
    Busca todas las OCs disponibles para un proveedor.
    Filtra las OCs de tipo "Bien" (B) que ya hayan sido consumidas.
    """
    try:
        df = pd.read_excel(OC_DB_PATH)
    except Exception as e:
        print(f"⚠️ No se pudo leer el archivo de OCs: {e}")
        return []

    # Filtrar por proveedor (usamos una búsqueda flexible por si hay diferencias menores en el nombre)
    termino_busqueda = proveedor_nombre.split()[0] if proveedor_nombre else "NO_MATCH_XYZ"
    cuit_busq = str(proveedor_cuit) if proveedor_cuit else "NO_MATCH_XYZ"
    
    print(f"Buscando OC en BD para: '{termino_busqueda}' o CUIT '{cuit_busq}'")
    
    df_prov = df[
        df["Proveedor"].str.contains(termino_busqueda, case=False, na=False, regex=False) |
        df["Proveedor"].str.contains(cuit_busq, case=False, na=False, regex=False)
    ]
    
    # --- FILTRAR CONSUMIDAS MANUALMENTE ---
    try:
        df_cons = pd.read_excel(CONSUMIDAS_PATH)
        # Obtener lista de OCs consumidas (ignorando nulos y limpiando strings)
        ocs_consumidas_manual = [str(x).strip() for x in df_cons[df_cons['consumida'].notna()]['NoComprobante'].tolist()]
    except Exception as e:
        print(f"⚠️ No se pudo leer consumidas.xlsx: {e}")
        ocs_consumidas_manual = []
        
    # Filtrar el dataframe original
    df_prov = df_prov[~df_prov["NoComprobante"].astype(str).str.strip().isin(ocs_consumidas_manual)]
    
    print(f"OCs encontradas en BD para este proveedor: {len(df_prov)}")

    if df_prov.empty:
        return []

    estado_oc = cargar_estado_oc()
    ocs_disponibles = []

    for _, row in df_prov.iterrows():
        nro_oc = str(row.get("NoComprobante", "")).strip()
        if not nro_oc:
            continue
            
        # Intentar leer tipo desde el Excel; fallback a "S" si no existe la columna
        tipo_raw = str(row.get("TipoConsumo", row.get("Tipo", "S"))).strip().upper()
        tipo = tipo_raw if tipo_raw in ("B", "S") else "S"
        
        consumos = estado_oc.get(nro_oc, [])
        
        if tipo == "B" and len(consumos) > 0:
            continue
            
        ocs_disponibles.append({
            "nro_oc": nro_oc,
            "fecha": str(row.get("FechaComprobante", "")).split()[0], # Para quedarnos solo con la fecha YYYY-MM-DD
            "articulo": str(row.get("Articulo", "")),
            "cantidad": str(row.get("Cantidad", "")),
            "descripcion": str(row.get("Descripcion_Adicional", "")),
            "tipo": tipo
        })
        
    return ocs_disponibles

def registrar_consumo_oc(nro_oc, nombre_factura):
    estado_oc = cargar_estado_oc()
    
    if nro_oc not in estado_oc:
        estado_oc[nro_oc] = []
        
    if nombre_factura not in estado_oc[nro_oc]:
        estado_oc[nro_oc].append(nombre_factura)
        guardar_estado_oc(estado_oc)
        return True
    return False

def buscar_pdf_oc(nro_oc):
    """
    Devuelve el PDF de la OC cuyo nombre contiene el número COMPLETO ("21029.pdf",
    "21029 ERICNET.pdf", "OC 21029.pdf"). BUG-08: antes bastaba con que el número
    apareciera dentro de otro ("210" encontraba "21029 ERICNET.pdf").
    Si hay varios candidatos y ninguno se llama exactamente así, no adjunta nada y avisa.
    """
    import re
    carpeta_oc = CARPETA_OC
    nro = str(nro_oc or "").strip()
    if nro.endswith(".0"):
        nro = nro[:-2]
    if not nro.isdigit() or not os.path.exists(carpeta_oc):
        return None
    nro = str(int(nro))
    patron = re.compile(r"(?<!\d)0*" + nro + r"(?!\d)")
    candidatos = [f for f in os.listdir(carpeta_oc) if f.lower().endswith(".pdf") and patron.search(f)]
    if not candidatos:
        return None
    exactos = [f for f in candidatos if os.path.splitext(f)[0].strip().lstrip("0") == nro]
    if len(exactos) == 1 or len(candidatos) == 1:
        return os.path.join(carpeta_oc, (exactos or candidatos)[0])
    print(f"  ⚠️ Hay {len(candidatos)} PDF para la OC {nro} ({', '.join(sorted(candidatos)[:3])}…): no se adjunta ninguno, revisalo a mano.")
    return None
