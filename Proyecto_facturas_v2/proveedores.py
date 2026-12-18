# proveedores.py
import pandas as pd
import os
from config import ARCHIVO_SECTORES

def cargar_excel_proveedores(ruta_excel):
    """Carga el Excel principal de proveedores (CUITs)."""
    if not os.path.exists(ruta_excel):
        print(f"⚠️ Advertencia: No se encontró el Excel en {ruta_excel}")
        return {}
        
    df = pd.read_excel(ruta_excel) 
    base = {}
    for _, fila in df.iterrows():
        try:
            nombre = str(fila.iloc[1]).strip().upper()
            cuit_crudo = str(fila.iloc[5]).strip()
            cuit = "".join(filter(str.isdigit, cuit_crudo))
        except IndexError:
            continue 
            
        if cuit and cuit != '' and cuit != 'NAN':
            base[cuit] = {
                'nombre': nombre,
                'es_lista_negra': "LISTA NEGRA" in nombre
            }
    return base

# Cache en memoria: se carga una sola vez por sesión de Python
_cache_sectores = None


def cargar_sectores(forzar_reload=False):
    """
    Carga el archivo Sectores.xlsx y devuelve un diccionario {cuit: sector}.
    Usa caché en memoria: el archivo solo se lee en la primera llamada
    de cada ejecución del proceso.
    """
    global _cache_sectores
    if _cache_sectores is not None and not forzar_reload:
        return _cache_sectores

    if not os.path.exists(ARCHIVO_SECTORES):
        _cache_sectores = {}
        return _cache_sectores

    try:
        df = pd.read_excel(ARCHIVO_SECTORES)
        df.columns = df.columns.str.strip()

        mapa = {}
        for _, fila in df.iterrows():
            try:
                cuit_val = str(fila.get('Numero_Documento', '')).strip()
                cuit = "".join(filter(str.isdigit, cuit_val))
                sector_val = str(fila.get('Sector', '')).strip()
                sector = sector_val.upper() if sector_val and sector_val != 'nan' else ""
                if cuit:
                    mapa[cuit] = sector
            except Exception:
                continue

        _cache_sectores = mapa
        print(f"Sectores en cache: {len(mapa)} registros")
        return _cache_sectores

    except Exception as e:
        print(f"Error cargando sectores: {e}")
        _cache_sectores = {}
        return _cache_sectores

_MIN_PARCIAL = 6   # largo mínimo (sin espacios ni forma societaria) para aceptar una coincidencia parcial


def _buscar_por_razon(razon, base_proveedores):
    """
    CUIT del proveedor cuyo nombre coincide con la razón social leída:
    1) mismo nombre normalizado (sin signos ni forma societaria: 'ECOSAN S. A.' = 'Ecosan SA');
    2) si no, una sola coincidencia parcial de al menos _MIN_PARCIAL letras. Si hay varias, ninguna.
    """
    from reporter import clave_razon  # import tardío: reporter es pesado
    buscada = clave_razon(razon)
    if len(buscada) < 3:
        return None
    parciales = []
    for cuit_key, datos in base_proveedores.items():
        nombre = clave_razon(datos['nombre'])
        if not nombre:
            continue
        if nombre == buscada:
            return cuit_key
        corto, largo = sorted((nombre, buscada), key=len)
        if len(corto) >= _MIN_PARCIAL and corto in largo:
            parciales.append(cuit_key)
    return parciales[0] if len(parciales) == 1 else None


def buscar_proveedor(cuit_pdf, razon_social_pdf, base_proveedores):
    cuit_limpio = "".join(filter(str.isdigit, str(cuit_pdf)))
    
    # 1. Búsqueda por CUIT en proveedores
    if cuit_limpio and cuit_limpio in base_proveedores:
        datos = base_proveedores[cuit_limpio]
        # Buscamos el sector en el archivo independiente de sectores
        sectores_dict = cargar_sectores()
        sector = sectores_dict.get(cuit_limpio, "")
        return datos['nombre'], sector, datos['es_lista_negra']
        
    # 2. Búsqueda por Razón Social (BUG-14: antes bastaba con que una contuviera a la otra,
    #    y "SA" o "X" se asignaban al primer proveedor que tuviera esas letras)
    razon_limpia = str(razon_social_pdf).strip().upper()
    cuit_key = _buscar_por_razon(razon_limpia, base_proveedores) if razon_limpia else None
    if cuit_key:
        datos = base_proveedores[cuit_key]
        sector = cargar_sectores().get(cuit_key, "")
        return datos['nombre'], sector, datos['es_lista_negra']
                
    # 3. Emergencia / Proveedor Nuevo
    from reporter import clave_razon
    if len(clave_razon(razon_limpia)) >= 3 and razon_limpia not in ["PROVEEDOR_DESCONOCIDO", "DESCONOCIDO", "NO FACTURA", "NAN"]:
        if "TELCOM VENTURES" not in razon_limpia and "EUROSAT" not in razon_limpia:
            return razon_limpia, "", False

    nombre_emergencia = f"PROVEEDOR_CUIT_{cuit_limpio}" if cuit_limpio else "PROVEEDOR_DESCONOCIDO"
    return nombre_emergencia, "", False