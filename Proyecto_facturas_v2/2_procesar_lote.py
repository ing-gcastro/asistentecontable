# 2_procesar_lote.py — PASO 2: aplica las decisiones del Excel de validación.
#   APROBAR  -> copia a \Compras y mueve a AUTORIZACION DE FACTURAS\<sector>[\AUTORIZADA]
#   RECHAZAR -> Carpeta B ("no es factura")
#   REVISION -> Carpeta de revisión
import os
import re
import shutil
import sys
import unicodedata
from datetime import datetime

import pandas as pd

from config import (CARPETA_A, CARPETA_ADJUNTOS, CARPETA_AUTORIZACION, CARPETA_B, CARPETA_C,
                    CARPETA_REVISION, LOTE_DATOS_PATH, REPORTE_MAESTRO_EXCEL)
from estado import (bloqueo, cargar_json, esperar_archivo_libre, limpiar_mail,
                    registrar_facturas, registrar_mails_proveedores)
from procesador_core import (carpeta_adjuntos, carpeta_facturas_visa, formatear_monto_prefijo,
                             fusionar_pdfs_adjuntos, nombre_base_factura, obtener_ruta_unica, parsear_monto,
                             pdfs_adjuntos)
import notificador_proveedores
import notificador_sectores
import oc_manager
import reporter

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

EXCEL_VALIDACION = os.path.join(CARPETA_A, "Validacion_Lote.xlsx")
NUMEROS_INVALIDOS = {"SinNumero", "N/A", "S_N", "", "nan"}
VALORES_SI = {"SI", "S", "TRUE", "1", "VISA", "VISA CORPO", "TARJETA", "AUTORIZADA", "AUTORIZADO"}


def limpiar_cadena_oc(val):
    if pd.isna(val) or val is None:
        return ""
    s = str(val).strip()
    if s.endswith('.0'):
        s = s[:-2]
    return "" if s.lower() == 'nan' else s


def _texto(row, *claves):
    for c in claves:
        v = row.get(c)
        if v is not None and not pd.isna(v) and str(v).strip().lower() != "nan":
            return str(v).strip()
    return ""


HOJA_REVISAR = "Revisar"
HOJA_DATOS = "Datos"
# Destino (hoja Revisar) -> (Tarjeta, Autorizar_Directo) del formato anterior
_DESTINOS = {"SECTOR": ("NO", "NO"), "DIRECTA": ("NO", "SI"), "DIRECTO": ("NO", "SI"),
             "AUTORIZADA": ("NO", "SI"), "VISA": ("SI", "SI"), "TARJETA": ("SI", "SI")}


def _vacio(v):
    return v is None or (not isinstance(v, str) and pd.isna(v)) or str(v).strip().lower() in ("", "nan")


def _fila_desde_hojas(rev, datos):
    """
    MEJ-06: une la fila de la hoja Revisar con la de Datos (por Archivo_Original) y devuelve
    las columnas con los nombres de siempre (Razón_Social, OC_Detectada, Tarjeta, ...).
    Lo editado en Revisar manda sobre Datos.
    """
    fila = {k: v for k, v in datos.items() if not _vacio(v)}
    fila["Archivo_Original"] = rev.get("Archivo_Original")
    for col_rev, col in (("Acción", "Acción"), ("Proveedor", "Razón_Social"), ("Sector", "Sector"),
                         ("OC", "OC_Detectada"), ("Total", "Total")):
        if not _vacio(rev.get(col_rev)):
            fila[col] = str(rev.get(col_rev)).strip()
        elif col_rev in ("OC", "Sector"):
            fila.pop(col, None)   # borrar la OC en Revisar = sin OC
    # Comprobante "FC 123": si el usuario lo corrigió, manda sobre Tipo / Nro_Comprobante
    comp = "" if _vacio(rev.get("Comprobante")) else " ".join(str(rev.get("Comprobante")).split())
    previo = f"{fila.get('Tipo', '')} {fila.get('Nro_Comprobante', '')}".strip()
    if comp and comp != previo:
        partes = comp.split(" ", 1)
        if len(partes) == 2 and partes[0].isalpha():
            fila["Tipo"], fila["Nro_Comprobante"] = partes[0].upper(), partes[1].strip()
        else:
            fila["Nro_Comprobante"] = comp
    destino = "" if _vacio(rev.get("Destino")) else str(rev.get("Destino")).strip().upper()
    if destino in _DESTINOS:
        fila["Tarjeta"], fila["Autorizar_Directo"] = _DESTINOS[destino]
    # Nombre: se arma solo en el Paso 2, salvo que el usuario haya escrito uno en Nombre_Manual
    manual = fila.get("Nombre_Manual", "")
    fila["Nombre_Propuesto"] = manual
    fila["_nombre_automatico"] = "NO" if manual else "SI"
    return fila


def leer_excel_validacion(ruta):
    """
    Devuelve un DataFrame con las columnas del formato anterior (una fila por PDF).
    Acepta el Excel nuevo (hojas Revisar + Datos) y el viejo (una sola hoja con todo).
    dtype=str para que los números de OC o Comprobante no se conviertan en floats (.0).
    """
    hojas = pd.read_excel(ruta, engine="openpyxl", dtype=str, sheet_name=None)
    if HOJA_REVISAR not in hojas:
        return next(iter(hojas.values()))
    df_datos = hojas.get(HOJA_DATOS, pd.DataFrame())
    datos = {}
    if "Archivo_Original" in df_datos.columns:
        datos = {str(r["Archivo_Original"]): r.to_dict() for _, r in df_datos.iterrows()
                 if not _vacio(r["Archivo_Original"])}
    filas = [_fila_desde_hojas(r.to_dict(), datos.get(str(r.get("Archivo_Original")), {}))
             for _, r in hojas[HOJA_REVISAR].iterrows() if not _vacio(r.get("Archivo_Original"))]
    return pd.DataFrame(filas)


def _archivar_adjuntos(archivo):
    """Los PDF de ADJUNTOS\\<factura> ya fusionados pasan a ADJUNTOS\\_procesados (no se borran)."""
    origen = carpeta_adjuntos(archivo)
    if not os.path.isdir(origen):
        return
    destino = obtener_ruta_unica(os.path.join(CARPETA_ADJUNTOS, "_procesados", os.path.basename(origen)))
    try:
        os.makedirs(os.path.dirname(destino), exist_ok=True)
        shutil.move(origen, destino)
    except OSError as e:
        print(f"  ⚠️ No se pudo mover la carpeta de adjuntos {origen}: {e}")


def clasificar_accion(valor):
    """Devuelve APROBAR / RECHAZAR / REVISION / None a partir del texto de la columna Acción."""
    v = unicodedata.normalize("NFKD", str(valor or "")).encode("ascii", "ignore").decode().strip().upper()
    if not v or v == "NAN":
        return None
    if v.startswith("REVIS"):
        return "REVISION"
    if v.startswith(("RECHAZ", "DESCART")) or v in ("NO", "N"):
        return "RECHAZAR"
    if v.startswith("APROB") or v in ("OK", "SI", "S"):
        return "APROBAR"
    return None


def mover_archivo_seguro(origen, destino):
    """Mueve un archivo evitando bloqueos de permisos en Windows (ej: Acrobat o Vista Previa)."""
    if not os.path.exists(origen):
        return False, "Archivo no existe"
    destino_final = obtener_ruta_unica(destino)
    try:
        shutil.move(origen, destino_final)
        return True, destino_final
    except PermissionError:
        try:
            shutil.copy2(origen, destino_final)
            try:
                os.remove(origen)
            except Exception:
                print(f"  ⚠️ El archivo de origen quedó bloqueado por otro programa (ej: Acrobat/Vista Previa) y no se pudo borrar de entrada: {os.path.basename(origen)}")
            return True, destino_final
        except Exception as e:
            print(f"  ❌ Error de permisos al copiar {os.path.basename(origen)} (Asegúrate de no tenerlo abierto en un visor de PDF): {e}")
            return False, str(e)
    except Exception as e:
        print(f"  ❌ Error al mover {os.path.basename(origen)}: {e}")
        return False, str(e)


_RX_PREFIJO = re.compile(r"^\s*(?:\$\d+(?:[.,]\d+)?|\((?:VISA CORPO|EUROSAT)\))\s*", re.IGNORECASE)
_RX_MONTO = re.compile(r"^\$\d+(?:[.,]\d+)?$")


def separar_prefijos(nombre_propuesto):
    """
    Separa los prefijos de control del nombre ("$monto", "(VISA CORPO)", "(EUROSAT)"),
    estén en el orden que estén y aunque se repitan.
    Devuelve (resto_del_nombre, monto_previo, tenia_visa, tenia_eurosat).
    """
    resto, monto, visa, eurosat = nombre_propuesto.strip(), "", False, False
    while True:
        m = _RX_PREFIJO.match(resto)
        if not m:
            break
        token = m.group(0).strip()
        if _RX_MONTO.match(token):
            monto = monto or token
        elif "VISA" in token.upper():
            visa = True
        else:
            eurosat = True
        resto = resto[m.end():]
    return resto.strip(), monto, visa, eurosat


def _ajustar_prefijos(nombre_propuesto, row):
    """
    Arma los prefijos en un único orden canónico: "[(VISA CORPO)] [(EUROSAT)] (MES) ...".
    BUG-07: antes, si el nombre venía del Paso 1 como "$monto (VISA CORPO) ...", se volvía a
    anteponer "(VISA CORPO)" (y luego el monto), y Tarjeta = NO no quitaba la marca.
    El monto lo antepone después la regla VISA. Devuelve (nombre, empresa, es_visa, monto_previo).
    """
    resto, monto_previo, tenia_visa, tenia_eurosat = separar_prefijos(nombre_propuesto)

    valor_tarjeta = _texto(row, "Tarjeta").upper()
    if valor_tarjeta in VALORES_SI:
        es_visa = True
    elif valor_tarjeta in ("NO", "N", "FALSE", "0"):
        es_visa = False
    else:
        es_visa = tenia_visa  # columna vacía: se respeta lo que traía el nombre
    if es_visa and reporter.proveedor_sin_tarjeta(_texto(row, "CUIT"), _texto(row, "Razón_Social") or resto):
        print("  ⚠️ Proveedor que se paga por transferencia (PROVEEDORES_SIN_TARJETA): se quita la marca VISA.")
        es_visa = False

    empresa = "EUROSAT" if (tenia_eurosat or _texto(row, "Empresa").upper() == "EUROSAT") else "TELCOM VENTURES"

    prefijos = ("(VISA CORPO) " if es_visa else "") + ("(EUROSAT) " if empresa == "EUROSAT" else "")
    return f"{prefijos}{resto}", empresa, es_visa, monto_previo


def ajustar_sector_en_nombre(nombre_propuesto, sector):
    """
    Si el usuario cambió el Sector en el Excel, el nombre del archivo debe reflejarlo
    ("... FC 123 GENERAL -OC 5.pdf" -> "... FC 123 ADM -OC 5.pdf").
    """
    sectores = sorted(set(reporter.SECTORES_VALIDOS + ["GENERAL"]), key=len, reverse=True)
    patron = r"(\s)(" + "|".join(re.escape(s) for s in sectores) + r")(?=(\s+-OC\s+\S+)?\.pdf$)"
    if re.search(patron, nombre_propuesto, flags=re.IGNORECASE):
        return re.sub(patron, lambda m: m.group(1) + sector, nombre_propuesto, count=1, flags=re.IGNORECASE)
    return nombre_propuesto


def _actualizar_excel_maestro(datos_para_html):
    """Consolidado Reporte_Maestro.xlsx (mismas columnas que el HTML)."""
    df_nuevos = pd.DataFrame(datos_para_html)
    try:
        df_hist = pd.read_excel(REPORTE_MAESTRO_EXCEL, dtype=str) if os.path.exists(REPORTE_MAESTRO_EXCEL) else pd.DataFrame()
        if 'Razon Social' in df_hist.columns:
            if 'Razón Social' in df_hist.columns:
                df_hist['Razón Social'] = df_hist['Razón Social'].combine_first(df_hist['Razon Social'])
                df_hist.drop(columns=['Razon Social'], inplace=True)
            else:
                df_hist.rename(columns={'Razon Social': 'Razón Social'}, inplace=True)
        if 'Fecha' in df_hist.columns and 'Fecha Carga' not in df_hist.columns:
            df_hist.rename(columns={'Fecha': 'Fecha Carga'}, inplace=True)
        df = pd.concat([df_hist, df_nuevos], ignore_index=True)
        df = df.drop_duplicates(subset=[c for c in ("Razón Social", "Tipo", "Nro Comprobante") if c in df.columns], keep="last")
        if not esperar_archivo_libre(REPORTE_MAESTRO_EXCEL):
            print("⚠️ Reporte_Maestro.xlsx sigue abierto: no se actualizó (se completa en la próxima corrida).")
            return
        df.to_excel(REPORTE_MAESTRO_EXCEL, index=False)
        print(f"📊 Consolidado Excel actualizado exitosamente en: {REPORTE_MAESTRO_EXCEL}")
    except Exception as e:
        print(f"⚠️ Advertencia actualizando Reporte_Maestro.xlsx: {e}")


def procesar_excel_lote():
    print("Iniciando Procesamiento de Lote (Paso 2)...")

    if not os.path.exists(EXCEL_VALIDACION):
        print(f"❌ No se encontró el archivo {EXCEL_VALIDACION}. Ejecuta primero el Paso 1.")
        return

    if not esperar_archivo_libre(EXCEL_VALIDACION):
        print("❌ Cancelado: el Excel de validación sigue abierto.")
        return

    try:
        df = leer_excel_validacion(EXCEL_VALIDACION)
    except Exception as e:
        print(f"❌ Error al leer el Excel (Asegúrate de haberlo cerrado): {e}")
        return

    if df.empty:
        print("📂 El Excel está vacío.")
        return

    for carpeta in (CARPETA_B, CARPETA_C, CARPETA_REVISION):
        os.makedirs(carpeta, exist_ok=True)

    datos_lote = cargar_json(LOTE_DATOS_PATH, {})
    datos_para_html = []
    registros = []
    mails_a_recopilar = []
    aprobadas = rechazadas = revision = 0
    aprobados_en_ejecucion = set()

    for _, row in df.iterrows():
        archivo_orig = _texto(row, "Archivo_Original")
        if not archivo_orig:
            continue

        ruta_completa = os.path.join(CARPETA_A, archivo_orig)
        if not os.path.exists(ruta_completa):
            print(f"⚠️ Archivo no encontrado en Carpeta A: {archivo_orig} (Omitiendo)")
            continue

        accion_raw = _texto(row, "Acción", "Accion")
        accion = clasificar_accion(accion_raw)

        if accion == "RECHAZAR":
            exito_m, _ = mover_archivo_seguro(ruta_completa, os.path.join(CARPETA_B, archivo_orig))
            if exito_m:
                rechazadas += 1
                print(f"❌ RECHAZADA: {archivo_orig}")
            continue

        if accion == "REVISION":
            exito_m, _ = mover_archivo_seguro(ruta_completa, os.path.join(CARPETA_REVISION, archivo_orig))
            if exito_m:
                revision += 1
                print(f"⏸️  A REVISIÓN: {archivo_orig}")
            continue

        if accion != "APROBAR":
            print(f"⚠️ Acción desconocida para {archivo_orig}: '{accion_raw}' (se deja en la Carpeta A)")
            continue

        # ─── APROBAR ────────────────────────────────────────────────────────
        nro_comp = _texto(row, "Nro_Comprobante")
        razon_social = _texto(row, "Razón_Social", "Razon_Social")
        extra = datos_lote.get(archivo_orig, {})
        punto_venta = _texto(row, "Punto_Venta") or str(extra.get("punto_venta") or "")
        letra = (_texto(row, "Letra") or str(extra.get("letra") or "")).upper()

        # BUG-10: el tipo, la letra y el punto de venta también distinguen comprobantes
        clave_proc = (razon_social.upper(), (_texto(row, "Tipo") or "FC").upper(), letra, punto_venta, nro_comp)
        if nro_comp not in NUMEROS_INVALIDOS:
            if clave_proc in aprobados_en_ejecucion:
                print(f"🛑 DUPLICADO OMITIDO EN PROCESAMIENTO: {archivo_orig} (Comp. {nro_comp}) ya fue procesado en este lote. Moviendo a 'no es factura' para evitar legajos duplicados.")
                mover_archivo_seguro(ruta_completa, os.path.join(CARPETA_B, archivo_orig))
                rechazadas += 1
                continue
            aprobados_en_ejecucion.add(clave_proc)

        sector_editado = (_texto(row, "Sector") or "GENERAL").upper()
        oc_detectada = limpiar_cadena_oc(row.get("OC_Detectada"))
        adjuntos_extra = _texto(row, "Adjuntos_Extra")
        fecha_emision = _texto(row, "Fecha_Emision") or extra.get("fecha_emision") or ""
        if _texto(row, "_nombre_automatico") == "SI":
            # MEJ-06: el nombre sale de lo que quedó en el Excel (proveedor, sector, OC, fecha)
            nombre_propuesto = nombre_base_factura(fecha_emision, razon_social, _texto(row, "Tipo") or "FC",
                                                   nro_comp, sector_editado, oc_detectada)
        else:
            nombre_propuesto = _texto(row, "Nombre_Propuesto") or os.path.splitext(archivo_orig)[0]

        # Quitar la marca [DUPLICADA] si el usuario forzó APROBAR
        nombre_propuesto = re.sub(r"\s*\[DUPLICADA[^\]]*\]", "", nombre_propuesto).strip()
        if not nombre_propuesto.lower().endswith('.pdf'):
            nombre_propuesto += ".pdf"

        archivos_a_fusionar = [ruta_completa]

        # 1. Fusión de OC
        ruta_oc = None
        if oc_detectada:
            ruta_oc = oc_manager.buscar_pdf_oc(oc_detectada)
            if ruta_oc:
                print(f"  📎 Adjuntando PDF de OC {oc_detectada} a {archivo_orig}")
                archivos_a_fusionar.append(ruta_oc)
                if f"-OC {oc_detectada}" not in nombre_propuesto:
                    base_n, ext_n = os.path.splitext(nombre_propuesto)
                    nombre_propuesto = f"{base_n} -OC {oc_detectada}{ext_n}"
            else:
                print(f"  ⚠️ OC {oc_detectada} no encontrada. Se omite fusión.")

        # 2. Fusión de Adjuntos Extra (rutas separadas por coma)
        for r_extra in [r.strip().strip('"\'`').strip() for r in adjuntos_extra.split(",") if r.strip()]:
            if os.path.exists(r_extra):
                print(f"  📎 Adjuntando archivo extra: {os.path.basename(r_extra)}")
                archivos_a_fusionar.append(r_extra)
            else:
                print(f"  ⚠️ Archivo extra no encontrado: {r_extra}")
        # 3. MEJ-06: PDF dejados en la carpeta ADJUNTOS/<nombre de la factura>
        adjuntos_carpeta = pdfs_adjuntos(archivo_orig)
        for r_extra in adjuntos_carpeta:
            print(f"  📎 Adjuntando de la carpeta ADJUNTOS: {os.path.basename(r_extra)}")
            archivos_a_fusionar.append(r_extra)

        nombre_propuesto, empresa_val, es_factura_visa, monto_previo = _ajustar_prefijos(nombre_propuesto, row)
        nombre_propuesto = ajustar_sector_en_nombre(nombre_propuesto, sector_editado)

        # ─── REGLA VISA: autorización directa y prefijo de monto ───────────

        total = parsear_monto(_texto(row, "Total"))
        if total is None:
            total = extra.get("total")

        if es_factura_visa:
            es_autorizada_directo = True
            # Un solo monto al frente (los prefijos viejos ya se quitaron en _ajustar_prefijos)
            prefijo_monto = formatear_monto_prefijo(total) or monto_previo
            if prefijo_monto:
                nombre_propuesto = f"{prefijo_monto} {nombre_propuesto}"
        else:
            es_autorizada_directo = _texto(row, "Autorizar_Directo", "Autorizar").upper() in VALORES_SI

        # ─── RUTEO: \Compras + destino según tipo (Visa / Sector) ───────────
        nombre_limpio = re.sub(r'[\\/*?:"<>|]', "", nombre_propuesto)
        ruta_destino_c = obtener_ruta_unica(os.path.join(CARPETA_C, nombre_limpio))

        if es_factura_visa:
            # Facturas Visa NO se guardan en AUTORIZACION DE FACTURAS: van directo a
            # \RESUMENES VISA\<año de emisión>\facturas visa (BUG-06: antes el año era fijo)
            carpeta_destino_secundario = carpeta_facturas_visa(fecha_emision)
            estado_registro = "AUTORIZADA"
        elif es_autorizada_directo:
            carpeta_destino_secundario = os.path.join(CARPETA_AUTORIZACION, sector_editado, "AUTORIZADA")
            estado_registro = "AUTORIZADA"
        else:
            carpeta_destino_secundario = os.path.join(CARPETA_AUTORIZACION, sector_editado)
            estado_registro = "PENDIENTE"

        creados = []   # BUG-11: lo que se creó en esta factura, para deshacerlo si algo falla
        try:
            os.makedirs(carpeta_destino_secundario, exist_ok=True)
            ruta_destino_secundario = obtener_ruta_unica(os.path.join(carpeta_destino_secundario, nombre_limpio))

            if len(archivos_a_fusionar) > 1:
                fusionar_pdfs_adjuntos(archivos_a_fusionar, ruta_destino_c)
                creados.append(ruta_destino_c)
                shutil.copy2(ruta_destino_c, ruta_destino_secundario)
                creados.append(ruta_destino_secundario)
                try:
                    os.remove(ruta_completa)
                except Exception:
                    print(f"  ⚠️ No se pudo borrar el original de la Carpeta A (¿abierto?): {archivo_orig}")
            else:
                shutil.copy2(ruta_completa, ruta_destino_c)
                creados.append(ruta_destino_c)
                ok, detalle = mover_archivo_seguro(ruta_completa, ruta_destino_secundario)
                if not ok:
                    raise OSError(detalle)

        except Exception as e:
            # Sin esto quedaba la copia en \Compras y el original en la Carpeta A:
            # al reintentar aparecía un "(1)" duplicado.
            for ruta_creada in reversed(creados):
                if os.path.exists(ruta_creada) and os.path.exists(ruta_completa):
                    try:
                        os.remove(ruta_creada)
                    except OSError:
                        print(f"  ⚠️ No se pudo deshacer {ruta_creada}: borralo a mano antes de reintentar.")
            print(f"❌ No se pudo archivar {archivo_orig}: {e}. Queda en la Carpeta A para reintentar.")
            continue

        if adjuntos_carpeta:
            _archivar_adjuntos(archivo_orig)

        # BUG-12: la OC queda registrada como consumida (antes solo lo hacía el modo interactivo)
        if ruta_oc:
            try:
                oc_manager.registrar_consumo_oc(oc_detectada, os.path.basename(ruta_destino_c))
            except Exception as e:
                print(f"  ⚠️ No se pudo registrar el consumo de la OC {oc_detectada}: {e}")

        nombre_final = os.path.basename(ruta_destino_c)
        if es_factura_visa:
            print(f"✅ APROBADA [VISA]: {nombre_final} -> Enviada a RESUMENES VISA (facturas visa)")
        else:
            msg_aut = " [AUTORIZADA DIRECTO]" if es_autorizada_directo else ""
            print(f"✅ APROBADA{msg_aut}: {nombre_final} -> Enviada a sector {sector_editado}")

        # ─── DATOS PARA REPORTES Y REGISTRO (BUG-04 / MEJ-02) ───────────────
        subtotal = _texto(row, "Subtotal") or str(extra.get("subtotal") or "")

        datos_para_html.append({
            "Fecha Emisión": fecha_emision,
            "Fecha Carga": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
            "Empresa": empresa_val,
            "Tipo": _texto(row, "Tipo"),
            "Nro Comprobante": nro_comp,
            "Razón Social": razon_social,
            "Sector": sector_editado,
            "Estado": estado_registro,
            "Etapa Contable": "ENTRADA",
            "OC": oc_detectada or "N/A",
            "Subtotal": subtotal,
            "Total": reporter._formatear_monto(total),
            "Archivo": nombre_final,
            "Ruta Completa": ruta_destino_c,
        })

        mail_remitente = limpiar_mail(_texto(row, "Mail_Remitente") or extra.get("remitente", ""))
        enviar_confirmacion = _texto(row, "Enviar_Confirmacion").upper() in VALORES_SI
        cuit_val = _texto(row, "CUIT") or extra.get("cuit")

        registro = {
            "archivo": nombre_final,
            "razon_social": razon_social,
            "cuit": cuit_val,
            "tipo": _texto(row, "Tipo"),
            "numero": nro_comp,
            "punto_venta": punto_venta,
            "letra": letra,
            "sha256": extra.get("sha256", ""),
            "fecha_emision": fecha_emision,
            "sector": sector_editado,
            "estado": estado_registro,
            "empresa": empresa_val,
            "oc": oc_detectada,
            "subtotal": subtotal,
            "total": total,
            "items": extra.get("items") or [],
            "ruta_sector": ruta_destino_secundario,
            "remitente": mail_remitente,
            "enviar_confirmacion": "SI" if enviar_confirmacion else "NO",
        }
        if mail_remitente:
            mails_a_recopilar.append({
                "mail": mail_remitente,
                "razon_social": razon_social,
                "cuit": cuit_val,
                "tipo": _texto(row, "Tipo"),
                "numero": nro_comp,
                "archivo": nombre_final,
            })
        for col_excel, clave in (("Neto", "neto"), ("IVA_21", "iva_21"), ("IVA_10_5", "iva_105"),
                                 ("IVA_27", "iva_27"), ("Otros_Impuestos", "otros_impuestos")):
            valor = parsear_monto(_texto(row, col_excel))
            registro[clave] = valor if valor is not None else extra.get(clave)
        registros.append(registro)
        aprobadas += 1

    print("=" * 60)
    print(f"🎯 Procesamiento finalizado. Aprobadas: {aprobadas} | Rechazadas: {rechazadas} | A Revisión: {revision}")

    if registros:
        try:
            registrar_facturas(registros)
        except Exception as e:
            print(f"⚠️ No se pudo actualizar registro_facturas.json: {e}")

    if mails_a_recopilar:
        try:
            cant_mails = registrar_mails_proveedores(mails_a_recopilar)
            if cant_mails:
                print(f"📧 Mails recopilados/actualizados para {cant_mails} comprobante(s).")
        except Exception as e:
            print(f"⚠️ No se pudo actualizar la recopilación de mails: {e}")

    a_confirmar = [r for r in registros if r.get("enviar_confirmacion") == "SI"]
    if a_confirmar:
        try:
            print("📨 Confirmación por mail a proveedores:")
            notificador_proveedores.enviar_confirmaciones(a_confirmar)
        except Exception as e:
            print(f"⚠️ Error al generar confirmaciones a proveedores: {e}")

    if datos_para_html:
        print("🔄 Actualizando reportes...")
        # BUG-17: espera (hasta 5 min) si el monitor o la tarea programada los está regenerando
        with bloqueo("reportes", reporter.carpeta_bloqueo_reportes(), espera_seg=300) as ok:
            if not ok:
                print("⚠️ Los reportes siguen ocupados: las facturas quedaron archivadas y registradas, "
                      "y se suman al maestro en la próxima regeneración.")
            else:
                try:
                    reporter.agregar_al_reporte_maestro(datos_para_html)
                    _actualizar_excel_maestro(datos_para_html)
                    reporter.generar_reportes_sector()
                    reporter.generar_reporte_detallado()
                    print("✅ Reportes actualizados exitosamente.")
                except Exception as e:
                    print(f"⚠️ Error actualizando reportes: {e}")

        # Aviso por mail a cada sector (apagado por defecto: ver config NOTIFICACION_MODO)
        try:
            notificador_sectores.notificar_lote([r for r in registros if r.get("estado") == "PENDIENTE"])
        except Exception as e:
            print(f"⚠️ Notificación a sectores no enviada: {e}")

    # Archivar el Excel procesado
    if aprobadas or rechazadas or revision:
        excel_bkp = os.path.join(CARPETA_A, "Validacion_Lote_Procesado.xlsx")
        exito_bkp, ruta_bkp = mover_archivo_seguro(EXCEL_VALIDACION, excel_bkp)
        if exito_bkp:
            print(f"📁 Excel original archivado como {os.path.basename(ruta_bkp)}.")
        else:
            print(f"⚠️ No se pudo archivar el Excel de validación: {ruta_bkp}")


if __name__ == "__main__":
    from estado import iniciar_log_auditoria
    iniciar_log_auditoria("paso2_procesar_lote")
    procesar_excel_lote()
    input("\nPresiona ENTER para salir...")
