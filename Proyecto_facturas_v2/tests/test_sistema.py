# test_sistema.py — Tests del núcleo. Correr con VERIFICAR.bat o:
#   python -m unittest discover -s Proyecto_facturas_v2/tests -v
# No tocan la red ni Outlook: todo corre en carpetas temporales (ver _entorno.py).
import base64
import glob
import importlib
import json
import os
import re
import shutil
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _entorno  # noqa: E402  (debe ir antes de importar el proyecto)

try:
    import pymupdf as fitz  # PyMuPDF >= 1.24
except ImportError:  # versiones viejas
    import fitz
import pandas as pd  # noqa: E402

import config  # noqa: E402
import estado  # noqa: E402
import notificador_proveedores  # noqa: E402
import notificador_sectores  # noqa: E402
import procesador_core as pc  # noqa: E402
import qr_afip  # noqa: E402
import reporter  # noqa: E402

paso1 = importlib.import_module("1_preparar_lote")
paso2 = importlib.import_module("2_procesar_lote")

FIXTURES = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures")


# ─── Generadores de PDFs de prueba ───────────────────────────────────────────
def crear_pdf(ruta, paginas, imagen_png=None):
    doc = fitz.open()
    for texto in paginas:
        page = doc.new_page()
        y = 60
        for linea in texto.split("\n"):
            page.insert_text((50, y), linea, fontsize=10)
            y += 14
        if imagen_png and page.number == 0:
            page.insert_image(fitz.Rect(400, 600, 550, 750), stream=imagen_png)
    doc.save(ruta)
    doc.close()
    return ruta


def editar_excel_validacion(ruta, hoja, archivo, **cambios):
    """Simula al usuario: cambia celdas de la fila de `archivo` en una hoja del Excel del Paso 1."""
    import openpyxl
    wb = openpyxl.load_workbook(ruta)
    ws = wb[hoja]
    cols = {c.value: c.column for c in ws[1]}
    for fila in range(2, ws.max_row + 1):
        if ws.cell(row=fila, column=cols["Archivo_Original"]).value == archivo:
            for col, valor in cambios.items():
                ws.cell(row=fila, column=cols[col]).value = valor
            break
    else:
        raise AssertionError(f"{archivo} no está en la hoja {hoja}")
    wb.save(ruta)


def url_qr(tipo_cmp=1, fecha="2026-03-10", cuit=30711111111, nro=1234, importe=12100.0):
    data = {"ver": 1, "fecha": fecha, "cuit": cuit, "ptoVta": 2, "tipoCmp": tipo_cmp, "nroCmp": nro,
            "importe": importe, "moneda": "PES", "ctz": 1, "tipoDocRec": 80,
            "nroDocRec": 30696428898, "tipoCodAut": "E", "codAut": 70417054367476}
    p = base64.b64encode(json.dumps(data).encode()).decode()
    return f"https://www.afip.gob.ar/fe/qr/?p={p}"


def png_qr(texto):
    """PNG de un QR usando zxing-cpp (o qrcode si está). None si no hay generador."""
    try:
        import zxingcpp
        import numpy as np
        escritor = getattr(zxingcpp, "write_barcode", None)
        if escritor is not None:
            img = np.asarray(escritor(zxingcpp.BarcodeFormat.QRCode, texto, 400, 400))
        else:
            img = np.asarray(zxingcpp.create_barcode(texto, zxingcpp.BarcodeFormat.QRCode).to_image(scale=8))
        img = np.ascontiguousarray(img.astype("uint8"))
        if img.ndim == 3:
            img = np.ascontiguousarray(img[:, :, 0])
        pix = fitz.Pixmap(fitz.csGRAY, img.shape[1], img.shape[0], img.tobytes(), 0)
        return pix.tobytes("png")
    except Exception:
        pass
    try:
        import io
        import qrcode
        buf = io.BytesIO()
        qrcode.make(texto).save(buf, format="PNG")
        return buf.getvalue()
    except Exception:
        return None


TEXTO_FACTURA = """FACTURA A    N° 0003-00012345
PROVEEDOR EJEMPLO S.R.L.
CUIT: 30-71111111-1
Fecha de Emisión: 15/08/2025
Cliente: TELCOM VENTURES DE ARGENTINA S.A.  CUIT 30-69642889-8
Cod  Descripcion                 Cant   P.Unit      Subtotal
A1   Alquiler de volquete 6m3    2      5.000,00    10.000,00
Subtotal: $ 10.000,00
IVA 21%: $ 2.100,00
Percepción IIBB: $ 300,00
Importe Total: $ 12.400,00
CAE N°: 70417054367476   Fecha Vto. CAE: 25/08/2025"""

TEXTO_RECIBO = """VOLQUETES Y TRANSPORTES MARINO S.A.
Recibo: 0002-00032472
DOCUMENTO NO VALIDO COMO FACTURA
Keops 360
Importe 70417054367476
Recibimos de TELCOM VENTURES la suma de pesos..."""


class TestReglas(unittest.TestCase):
    def test_parsear_monto(self):
        self.assertEqual(pc.parsear_monto("1.234.567,89"), 1234567.89)
        self.assertEqual(pc.parsear_monto("1,234.56"), 1234.56)
        self.assertEqual(pc.parsear_monto("12.100"), 12100.0)
        self.assertEqual(pc.parsear_monto("99,5"), 99.5)
        self.assertEqual(pc.parsear_monto("12400.0"), 12400.0)
        self.assertIsNone(pc.parsear_monto("nan"))

    def test_bug01_mes_desde_fecha_emision(self):
        self.assertEqual(pc.nombre_mes_desde_fecha("15/08/2025"), "AGOSTO")
        self.assertEqual(pc.nombre_mes_desde_fecha("2026-03-10"), "MARZO")
        self.assertEqual(pc.nombre_mes_desde_fecha("", defecto="X"), "X")
        self.assertEqual(pc.nombre_mes_desde_fecha("basura", defecto="X"), "X")

    def test_bug02_recibo_rechazado_aunque_remitente_confiable(self):
        self.assertFalse(pc.es_factura_valida(TEXTO_RECIBO, "facturacion@marinosa.com.ar"))
        self.assertFalse(pc.es_factura_valida(TEXTO_RECIBO))

    def test_remitente_confiable_relaja_cae(self):
        self.assertTrue(pc.es_factura_valida("Factura de servicio mensual", "facturacion@marinosa.com.ar"))
        self.assertFalse(pc.es_factura_valida("Factura de servicio mensual"))

    def test_factura_con_cae(self):
        self.assertTrue(pc.es_factura_valida(TEXTO_FACTURA))

    def test_palabra_prohibida_sin_cae(self):
        self.assertFalse(pc.es_factura_valida("PRESUPUESTO 0001-00000001 para cotizar"))

    def test_nota_credito_con_acento(self):
        ruta = crear_pdf(os.path.join(_entorno.BASE, "nc.pdf"), [TEXTO_FACTURA.replace("FACTURA A", "NOTA DE CRÉDITO A")])
        ok, datos = pc.extraer_datos_pdf(ruta)
        self.assertTrue(ok)
        self.assertEqual(datos["tipo"], "NC")

    def test_importes_e_items(self):
        imp = pc.extraer_importes(TEXTO_FACTURA)
        self.assertEqual(imp["neto"], 10000.0)
        self.assertEqual(imp["iva_21"], 2100.0)
        self.assertEqual(imp["otros_impuestos"], 300.0)
        self.assertEqual(imp["total"], 12400.0)
        items = pc.extraer_items(TEXTO_FACTURA)
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0]["precio_unitario"], 5000.0)
        self.assertEqual(items[0]["cantidad"], 2.0)

    def test_total_no_confunde_subtotal(self):
        self.assertIsNone(pc.extraer_importes("Subtotal: $ 10.000,00")["total"])

    def test_extraccion_pdf_factura(self):
        ruta = crear_pdf(os.path.join(_entorno.BASE, "fc.pdf"), [TEXTO_FACTURA])
        ok, datos = pc.extraer_datos_pdf(ruta)
        self.assertTrue(ok, datos)
        self.assertEqual(datos["numero"], "12345")
        self.assertEqual(datos["cuit"], "30711111111")
        self.assertEqual(datos["fecha_emision"], "15/08/2025")
        self.assertEqual(datos["total"], 12400.0)

    def test_recibo_adjunto_no_tumba_factura(self):
        ruta = crear_pdf(os.path.join(_entorno.BASE, "fc_mas_recibo.pdf"), [TEXTO_FACTURA, TEXTO_RECIBO])
        ok, datos = pc.extraer_datos_pdf(ruta)
        self.assertTrue(ok, datos)

    def test_recibo_pdf_rechazado(self):
        ruta = crear_pdf(os.path.join(_entorno.BASE, "recibo.pdf"), [TEXTO_RECIBO])
        ok, motivo = pc.extraer_datos_pdf(ruta, remitente="facturacion@marinosa.com.ar")
        self.assertFalse(ok)
        self.assertIn("no válido como factura", motivo)


class TestQR(unittest.TestCase):
    def test_parsear_url(self):
        d = qr_afip.interpretar_qr(qr_afip.parsear_url_qr(url_qr()))
        self.assertTrue(d["es_aceptado"])
        self.assertEqual(d["fecha_emision"], "10/03/2026")
        self.assertEqual(d["numero"], "1234")
        self.assertEqual(d["cuit"], "30711111111")

    def test_recibo_por_qr(self):
        d = qr_afip.interpretar_qr(qr_afip.parsear_url_qr(url_qr(tipo_cmp=9)))
        self.assertTrue(d["es_recibo"])
        self.assertFalse(pc.es_factura_valida("Factura CAE 70417054367476", qr=d))

    def test_url_no_afip(self):
        self.assertIsNone(qr_afip.parsear_url_qr("https://example.com/?p=abc"))

    def test_qr_en_pdf(self):
        png = png_qr(url_qr())
        if png is None or not qr_afip.hay_decodificador_qr():
            self.skipTest("Sin generador/decodificador de QR instalado")
        ruta = crear_pdf(os.path.join(_entorno.BASE, "qr.pdf"), ["Comprobante sin texto de CAE"], imagen_png=png)
        qr = qr_afip.leer_qr_afip(ruta)
        self.assertIsNotNone(qr)
        ok, datos = pc.extraer_datos_pdf(ruta)
        self.assertTrue(ok, datos)
        self.assertEqual(datos["fecha_emision"], "10/03/2026")
        self.assertEqual(datos["total"], 12100.0)


class TestReporter(unittest.TestCase):
    def test_lee_reporte_viejo_sin_corromper(self):
        df = reporter.leer_tabla_html(os.path.join(FIXTURES, "reporte_maestro_v2.html"))
        self.assertEqual(len(df), 2)                        # sin la fila vacía de filtros
        self.assertIn("Fecha Carga", df.columns)            # "Fecha" vieja = fecha de carga
        self.assertEqual(df.iloc[0]["Nro Comprobante"], "47336")
        self.assertEqual(df.iloc[0]["OC"], "21095")
        self.assertEqual(df.iloc[0]["Subtotal"], "10.000,00")

    def test_historial_detecta_duplicados(self):
        hechas = reporter.obtener_facturas_procesadas(os.path.join(FIXTURES, "reporte_maestro_v2.html"))
        self.assertIn(("NUAGE S.A.", "47336"), hechas)      # antes devolvía "47336.0" y nunca coincidía

    def test_parsear_nombre(self):
        info = reporter.parsear_nombre_aprobado("(VISA CORPO) (AGOSTO) PROVEEDOR SA FC 1234 RRHH -OC 21095.pdf")
        self.assertEqual(info["Razón Social"], "PROVEEDOR SA")
        self.assertEqual(info["Nro Comprobante"], "1234")
        self.assertEqual(info["OC"], "21095")
        self.assertEqual(info["Sector"], "RRHH")

    def test_html_escapa(self):
        ruta = os.path.join(_entorno.BASE, "esc.html")
        reporter._escribir_html(pd.DataFrame([{"Razón Social": "A & B <SRL>", "Nro Comprobante": "1"}]), ruta, "t")
        contenido = open(ruta, encoding="utf-8").read()
        self.assertIn("A &amp; B &lt;SRL&gt;", contenido)


class TestFlujoCompleto(unittest.TestCase):
    """Paso 1 -> Excel -> Paso 2 -> reportes -> notificación, en carpetas temporales."""

    @classmethod
    def setUpClass(cls):
        a = config.CARPETA_A
        crear_pdf(os.path.join(a, "factura_agosto.pdf"), [TEXTO_FACTURA])
        crear_pdf(os.path.join(a, "recibo_marino.pdf"), [TEXTO_RECIBO])
        estado.agregar_remitentes({"recibo_marino.pdf": "facturacion@marinosa.com.ar"})

    def test_flujo(self):
        paso1.generar_excel_lote()
        df = paso2.leer_excel_validacion(paso1.EXCEL_VALIDACION)
        filas = {r["Archivo_Original"]: r for _, r in df.iterrows()}
        self.assertEqual(filas["recibo_marino.pdf"]["Acción"], "RECHAZAR")
        fc = filas["factura_agosto.pdf"]
        self.assertEqual(fc["Acción"], "APROBAR")
        self.assertIn("(AGOSTO)", fc["Nombre_Previsto"])   # BUG-01: mes de la factura, no el actual
        self.assertEqual(fc["Fecha_Emision"], "15/08/2025")
        self.assertEqual(fc["Enviar_Confirmacion"], "NO")

        # El usuario edita el sector en la hoja Revisar (el nombre se arma solo con el sector nuevo)
        editar_excel_validacion(paso1.EXCEL_VALIDACION, "Revisar", "factura_agosto.pdf", Sector="ADM")

        paso2.procesar_excel_lote()

        compras = [f for f in os.listdir(config.CARPETA_COMPRAS) if f.lower().endswith(".pdf")]
        self.assertEqual(len(compras), 1)                    # MEJ-03: directo a \Compras
        self.assertTrue(compras[0].startswith("(AGOSTO)"))
        self.assertTrue(compras[0].endswith(" ADM.pdf"), compras[0])
        self.assertTrue(os.listdir(os.path.join(config.CARPETA_AUTORIZACION, "ADM")))
        self.assertIn("recibo_marino.pdf", os.listdir(config.CARPETA_B))

        registro = estado.cargar_registro()
        self.assertEqual(registro[compras[0]]["fecha_emision"], "15/08/2025")
        self.assertEqual(registro[compras[0]]["total"], 12400.0)
        self.assertEqual(len(registro[compras[0]]["items"]), 1)

        maestro = reporter.leer_tabla_html(config.REPORTE_MAESTRO_HTML)
        self.assertEqual(maestro.iloc[0]["Fecha Emisión"], "15/08/2025")   # BUG-04
        self.assertTrue(os.path.exists(config.REPORTE_DETALLADO_HTML))      # MEJ-02
        self.assertTrue(os.path.exists(config.REPORTE_MAESTRO_EXCEL))
        self.assertTrue(glob.glob(os.path.join(config.LOGS_DIR, "notificaciones", "*ADM*.html")))

        # Regeneración completa: conserva datos y no duplica
        reporter.generar_todos_los_reportes(incluir_oc=False)
        maestro = reporter.leer_tabla_html(config.REPORTE_MAESTRO_HTML)
        self.assertEqual(len(maestro), 1)
        self.assertEqual(maestro.iloc[0]["Fecha Emisión"], "15/08/2025")
        self.assertEqual(maestro.iloc[0]["Total"], "12.400,00")

        # La misma factura vuelve a entrar: debe marcarse como duplicada del historial
        crear_pdf(os.path.join(config.CARPETA_A, "factura_agosto_reenvio.pdf"), [TEXTO_FACTURA])
        paso1.generar_excel_lote()
        df2 = paso2.leer_excel_validacion(paso1.EXCEL_VALIDACION)
        fila = df2[df2["Archivo_Original"] == "factura_agosto_reenvio.pdf"].iloc[0]
        self.assertEqual(fila["Acción"], "RECHAZAR")
        self.assertIn("HISTORIAL", fila["Estado_Historial"])


class TestVarios(unittest.TestCase):
    def test_clasificar_accion(self):
        c = paso2.clasificar_accion
        self.assertEqual(c("Aprobar"), "APROBAR")
        self.assertEqual(c("REVISIÓN"), "REVISION")
        self.assertEqual(c("rechazar"), "RECHAZAR")
        self.assertEqual(c("no"), "RECHAZAR")
        self.assertIsNone(c("nan"))
        self.assertIsNone(c("quizas"))

    def test_sector_editado_se_refleja_en_nombre(self):
        a = paso2.ajustar_sector_en_nombre
        self.assertEqual(a("(AGOSTO) X SA FC 12 GENERAL.pdf", "ADM"), "(AGOSTO) X SA FC 12 ADM.pdf")
        self.assertEqual(a("(AGOSTO) X SA FC 12 GENERAL -OC 5.pdf", "RRHH"), "(AGOSTO) X SA FC 12 RRHH -OC 5.pdf")
        self.assertEqual(a("nombre libre.pdf", "ADM"), "nombre libre.pdf")

    def test_razon_social_desde_texto(self):
        self.assertEqual(pc._extraer_razon_social(TEXTO_FACTURA), "PROVEEDOR EJEMPLO S.R.L.")
        self.assertEqual(pc._extraer_razon_social("Alquiler de casa\nTELCOM VENTURES DE ARGENTINA S.A."), "")

    def test_cuit_digito_verificador(self):
        self.assertTrue(pc.cuit_valido("30-69642889-8"))      # TELCOM
        self.assertTrue(pc.cuit_valido("33714232199"))
        self.assertFalse(pc.cuit_valido("30711111118"))
        # Un número de 11 dígitos inválido no le gana al CUIT real aunque aparezca antes
        self.assertEqual(pc._cuits_proveedor("Ref 30123456780\nCUIT 33-71423219-9")[0], "33714232199")

    def test_notificador_construye_mail(self):
        asunto, cuerpo = notificador_sectores.construir_email("RRHH", [
            {"razon_social": "A & B", "numero": "1", "tipo": "FC", "total": 1500.5, "fecha_emision": "01/01/2026"}])
        self.assertIn("[RRHH]", asunto)
        self.assertIn("A &amp; B", cuerpo)
        self.assertIn("1.500,50", cuerpo)

    def test_estado_json_atomico(self):
        ruta = os.path.join(_entorno.BASE, "x.json")
        estado.guardar_json(ruta, {"a": 1})
        self.assertEqual(estado.cargar_json(ruta, {}), {"a": 1})
        self.assertFalse(os.path.exists(ruta + ".tmp"))

    def test_monitor_solo_pdf_sueltos(self):
        import monitor_compras
        sub = os.path.join(config.CARPETA_COMPRAS, "fc a subir")
        os.makedirs(sub, exist_ok=True)
        crear_pdf(os.path.join(sub, "viejo.pdf"), ["x"])
        foto = monitor_compras.foto_actual()
        self.assertFalse(any("fc a subir" in p for p in foto))   # MEJ-04

    def test_reglas_factura_visa(self):
        # 1. Funciones auxiliares de procesador_core
        self.assertEqual(pc.formatear_monto_prefijo(176428), "$176428")
        self.assertEqual(pc.formatear_monto_prefijo("167786.20"), "$167786.2")
        self.assertEqual(pc.formatear_monto_prefijo("1.425,55"), "$1425.55")
        self.assertEqual(pc.carpeta_mes_desde_fecha("15/09/2026"), ("2026", "09 - SEPTIEMBRE"))
        self.assertEqual(pc.carpeta_mes_desde_fecha("05/10/2026"), ("2026", "10 - OCTUBRE"))

        # 2. Paso 2 procesando factura con tarjeta
        pdf_visa = os.path.join(config.CARPETA_A, "factura_visa_test.pdf")
        crear_pdf(pdf_visa, [TEXTO_FACTURA])
        datos_df = [{
            "Archivo_Original": "factura_visa_test.pdf",
            "Ver_PDF": "link",
            "Empresa": "TELCOM VENTURES",
            "Razón_Social": "PROVEEDOR VISA SA",
            "Sector": "ADM",
            "Tipo": "FC",
            "Nro_Comprobante": "99991111",
            "Fecha_Emision": "18/09/2026",
            "Subtotal": "10000.00",
            "Total": "12100.00",
            "OC_Detectada": "",
            "Adjuntos_Extra": "",
            "Tarjeta": "SI",
            "Autorizar_Directo": "NO",
            "Nombre_Propuesto": "(SEPTIEMBRE) PROVEEDOR VISA SA FC 99991111 ADM",
            "Estado_Historial": "NUEVA",
            "Acción": "APROBAR",
        }]
        pd.DataFrame(datos_df).to_excel(paso2.EXCEL_VALIDACION, index=False)
        paso2.procesar_excel_lote()

        # Debe tener prefijo de monto y (VISA CORPO)
        archivos_compras = [f for f in os.listdir(config.CARPETA_COMPRAS) if "99991111" in f]
        self.assertTrue(len(archivos_compras) == 1)
        nom_fc = archivos_compras[0]
        self.assertTrue(nom_fc.startswith("$12100"))
        self.assertIn("(VISA CORPO)", nom_fc)

        # NO debe estar en AUTORIZACION DE FACTURAS
        aut_dir = os.path.join(config.CARPETA_AUTORIZACION, "ADM", "AUTORIZADA")
        self.assertFalse(os.path.exists(os.path.join(aut_dir, nom_fc)))
        aut_sec = os.path.join(config.CARPETA_AUTORIZACION, "ADM")
        self.assertFalse(os.path.exists(os.path.join(aut_sec, nom_fc)))

        # Debe estar en RESUMENES VISA / 2026 / facturas visa (año de la fecha de emisión)
        sub_visa = pc.carpeta_facturas_visa("18/09/2026")
        self.assertTrue(sub_visa.endswith(os.path.join("2026", "facturas visa")))
        self.assertTrue(os.path.exists(os.path.join(sub_visa, nom_fc)))

    def test_bug08_oc_solo_como_palabra_y_pdf_exacto(self):
        import oc_manager
        rx = pc.REGLAS_EXTRACCION["rx_oc"]
        def oc(t):
            m = re.search(rx, t, re.IGNORECASE)
            return m.group(1) if m else None
        # Antes: "Doc"/"Proc" se leían como OC
        self.assertIsNone(oc("Tipo Doc: 20123456"))
        self.assertIsNone(oc("Doc 4521"))
        self.assertIsNone(oc("Proc 2024 servicio"))
        self.assertEqual(oc("OC 21029"), "21029")
        self.assertEqual(oc("Soporte 6hs - OC N° 21026"), "21026")
        self.assertEqual(oc("ORDEN DE COMPRA\n        21080"), "21080")
        self.assertEqual(oc("Orden de compra: 20865"), "20865")
        # El PDF de la OC se busca por número completo
        for f in ("21029 ERICNET.pdf", "5210.pdf"):
            crear_pdf(os.path.join(config.CARPETA_OC, f), ["OC"])
        self.assertIsNone(oc_manager.buscar_pdf_oc("210"))
        self.assertEqual(os.path.basename(oc_manager.buscar_pdf_oc("21029")), "21029 ERICNET.pdf")
        self.assertEqual(os.path.basename(oc_manager.buscar_pdf_oc("5210")), "5210.pdf")
        # Dos candidatos ambiguos: no adjunta ninguno
        crear_pdf(os.path.join(config.CARPETA_OC, "OC 21029 reemplazo.pdf"), ["OC"])
        self.assertIsNone(oc_manager.buscar_pdf_oc("21029"))

    def test_bug09_maestro_ilegible_no_pierde_historial(self):
        ruta = os.path.join(_entorno.BASE, "maestro_roto.html")
        contenido = "<html><body>tabla a medio escribir"
        with open(ruta, "w", encoding="utf-8") as f:
            f.write(contenido)
        with self.assertRaises(reporter.ErrorLecturaReporte):
            reporter.leer_tabla_html(ruta, estricto=True)
        self.assertIsNone(reporter.agregar_al_reporte_maestro(
            [{"Razón Social": "NUEVO SA", "Nro Comprobante": "1"}], ruta_html=ruta))
        self.assertIsNone(reporter.generar_reporte_html(ruta_html=ruta, con_sectores=False))
        with open(ruta, encoding="utf-8") as f:
            self.assertEqual(f.read(), contenido)   # no se reescribió
        # Una escritura normal deja copia de la versión anterior
        ok = os.path.join(_entorno.BASE, "maestro_ok.html")
        reporter.agregar_al_reporte_maestro([{"Razón Social": "A SA", "Nro Comprobante": "1"}], ruta_html=ok)
        reporter.agregar_al_reporte_maestro([{"Razón Social": "B SA", "Nro Comprobante": "2"}], ruta_html=ok)
        self.assertTrue(os.path.exists(ok + ".bak"))
        self.assertEqual(len(reporter.leer_tabla_html(ok)), 2)

    def test_bug10_duplicados_con_clave_canonica(self):
        c = reporter._comprobante
        indice = [
            c("SWISS MEDICAL S A", "906627", "FC", "30654855168", "1020", "A", origen="FC Swiss"),
            c("IBM", "100", "FC", origen="IBM viejo"),
            c("PROVEEDOR X SA", "150", "FC", "30711111118", "2", "A", origen="PV 2"),
            c("(PRIORIDAD) (USD) MUNRED", "4193", "FC", origen="pagada"),
            c("OTRO SA", "1", "FC", sha256="abc123", origen="archivo"),
        ]
        dup = lambda **k: reporter.buscar_duplicado({"rs": "", "nro": "", "tipo": "FC", "cuit": "", "pv": "",
                                                     "letra": "", "sha256": "", **k}, indice)
        # Antes eran falsos duplicados
        self.assertIsNone(dup(rs="SWISS MEDICAL S A", nro="906627", tipo="NC", cuit="30654855168", pv="1020"))
        self.assertIsNone(dup(rs="IBM ARGENTINA SA", nro="100"))
        self.assertIsNone(dup(rs="PROVEEDOR X SA", nro="150", cuit="30711111118", pv="5", letra="A"))
        self.assertIsNone(dup(rs="PROVEEDOR X SA", nro="150", cuit="30711111118", pv="2", letra="B"))
        # Duplicados reales
        self.assertEqual(dup(rs="Swiss Medical S.A.", nro="00906627", cuit="30654855168", pv="1020", letra="A"), "FC Swiss")
        self.assertEqual(dup(rs="PROV X CON OTRO NOMBRE", nro="150", cuit="30711111118"), "PV 2")
        self.assertEqual(dup(rs="MUNRED SRL", nro="4193"), "pagada")
        self.assertIn("mismo archivo", dup(rs="CUALQUIERA", nro="", sha256="ABC123"))
        # Nombre cargado a mano con palabras de más, u otro tipo del mismo emisor: a revisión
        indice.append(c("INTERNATIONAL HEALTH SERVICES ARGENTINA SA RECIBO POR", "24316", "FC", origen="a mano"))
        self.assertEqual(reporter.clasificar_duplicado(
            c("INTERNATIONAL HEALTH SERVICES ARGENTINA SA", "24316", "FC"), indice), ("posible", "a mano"))
        nivel, _ = reporter.clasificar_duplicado(
            c("SWISS MEDICAL S A", "906627", "NC", "30654855168", "1020", "A"), indice)
        self.assertEqual(nivel, "posible")

        # El reporte no junta una FC y una NC con el mismo número
        df = reporter._fusionar([pd.DataFrame([
            {"Razón Social": "SWISS MEDICAL S A", "Tipo": "FC", "Nro Comprobante": "906627"},
            {"Razón Social": "SWISS MEDICAL S A", "Tipo": "NC", "Nro Comprobante": "906627"}])])
        self.assertEqual(len(df), 2)

    def test_bug10_paso1_mismo_pdf_renombrado_es_duplicado(self):
        for f in glob.glob(os.path.join(config.CARPETA_A, "*")):
            if os.path.isfile(f):
                os.remove(f)
        estado.guardar_json(config.REGISTRO_FACTURAS, {})
        texto = TEXTO_FACTURA.replace("0003-00012345", "0003-00077777")
        crear_pdf(os.path.join(config.CARPETA_A, "original.pdf"), [texto])
        shutil.copy2(os.path.join(config.CARPETA_A, "original.pdf"), os.path.join(config.CARPETA_A, "reenviado.pdf"))
        # misma numeración pero otro punto de venta: NO es duplicado
        crear_pdf(os.path.join(config.CARPETA_A, "otro_pv.pdf"), [TEXTO_FACTURA.replace("0003-00012345", "0004-00077777")])
        paso1.generar_excel_lote()
        filas = {r["Archivo_Original"]: r for _, r in paso2.leer_excel_validacion(paso1.EXCEL_VALIDACION).iterrows()}
        self.assertEqual(filas["original.pdf"]["Acción"], "APROBAR")
        self.assertEqual(filas["original.pdf"]["Punto_Venta"], "3")
        self.assertEqual(filas["reenviado.pdf"]["Acción"], "RECHAZAR")
        self.assertEqual(filas["otro_pv.pdf"]["Acción"], "APROBAR")
        for f in ("original.pdf", "reenviado.pdf", "otro_pv.pdf"):
            os.remove(os.path.join(config.CARPETA_A, f))

    def _fila_aprobar(self, archivo, nro, **extra):
        fila = {"Archivo_Original": archivo, "Empresa": "TELCOM VENTURES", "Razón_Social": "PROVEEDOR EJEMPLO SRL",
                "Sector": "ADM", "Tipo": "FC", "Nro_Comprobante": nro, "Fecha_Emision": "10/10/2026",
                "Total": "100.00", "Tarjeta": "NO", "Autorizar_Directo": "NO", "Acción": "APROBAR",
                "Nombre_Propuesto": f"(OCTUBRE) PROVEEDOR EJEMPLO SRL FC {nro} ADM"}
        fila.update(extra)
        return fila

    def test_bug11_archivado_fallido_no_deja_copia_en_compras(self):
        crear_pdf(os.path.join(config.CARPETA_A, "bloqueado.pdf"), [TEXTO_FACTURA])
        pd.DataFrame([self._fila_aprobar("bloqueado.pdf", "551100")]).to_excel(paso2.EXCEL_VALIDACION, index=False)
        original = paso2.mover_archivo_seguro
        paso2.mover_archivo_seguro = lambda o, d: (False, "bloqueado por otro programa")
        try:
            paso2.procesar_excel_lote()
        finally:
            paso2.mover_archivo_seguro = original
        self.assertFalse([f for f in os.listdir(config.CARPETA_COMPRAS) if "551100" in f])
        self.assertTrue(os.path.exists(os.path.join(config.CARPETA_A, "bloqueado.pdf")))
        os.remove(os.path.join(config.CARPETA_A, "bloqueado.pdf"))
        if os.path.exists(paso2.EXCEL_VALIDACION):
            os.remove(paso2.EXCEL_VALIDACION)

    def test_bug12_paso2_registra_consumo_de_oc(self):
        crear_pdf(os.path.join(config.CARPETA_OC, "31555.pdf"), ["ORDEN DE COMPRA 31555"])
        crear_pdf(os.path.join(config.CARPETA_A, "con_oc.pdf"), [TEXTO_FACTURA])
        pd.DataFrame([self._fila_aprobar("con_oc.pdf", "551200", OC_Detectada="31555")]).to_excel(
            paso2.EXCEL_VALIDACION, index=False)
        paso2.procesar_excel_lote()
        consumos = estado.cargar_json(config.ESTADO_OC_PATH, {})
        self.assertIn("31555", consumos)
        self.assertTrue(any("551200" in f for f in consumos["31555"]))

    def test_bug13_visa_solo_con_senal_fuerte(self):
        hist = {"30111111118": (5, 5), "30222222228": (6, 16), "DIRECTVARGENTINASOCIEDADANONIMA": (8, 8)}
        ev = lambda archivo, cuit="", nombre="X", texto=False: paso1.evaluar_tarjeta(
            archivo, {"es_tarjeta": texto}, cuit, nombre, hist)
        self.assertFalse(ev("fc.pdf", texto=True)[0])                     # pie "Medios de pago: VISA"
        self.assertIn("menciona VISA", ev("fc.pdf", texto=True)[1])
        self.assertTrue(ev("(VISA CORPO) fc.pdf")[0])                     # marcada en el nombre
        self.assertTrue(ev("fc.pdf", cuit="30111111118")[0])              # siempre con tarjeta
        self.assertTrue(ev("fc.pdf", nombre="DIRECTV ARGENTINA SOCIEDAD ANONIMA")[0])
        es, nota = ev("fc.pdf", cuit="30222222228")                        # a veces con tarjeta
        self.assertFalse(es)
        self.assertIn("6 de 16", nota)
        self.assertEqual(ev("fc.pdf"), (False, ""))

        # De punta a punta: el PDF menciona VISA en el pie -> Tarjeta NO, Autorizar_Directo NO
        for f in glob.glob(os.path.join(config.CARPETA_A, "*")):
            if os.path.isfile(f):
                os.remove(f)
        texto = TEXTO_FACTURA.replace("0003-00012345", "0003-00066666") + "\nMedios de pago: transferencia o VISA"
        crear_pdf(os.path.join(config.CARPETA_A, "pie_visa.pdf"), [texto])
        paso1.generar_excel_lote()
        fila = paso2.leer_excel_validacion(paso1.EXCEL_VALIDACION).iloc[0]
        self.assertEqual(fila["Tarjeta"], "NO")
        self.assertEqual(fila["Autorizar_Directo"], "NO")
        self.assertIn("Tarjeta: revisar", fila["Motivo"])
        os.remove(os.path.join(config.CARPETA_A, "pie_visa.pdf"))

    def test_bug22_total_en_pesos_en_facturas_bimonetarias(self):
        import procesador_core
        from _textos_cps import CPS_6960854, CPS_6978371
        imp = procesador_core.extraer_importes(CPS_6960854)
        self.assertEqual(imp["total"], 5658576.30)        # no 3627.29 (columna USD)
        self.assertEqual(imp["neto"], 4563000.00)         # no 614.25 (IVA en USD)
        self.assertEqual(imp["iva_21"], 958230.00)
        self.assertEqual(imp["otros_impuestos"], 137346.30)  # IIBB 136.890 + 456,30, no "3.00 %"
        imp = procesador_core.extraer_importes(CPS_6978371)
        self.assertEqual((imp["total"], imp["neto"], imp["iva_21"]), (1347840.00, 1053000.00, 221130.00))
        # Con sort=True (lo que usa extraer_datos_pdf) la columna de totales corta el importe en letras
        ordenado = CPS_6960854.replace("cho mil quinientos\n",
                                       "cho mil quinientos          SubTotal:  u$s       2,925.00  $       4,563,000.00")
        ordenado += "\nTotal:  u$s  3,627.29"
        self.assertIsNone(procesador_core.total_en_letras(ordenado))
        imp = procesador_core.extraer_importes(ordenado, CPS_6960854)
        self.assertEqual((imp["total"], imp["neto"], imp["iva_21"]), (5658576.30, 4563000.00, 958230.00))
        self.assertEqual(procesador_core.numero_en_letras(
            "trescientos cincuenta y seis mil setecientos veintinueve"), 356729)
        self.assertEqual(procesador_core.total_en_letras("Son PESOS un millon con 05/100"), 1000000.05)
        self.assertIsNone(procesador_core.total_en_letras("Son PESOS algo raro con 00/100"))
        # QR en dólares: se pasa a pesos con la cotización; en pesos queda igual
        self.assertEqual(procesador_core.total_qr_en_pesos(
            {"importe_total": 3627.29, "moneda": "DOL", "cotizacion": 1560.0}), 5658572.4)
        self.assertEqual(procesador_core.total_qr_en_pesos({"importe_total": 12100.0, "moneda": "PES", "cotizacion": 1}), 12100.0)
        # Una factura común no cambia: el total con etiqueta coincide con el importe en letras
        texto = "Neto Gravado: 1.000,00\nIVA 21%: 210,00\nTotal: 1.210,00\nSon PESOS mil doscientos diez con 00/100"
        imp = procesador_core.extraer_importes(texto)
        self.assertEqual((imp["neto"], imp["iva_21"], imp["total"]), (1000.0, 210.0, 1210.0))

    def test_bug21_proveedor_sin_tarjeta_nunca_es_visa(self):
        # CPS COMUNICACIONES se paga por transferencia aunque la factura o el nombre digan VISA
        hist = {"30696850972": (6, 6)}
        for archivo in ("(VISA CORPO) cps.pdf", "cps.pdf"):
            es, nota = paso1.evaluar_tarjeta(archivo, {"es_tarjeta": True}, "30696850972",
                                             "CPS COMUNICACIONES S.A.", hist)
            self.assertFalse(es)
            self.assertIn("transferencia", nota)
        self.assertFalse(paso1.evaluar_tarjeta("(VISA) fc.pdf", {}, "", "CPS Comunicaciones SA", {})[0])
        # Paso 2: aunque alguien ponga Tarjeta = SI en el Excel, no queda como VISA
        roto = "$864 (VISA CORPO) $864 (VISA CORPO) (EUROSAT) (NOVIEMBRE) CPS COMUNICACIONES S.A. FC 6978371 GENERAL.pdf"
        n, emp, visa, _ = paso2._ajustar_prefijos(roto, {"Tarjeta": "SI", "CUIT": "30696850972"})
        self.assertFalse(visa)
        self.assertEqual(n, "(EUROSAT) (NOVIEMBRE) CPS COMUNICACIONES S.A. FC 6978371 GENERAL.pdf")
        n, _, visa, _ = paso2._ajustar_prefijos(roto, {"Razón_Social": "CPS COMUNICACIONES S.A."})
        self.assertFalse(visa)

    def test_bug14_proveedor_por_razon_social_sin_coincidencias_sueltas(self):
        import proveedores
        base = {"30111111118": {"nombre": "TELMEX ARGENTINA SA", "es_lista_negra": False},
                "30222222228": {"nombre": "PROVEEDOR X - LISTA NEGRA SA", "es_lista_negra": True},
                "30333333338": {"nombre": "ECOSAN S. A.", "es_lista_negra": False},
                "30444444448": {"nombre": "ECOSAN SERVICIOS SRL", "es_lista_negra": False}}
        nombre = lambda r: proveedores.buscar_proveedor("", r, base)[0]
        self.assertEqual(nombre("X"), "PROVEEDOR_DESCONOCIDO")          # antes: TELMEX ARGENTINA SA
        self.assertEqual(nombre("SA"), "PROVEEDOR_DESCONOCIDO")
        self.assertEqual(nombre("Telmex Argentina S.A."), "TELMEX ARGENTINA SA")
        self.assertEqual(nombre("ECOSAN SA"), "ECOSAN S. A.")            # igual, aunque haya otro "ECOSAN..."
        self.assertEqual(nombre("ECOSAN SERVICIOS"), "ECOSAN SERVICIOS SRL")
        self.assertEqual(nombre("NUEVO PROVEEDOR SRL"), "NUEVO PROVEEDOR SRL")

    def test_bug15_cae_requiere_mencion(self):
        self.assertFalse(pc.tiene_cae("Nro de cliente 70000123456789"))
        self.assertTrue(pc.tiene_cae("CAE N°: 76543210987654"))
        self.assertTrue(pc.tiene_cae("C.A.E.\n\n Vto. 10/10/2026\n 76543210987654"))
        self.assertTrue(pc.tiene_cae("Comprobante Autorizado ... 76543210987654"))

    def test_bug16_descarga_repasa_dias_anteriores(self):
        import auto_downloader
        estado.guardar_json(config.ESTADO_EMAILS, ["20261210093000_a@b.com_Factura", "20261215101500_c@d.com_FC"])
        self.assertEqual(auto_downloader.obtener_fecha_desde_tracking(), "08/12/2026")   # 15/12 - 7 días

    def test_bug17_bloqueo_entre_procesos(self):
        carpeta = os.path.join(_entorno.BASE, "locks")
        with estado.bloqueo("prueba", carpeta) as primero:
            self.assertTrue(primero)
            with estado.bloqueo("prueba", carpeta) as segundo:
                self.assertFalse(segundo)               # el segundo proceso no entra
        with estado.bloqueo("prueba", carpeta) as otra_vez:
            self.assertTrue(otra_vez)                   # liberado al salir
        # Un lock abandonado (proceso que se cortó) se descarta
        ruta = os.path.join(carpeta, ".viejo.lock")
        with open(ruta, "w") as f:
            f.write("x")
        os.utime(ruta, (0, 0))
        with estado.bloqueo("viejo", carpeta) as ok:
            self.assertTrue(ok)
        # Con los reportes tomados, la regeneración completa se omite
        with estado.bloqueo("reportes", reporter.carpeta_bloqueo_reportes()):
            self.assertIsNone(reporter.generar_todos_los_reportes(incluir_oc=False))

    def test_bug18_controles_fiscales_del_qr(self):
        base = {"30111111118": {"nombre": "TELMEX ARGENTINA SA", "es_lista_negra": False}}
        ok = paso1.controles_fiscales({"cuit_receptor": "30696428898", "cuit": "30111111118"}, "TELMEX ARGENTINA SA", base)
        self.assertEqual(ok, [])
        eurosat = paso1.controles_fiscales({"cuit_receptor": "33676549639"}, "X", base)
        self.assertEqual(eurosat, [])
        otro = paso1.controles_fiscales({"cuit_receptor": "30500000017"}, "X", base)
        self.assertIn("otro CUIT", otro[0])
        cuit_raro = paso1.controles_fiscales({"cuit": "30999999995"}, "TELMEX ARGENTINA SA", base)
        self.assertIn("no está en el maestro", cuit_raro[0])

    def test_bug07_prefijo_visa_no_se_duplica(self):
        # BUG-07: nombre tal como lo propone el Paso 1 para una factura con tarjeta
        nombre = "$176428 (VISA CORPO) (SEPTIEMBRE) TELMEX ARGENTINA SA FC 376625 REDES Y SOPORTE.pdf"
        n, emp, visa, monto = paso2._ajustar_prefijos(nombre, {"Tarjeta": "SI", "Empresa": "TELCOM VENTURES"})
        self.assertEqual(n, "(VISA CORPO) (SEPTIEMBRE) TELMEX ARGENTINA SA FC 376625 REDES Y SOPORTE.pdf")
        self.assertTrue(visa)
        self.assertEqual(monto, "$176428")
        # Tarjeta = NO quita la marca aunque el nombre empiece con el monto
        n, _, visa, _ = paso2._ajustar_prefijos(nombre, {"Tarjeta": "NO"})
        self.assertFalse(visa)
        self.assertNotIn("VISA", n.upper())
        # Nombre ya roto por el bug: se normaliza; EUROSAT queda después de VISA
        roto = "$864 (VISA CORPO) $864 (VISA CORPO) (EUROSAT) (NOVIEMBRE) TELECENTRO SA FC 6978371 GENERAL.pdf"
        n, emp, _, _ = paso2._ajustar_prefijos(roto, {"Tarjeta": "SI"})
        self.assertEqual(n, "(VISA CORPO) (EUROSAT) (NOVIEMBRE) TELECENTRO SA FC 6978371 GENERAL.pdf")
        self.assertEqual(emp, "EUROSAT")

        # De punta a punta por el Paso 2: un solo monto y un solo (VISA CORPO)
        crear_pdf(os.path.join(config.CARPETA_A, "visa_paso1.pdf"), [TEXTO_FACTURA])
        pd.DataFrame([{
            "Archivo_Original": "visa_paso1.pdf", "Empresa": "TELCOM VENTURES",
            "Razón_Social": "TELMEX ARGENTINA SA", "Sector": "REDES Y SOPORTE", "Tipo": "FC",
            "Nro_Comprobante": "376625", "Fecha_Emision": "18/09/2026", "Total": "176428.00",
            "Tarjeta": "SI", "Autorizar_Directo": "SI", "Acción": "APROBAR",
            "Nombre_Propuesto": "$176428 (VISA CORPO) (SEPTIEMBRE) TELMEX ARGENTINA SA FC 376625 REDES Y SOPORTE",
        }]).to_excel(paso2.EXCEL_VALIDACION, index=False)
        paso2.procesar_excel_lote()
        archivos = [f for f in os.listdir(config.CARPETA_COMPRAS) if "376625" in f]
        self.assertEqual(archivos, ["$176428 (VISA CORPO) (SEPTIEMBRE) TELMEX ARGENTINA SA FC 376625 REDES Y SOPORTE.pdf"])

    def test_bug06_anio_de_carpeta_visa_sale_de_la_fecha_de_emision(self):
        # BUG-06: el año de la carpeta de facturas VISA no puede estar fijo en 2026
        self.assertTrue(pc.carpeta_facturas_visa("03/01/2027").endswith(os.path.join("2027", "facturas visa")))
        self.assertTrue(pc.carpeta_facturas_visa("2028-02-10").endswith(os.path.join("2028", "facturas visa")))
        self.assertNotIn("{anio}", pc.carpeta_facturas_visa(""))  # sin fecha: año actual

        pdf_visa = os.path.join(config.CARPETA_A, "factura_visa_2027.pdf")
        crear_pdf(pdf_visa, [TEXTO_FACTURA])
        pd.DataFrame([{
            "Archivo_Original": "factura_visa_2027.pdf", "Empresa": "TELCOM VENTURES",
            "Razón_Social": "PROVEEDOR VISA SA", "Sector": "ADM", "Tipo": "FC",
            "Nro_Comprobante": "88882027", "Fecha_Emision": "03/01/2027", "Total": "500.00",
            "Tarjeta": "SI", "Autorizar_Directo": "NO", "Acción": "APROBAR",
            "Nombre_Propuesto": "(ENERO) PROVEEDOR VISA SA FC 88882027 ADM",
        }]).to_excel(paso2.EXCEL_VALIDACION, index=False)
        paso2.procesar_excel_lote()
        carpeta_2027 = os.path.join(_entorno.BASE, "RESUMENES VISA", "2027", "facturas visa")
        self.assertTrue(any("88882027" in f for f in os.listdir(carpeta_2027)))

    def test_recopilacion_y_confirmacion_proveedor(self):
        self.assertTrue(estado.es_mail_valido("Facturacion@Proveedor.com.ar"))
        self.assertFalse(estado.es_mail_valido("desconocido"))
        self.assertEqual(estado.limpiar_mail("DESCONOCIDO"), "")

        asunto, cuerpo = notificador_proveedores.construir_confirmacion({
            "empresa": "TELCOM VENTURES",
            "razon_social": "A & B S.A.",
            "tipo": "FC",
            "numero": "0001-00001234",
            "fecha_emision": "10/11/2026",
            "total": 2500.5,
            "oc": "12345",
        })
        self.assertIn("FC 0001-00001234", asunto)
        self.assertIn("A &amp; B S.A.", cuerpo)
        self.assertIn("2.500,50", cuerpo)
        self.assertIn("12345", cuerpo)

        # Limpiar entrada y previews previos para aislar la corrida
        for f in glob.glob(os.path.join(config.CARPETA_A, "*")):
            if os.path.isfile(f):
                os.remove(f)
        dir_conf = os.path.join(config.LOGS_DIR, "confirmaciones")
        shutil.rmtree(dir_conf, ignore_errors=True)

        fc_si = TEXTO_FACTURA.replace("0003-00012345", "0003-00077771").replace("30-71111111-1", "30-71423219-9")
        fc_no = TEXTO_FACTURA.replace("0003-00012345", "0003-00077772").replace("PROVEEDOR EJEMPLO S.R.L.", "OTRO PROVEEDOR S.A.").replace("30-71111111-1", "33-71423219-9")
        crear_pdf(os.path.join(config.CARPETA_A, "mail_si.pdf"), [fc_si])
        crear_pdf(os.path.join(config.CARPETA_A, "mail_no.pdf"), [fc_no])
        estado.agregar_remitentes({
            "mail_si.pdf": "cobranzas@provsi.com.ar",
            "mail_no.pdf": "facturas@provno.com.ar",
        })

        paso1.generar_excel_lote()
        df = paso2.leer_excel_validacion(paso1.EXCEL_VALIDACION)
        filas = {r["Archivo_Original"]: r for _, r in df.iterrows()}
        self.assertEqual(filas["mail_si.pdf"]["Mail_Remitente"], "cobranzas@provsi.com.ar")
        self.assertEqual(filas["mail_no.pdf"]["Mail_Remitente"], "facturas@provno.com.ar")
        self.assertEqual(filas["mail_si.pdf"]["Enviar_Confirmacion"], "NO")
        self.assertEqual(filas["mail_no.pdf"]["Enviar_Confirmacion"], "NO")

        # Solo uno marcado para enviar confirmación (columna de la hoja Datos)
        editar_excel_validacion(paso1.EXCEL_VALIDACION, "Datos", "mail_si.pdf", Enviar_Confirmacion="SI")

        paso2.procesar_excel_lote()

        mails = estado.cargar_mails_proveedores()
        mails_aplanados = {m for info in mails.values() for m in info.get("mails", [])}
        self.assertIn("cobranzas@provsi.com.ar", mails_aplanados)
        self.assertIn("facturas@provno.com.ar", mails_aplanados)
        self.assertTrue(os.path.exists(config.EXCEL_MAILS_PROVEEDORES))

        df_mails = pd.read_excel(config.EXCEL_MAILS_PROVEEDORES, dtype=str)
        self.assertIn("cobranzas@provsi.com.ar", set(df_mails["Mail Principal"]))
        self.assertIn("facturas@provno.com.ar", set(df_mails["Mail Principal"]))

        previews = glob.glob(os.path.join(dir_conf, "*.html"))
        self.assertEqual(len(previews), 1)
        with open(previews[0], encoding="utf-8") as f:
            html_prev = f.read()
        self.assertIn("cobranzas@provsi.com.ar", html_prev)
        self.assertIn("77771", html_prev)

    def test_facturas_pagadas_quedan_como_procesadas_sin_abrir_pdf(self):
        dir_pagadas = os.path.join(_entorno.BASE, "Facturas a pagar", "2026", "Legajo_66918")
        os.makedirs(dir_pagadas, exist_ok=True)
        ruta_maestro_tmp = os.path.join(_entorno.BASE, "Reporte_Maestro_Pagadas_Test.html")
        try:
            # Archivos que NO son PDF válidos (si el código intentara abrirlos, fallaría o se guardaría en caché)
            for nom in (
                "(PRIORIDAD) (USD) MUNRED FC 4193 OC 21062.pdf",
                "(marzo)SCS  NET SRL FC 156 NO LLEVA OC.pdf",
                "66918 - MUNRED.pdf",
                "Cheque11191_MUNRED SRL_30717526321.pdf",
            ):
                with open(os.path.join(dir_pagadas, nom), "w", encoding="utf-8") as f:
                    f.write("NO_ABRIR")

            for p in (config.CACHE_PAGADAS_PATH, config.CACHE_DATOS_PDF, ruta_maestro_tmp):
                if os.path.exists(p):
                    os.remove(p)
            for f in glob.glob(os.path.join(config.CARPETA_A, "*")):
                if os.path.isfile(f):
                    os.remove(f)

            fc_munred = (TEXTO_FACTURA
                         .replace("PROVEEDOR EJEMPLO S.R.L.", "MUNRED SRL")
                         .replace("0003-00012345", "0001-00004193")
                         .replace("30-71111111-1", "30-71752632-1"))
            fc_scs = (TEXTO_FACTURA
                      .replace("PROVEEDOR EJEMPLO S.R.L.", "SCS NET S.R.L.")
                      .replace("0003-00012345", "0001-00000156")
                      .replace("30-71111111-1", "30-71367080-0"))
            crear_pdf(os.path.join(config.CARPETA_A, "munred_reenvio.pdf"), [fc_munred])
            crear_pdf(os.path.join(config.CARPETA_A, "scs_reenvio.pdf"), [fc_scs])

            # Paso 1 debe detectarlas como YA PROCESADAS aunque el Reporte Maestro aún no exista
            orig_maestro = paso1.REPORTE_MAESTRO_HTML
            paso1.REPORTE_MAESTRO_HTML = ruta_maestro_tmp
            try:
                paso1.generar_excel_lote()
            finally:
                paso1.REPORTE_MAESTRO_HTML = orig_maestro

            df = paso2.leer_excel_validacion(paso1.EXCEL_VALIDACION)
            filas = {r["Archivo_Original"]: r for _, r in df.iterrows()}
            self.assertEqual(filas["munred_reenvio.pdf"]["Acción"], "RECHAZAR")
            self.assertIn("HISTORIAL", filas["munred_reenvio.pdf"]["Estado_Historial"])
            self.assertEqual(filas["scs_reenvio.pdf"]["Acción"], "RECHAZAR")
            self.assertIn("HISTORIAL", filas["scs_reenvio.pdf"]["Estado_Historial"])
            self.assertTrue(os.path.exists(config.CACHE_PAGADAS_PATH))

            # Regenerar Reporte Maestro: debe registrar ambas pagadas SIN leer esos PDFs
            reporter.generar_reporte_html(ruta_html=ruta_maestro_tmp, con_sectores=False)
            df_m = reporter.leer_tabla_html(ruta_maestro_tmp)
            nros = set(df_m["Nro Comprobante"])
            self.assertIn("4193", nros)
            self.assertIn("156", nros)
            fila_m = df_m[df_m["Nro Comprobante"] == "4193"].iloc[0]
            self.assertEqual(fila_m["Etapa Contable"], "PAGADA")
            self.assertEqual(fila_m["Estado"], "AUTORIZADA")
            cache_pdf = estado.cargar_json(config.CACHE_DATOS_PDF, {})
            self.assertNotIn("(PRIORIDAD) (USD) MUNRED FC 4193 OC 21062.pdf", cache_pdf)
        finally:
            shutil.rmtree(os.path.join(_entorno.BASE, "Facturas a pagar"), ignore_errors=True)
            if os.path.exists(config.CACHE_PAGADAS_PATH):
                os.remove(config.CACHE_PAGADAS_PATH)


class TestValidacionExcel(unittest.TestCase):
    """MEJ-06: Excel del Paso 1 con hoja Revisar corta + hoja Datos oculta."""

    def setUp(self):
        for f in glob.glob(os.path.join(config.CARPETA_A, "*")):
            if os.path.isfile(f):
                os.remove(f)
        shutil.rmtree(config.CARPETA_ADJUNTOS, ignore_errors=True)

    def _factura(self, archivo, nro, proveedor="PROVEEDOR EJEMPLO S.R.L.", cuit="30-71111111-1"):
        texto = (TEXTO_FACTURA.replace("0003-00012345", f"0003-{int(nro):08d}")
                 .replace("PROVEEDOR EJEMPLO S.R.L.", proveedor).replace("30-71111111-1", cuit))
        return crear_pdf(os.path.join(config.CARPETA_A, archivo), [texto])

    def test_estructura_hojas_y_orden(self):
        import openpyxl
        ruta = os.path.join(_entorno.BASE, "estructura.xlsx")
        filas = [
            {"Archivo_Original": "a.pdf", "Acción": "APROBAR", "Proveedor": "AAA", "Tipo": "FC",
             "Nro_Comprobante": "1", "Estado_Historial": "NUEVA", "Sector": "ADM", "Destino": "SECTOR"},
            {"Archivo_Original": "b.pdf", "Acción": "RECHAZAR", "Proveedor": "BBB", "Tipo": "FC",
             "Nro_Comprobante": "2", "Estado_Historial": "YA PROCESADA (HISTORIAL)", "Motivo": "Duplicada: x"},
            {"Archivo_Original": "c.pdf", "Acción": "REVISION", "Proveedor": "CCC", "Tipo": "NC",
             "Nro_Comprobante": "3", "Estado_Historial": "NUEVA", "Motivo": "Tarjeta: revisar"},
        ]
        paso1.guardar_excel_validacion(ruta, filas)
        wb = openpyxl.load_workbook(ruta)
        self.assertEqual(wb.sheetnames[0], "Revisar")
        self.assertEqual(wb["Revisar"].sheet_state, "visible")
        self.assertEqual(wb["Datos"].sheet_state, "hidden")
        self.assertEqual(wb["Listas"].sheet_state, "hidden")
        ws = wb["Revisar"]
        self.assertEqual([c.value for c in ws[1]], paso1.COLUMNAS_REVISAR)
        self.assertLessEqual(len(paso1.COLUMNAS_REVISAR), 10)
        cols = {c.value: c.column for c in ws[1]}
        # Primero lo que hay que mirar
        self.assertEqual([ws.cell(row=r, column=cols["Acción"]).value for r in (2, 3, 4)],
                         ["REVISION", "RECHAZAR", "APROBAR"])
        self.assertEqual(ws.cell(row=2, column=cols["Comprobante"]).value, "NC 3")
        self.assertEqual(ws.cell(row=3, column=cols["Alerta"]).value, "YA PROCESADA (HISTORIAL) | Duplicada: x")
        self.assertIn(ws.cell(row=4, column=cols["Alerta"]).value, ("", None))
        # Listas desplegables: Acción, Destino y Sector (de la hoja Listas)
        formulas = {dv.formula1 for dv in ws.data_validations.dataValidation}
        self.assertIn('"SECTOR,DIRECTA,VISA"', formulas)
        self.assertTrue(any(f.startswith("Listas!") for f in formulas))
        sectores = {c.value for c in wb["Listas"]["A"]}
        self.assertTrue({"ADM", "GENERAL", "RRHH"} <= sectores)
        self.assertTrue(ws.conditional_formatting)

    def test_destino_comprobante_y_nombre_manual(self):
        self._factura("directa.pdf", 880001)
        self._factura("visa.pdf", 880002, proveedor="OTRO VISA S.A.", cuit="30-72222222-2")
        self._factura("manual.pdf", 880003, proveedor="TERCERO S.A.", cuit="30-73333333-3")
        paso1.generar_excel_lote()
        lote = estado.cargar_json(config.LOTE_DATOS_PATH, {})
        self.assertEqual(lote["directa.pdf"]["subtotal"], pc.extraer_datos_pdf(
            os.path.join(config.CARPETA_A, "directa.pdf"))[1].get("subtotal"))
        ruta = paso1.EXCEL_VALIDACION
        editar_excel_validacion(ruta, "Revisar", "directa.pdf", Destino="DIRECTA", Sector="RRHH",
                                Comprobante="FC 880011", Proveedor="PROVEEDOR CORREGIDO SRL")
        editar_excel_validacion(ruta, "Revisar", "visa.pdf", Destino="VISA")
        editar_excel_validacion(ruta, "Datos", "manual.pdf", Nombre_Manual="NOMBRE A MANO ADM")
        paso2.procesar_excel_lote()

        compras = os.listdir(config.CARPETA_COMPRAS)
        self.assertIn("(AGOSTO) PROVEEDOR CORREGIDO SRL FC 880011 RRHH.pdf", compras)
        self.assertTrue(os.path.exists(os.path.join(config.CARPETA_AUTORIZACION, "RRHH", "AUTORIZADA",
                                                    "(AGOSTO) PROVEEDOR CORREGIDO SRL FC 880011 RRHH.pdf")))
        visa = [f for f in compras if "880002" in f]
        self.assertEqual(len(visa), 1)
        self.assertRegex(visa[0], r"^\$\d+ \(VISA CORPO\) \(AGOSTO\) ")
        self.assertIn("NOMBRE A MANO GENERAL.pdf", compras)   # el sector de la fila manda
        registro = estado.cargar_registro()
        self.assertEqual(registro["(AGOSTO) PROVEEDOR CORREGIDO SRL FC 880011 RRHH.pdf"]["numero"], "880011")
        self.assertEqual(registro["(AGOSTO) PROVEEDOR CORREGIDO SRL FC 880011 RRHH.pdf"]["estado"], "AUTORIZADA")

    def test_adjuntos_por_carpeta(self):
        self._factura("con_adjunto.pdf", 880101)
        carpeta = os.path.join(config.CARPETA_ADJUNTOS, "con_adjunto")
        os.makedirs(carpeta)
        crear_pdf(os.path.join(carpeta, "remito.pdf"), ["REMITO 1"])
        paso1.generar_excel_lote()
        fila = paso2.leer_excel_validacion(paso1.EXCEL_VALIDACION).iloc[0]
        import openpyxl
        ws = openpyxl.load_workbook(paso1.EXCEL_VALIDACION)["Revisar"]
        cols = {c.value: c.column for c in ws[1]}
        self.assertIn("Adjuntos: 1 PDF", ws.cell(row=2, column=cols["Alerta"]).value)
        self.assertEqual(fila["Acción"], "APROBAR")
        paso2.procesar_excel_lote()
        final = [f for f in os.listdir(config.CARPETA_COMPRAS) if "880101" in f]
        self.assertEqual(len(final), 1)
        with fitz.open(os.path.join(config.CARPETA_COMPRAS, final[0])) as doc:
            self.assertEqual(doc.page_count, 2)
        self.assertFalse(os.path.exists(carpeta))
        self.assertTrue(os.path.exists(os.path.join(config.CARPETA_ADJUNTOS, "_procesados", "con_adjunto", "remito.pdf")))

    def test_confirmacion_por_regla_de_proveedor(self):
        self._factura("confirma.pdf", 880201, proveedor="CONFIRMA S.A.", cuit="30-74444444-4")
        self._factura("no_confirma.pdf", 880202, proveedor="NO CONFIRMA S.A.", cuit="30-75555555-5")
        estado.agregar_remitentes({"confirma.pdf": "fc@confirma.com.ar", "no_confirma.pdf": "fc@noconf.com.ar"})
        original = dict(reporter.PROVEEDORES_CONFIRMAR_RECEPCION)
        reporter.PROVEEDORES_CONFIRMAR_RECEPCION["30744444444"] = "CONFIRMA S.A."
        try:
            paso1.generar_excel_lote()
        finally:
            reporter.PROVEEDORES_CONFIRMAR_RECEPCION.clear()
            reporter.PROVEEDORES_CONFIRMAR_RECEPCION.update(original)
        filas = {r["Archivo_Original"]: r for _, r in paso2.leer_excel_validacion(paso1.EXCEL_VALIDACION).iterrows()}
        self.assertEqual(filas["confirma.pdf"]["Enviar_Confirmacion"], "SI")
        self.assertEqual(filas["no_confirma.pdf"]["Enviar_Confirmacion"], "NO")
        os.remove(paso1.EXCEL_VALIDACION)

    def test_excel_formato_anterior_sigue_funcionando(self):
        crear_pdf(os.path.join(config.CARPETA_A, "viejo.pdf"), [TEXTO_FACTURA])
        pd.DataFrame([{"Archivo_Original": "viejo.pdf", "Razón_Social": "PROV VIEJO SA", "Sector": "ADM",
                       "Tipo": "FC", "Nro_Comprobante": "880301", "Fecha_Emision": "10/10/2026",
                       "Total": "100.00", "Tarjeta": "NO", "Autorizar_Directo": "NO", "Acción": "APROBAR",
                       "Nombre_Propuesto": "(OCTUBRE) PROV VIEJO SA FC 880301 ADM"}]).to_excel(
            paso2.EXCEL_VALIDACION, index=False)
        paso2.procesar_excel_lote()
        self.assertIn("(OCTUBRE) PROV VIEJO SA FC 880301 ADM.pdf", os.listdir(config.CARPETA_COMPRAS))


_STDOUT_ORIGINAL = sys.stdout


def setUpModule():
    # Los procesos imprimen mucho; se silencia salvo TESTS_VERBOSE=1 (unittest informa por stderr).
    if not os.environ.get("TESTS_VERBOSE"):
        sys.stdout = open(os.devnull, "w", encoding="utf-8")


def tearDownModule():
    if sys.stdout is not _STDOUT_ORIGINAL:
        sys.stdout.close()
        sys.stdout = _STDOUT_ORIGINAL
    shutil.rmtree(_entorno.BASE, ignore_errors=True)


if __name__ == "__main__":
    unittest.main(verbosity=2)
