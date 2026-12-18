# -*- coding: utf-8 -*-
import unittest
import os
import sys
import tempfile
import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _entorno  # noqa: E402 (debe ir antes de importar el proyecto)

# Agregar directorio raíz para importar conciliacion_visa
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))
from conciliacion_visa import normalizar_importe, conciliar_movimientos, generar_excel_conciliacion


class TestConciliacionVisa(unittest.TestCase):

    def test_normalizar_importe(self):
        self.assertEqual(normalizar_importe("1.425,50"), 1425.50)
        self.assertEqual(normalizar_importe("1,425.50"), 1425.50)
        self.assertEqual(normalizar_importe("10016,39"), 10016.39)
        self.assertEqual(normalizar_importe("99.00"), 99.00)
        self.assertEqual(normalizar_importe("$ 47.607,12"), 47607.12)
        self.assertIsNone(normalizar_importe(""))
        self.assertIsNone(normalizar_importe(None))
        # BUG-19: signo y punto de miles
        self.assertEqual(normalizar_importe("1.425"), 1425.0)
        self.assertEqual(normalizar_importe("-1.425,50"), -1425.50)
        self.assertEqual(normalizar_importe("1.425,50-"), -1425.50)

    def test_bug19_no_concilia_usd_con_pesos(self):
        movs = [{"Referencia": "GITHUB INC", "Pesos": None, "Dolares": 50.0, "PROVEEDOR": "", "matched": False}]
        facs = [{"inv_num": "1", "amount": 50.0, "moneda": "ARS", "proveedor": "GITHUB", "matched": False}]
        conciliar_movimientos(movs, facs)
        self.assertFalse(movs[0]["matched"])
        facs[0]["moneda"] = "USD"
        conciliar_movimientos(movs, facs)
        self.assertTrue(movs[0]["matched"])
        # Alias corto como palabra suelta: "ADT" no debe aparecer dentro de otra palabra
        movs = [{"Referencia": "LADTEC SRL", "Pesos": 100.0, "Dolares": None, "PROVEEDOR": "", "matched": False},
                {"Referencia": "OTRO", "Pesos": 100.0, "Dolares": None, "PROVEEDOR": "", "matched": False}]
        facs = [{"inv_num": "2", "amount": 100.0, "moneda": "ARS", "proveedor": "ADT", "matched": False},
                {"inv_num": "3", "amount": 100.0, "moneda": "ARS", "proveedor": "ADT", "matched": False}]
        conciliar_movimientos(movs, facs)
        self.assertFalse(movs[0]["matched"])

    def test_conciliar_movimientos(self):
        movimientos = [
            {
                "Fecha": "18/09/2026",
                "Referencia": "AUBASA 803069642889801",
                "nro comprobante": "000001",
                "Pesos": 90663.93,
                "Dolares": None,
                "numero de factura": "",
                "Monto total": None,
                "matched": False
            },
            {
                "Fecha": "24/08/2026",
                "Referencia": "DISNEY PLUS",
                "nro comprobante": "985464",
                "Pesos": 23999.00,
                "Dolares": None,
                "numero de factura": "",
                "Monto total": None,
                "matched": False
            }
        ]
        facturas = [
            {
                "filename": "AUBASA FC 5482677.pdf",
                "path": "dummy.pdf",
                "inv_num": "00050-05482677",
                "amount": 90663.93,
                "proveedor": "AUBASA",
                "matched": False
            }
        ]

        conciliar_movimientos(movimientos, facturas)

        self.assertTrue(movimientos[0]["matched"])
        self.assertEqual(movimientos[0]["numero de factura"], "00050-05482677")
        self.assertEqual(movimientos[0]["Monto total"], 90663.93)
        self.assertFalse(movimientos[1]["matched"])
        self.assertTrue(facturas[0]["matched"])

    def test_generar_excel_conciliacion(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            salida = os.path.join(tmpdir, "test_conciliacion.xlsx")
            movs_santander = [{
                "Fecha": "18/09/2026",
                "Referencia": "AUBASA",
                "nro comprobante": "000001",
                "Pesos": 90663.93,
                "Dolares": None,
                "numero de factura": "00050-05482677",
                "Monto total": 90663.93
            }]
            movs_galicia = [{
                "Fecha": "27/08/2026",
                "Referencia": "BATCHGEO",
                "nro comprobante": "009813",
                "Pesos": None,
                "Dolares": 99.00,
                "numero de factura": "",
                "Monto total": None
            }]
            pendientes = [{
                "fecha": "30/09/2026",
                "proveedor": "AUSA",
                "inv_num": "5011-01774772",
                "amount": 51293.42,
                "filename": "AUSA FC 1774772.pdf"
            }]

            generar_excel_conciliacion(salida, movs_santander, movs_galicia, pendientes)
            self.assertTrue(os.path.exists(salida))

            wb = openpyxl.load_workbook(salida)
            self.assertIn("Santander Rio", wb.sheetnames)
            self.assertIn("Galicia", wb.sheetnames)
            self.assertIn("Facturas sin resumen", wb.sheetnames)

            ws = wb["Santander Rio"]
            # Validar encabezados
            headers = [cell.value for cell in ws[1]]
            self.assertEqual(headers, [
                "Fecha", "Referencia", "nro comprobante", "Pesos",
                "Dolares", "PROVEEDOR", "numero de factura", "Monto total", "Diferencia"
            ])
            # Validar fórmula viva (ahora en Columna I / I2)
            self.assertTrue(str(ws["I2"].value).startswith("=IF("))


if __name__ == "__main__":
    unittest.main()
