# -*- coding: utf-8 -*-
"""Tests del índice de legajos de pago (tesoreria_pagos/indexar_legajos_pago.py)."""
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _entorno  # noqa: E402,F401 (debe ir antes de importar el proyecto)

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "tesoreria_pagos")))
import indexar_legajos_pago as ilp  # noqa: E402

TEXTO_LIQ = """66591
Liquidación de Pago
14/04/2026
Fecha de Emisión
Co. Cuenta:
1234
ERICNET SA
CUIT 30-71234567-6
FACT 01/04/2026 30/04/2026 A-0003-00001234 3,911,688.00
Son Pesos tres millones
Total
$ 3,911,688.00
Retenciones Ganancias: $ 78,233.76
Retenciones I.V.A.: $ 0.00
Retenciones Ing. Brutos: $ 82,063.08
Retenciones Seg. Social: $ 0.00
Total Neto: $ 3,751,391.16
BANCO GALICIA
"""


class TestLegajosPago(unittest.TestCase):

    def test_bug23_importes_en_los_dos_formatos(self):
        self.assertEqual(ilp.importe_a_float("50,647.00"), 50647.0)
        self.assertEqual(ilp.importe_a_float("50.647,00"), 50647.0)
        self.assertEqual(ilp.importe_a_float("1,234,567.89"), 1234567.89)
        self.assertEqual(ilp.importe_a_float("1.234.567,89"), 1234567.89)
        self.assertEqual(ilp.importe_a_float("0,00"), 0.0)
        self.assertEqual(ilp.importe_a_float("160.30"), 160.30)
        self.assertEqual(ilp.importe_a_float("50,647"), 50647.0)
        self.assertEqual(ilp.importe_a_float("1.425"), 1425.0)
        self.assertIsNone(ilp.importe_a_float(""))
        self.assertEqual(ilp.formatear_importe(160297.84), "160,297.84")

    def test_bug23_retenciones_por_impuesto(self):
        import pymupdf as fitz
        ruta = os.path.join(tempfile.mkdtemp(prefix="liq_"), "66591 - ERICNET.pdf")
        doc = fitz.open()
        pagina = doc.new_page()
        pagina.insert_text((40, 40), TEXTO_LIQ, fontsize=8)
        doc.save(ruta)
        doc.close()
        datos = ilp.parsear_liquidacion_pdf(ruta)
        self.assertEqual(datos["Nro Liquidación"], "66591")
        self.assertEqual(datos["Retenciones detalle"]["Ganancias"], 78233.76)
        self.assertEqual(datos["Retenciones detalle"]["IIBB"], 82063.08)
        self.assertEqual(datos["Retenciones detalle"]["IVA"], 0.0)
        self.assertEqual(datos["Retenciones"], "160,296.84")
        # Bruto menos retenciones = neto
        self.assertAlmostEqual(ilp.importe_a_float(datos["Total Bruto"]) - ilp.importe_a_float(datos["Retenciones"]),
                               ilp.importe_a_float(datos["Total Neto"]), places=2)


if __name__ == "__main__":
    unittest.main()
