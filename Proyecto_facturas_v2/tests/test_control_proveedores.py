# -*- coding: utf-8 -*-
"""Tests del control mensual de proveedores de Bejerman (control_proveedores/). ADR-0019."""
import json
import os
import sys
import tempfile
import unittest
import zipfile
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _entorno  # noqa: E402,F401 (debe ir antes de importar el proyecto)

import config  # noqa: E402

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "control_proveedores")))
import control_proveedores as cp  # noqa: E402


def cuit_con_dv(base10):
    pesos = [5, 4, 3, 2, 7, 6, 5, 4, 3, 2]
    r = 11 - sum(int(base10[i]) * pesos[i] for i in range(10)) % 11
    r = 0 if r == 11 else r
    return base10 + str(r) if r < 10 else None


def _cuits(prefijo, n):
    out, i = [], 0
    while len(out) < n:
        c = cuit_con_dv(f"{prefijo}{10000000 + i:08d}")
        if c:
            out.append(c)
        i += 1
    return out


RI, MONO, SIN_ARCA, DUP = _cuits("30", 1)[0], _cuits("20", 1)[0], _cuits("27", 1)[0], _cuits("33", 1)[0]


def _linea_arca(cuit, gan, iva, mono, emp="S"):
    return f"{cuit}{'DENOMINACION DE PRUEBA':<30}{gan}{iva}{mono:<2}N{emp}00\r\n"


class TestControlProveedores(unittest.TestCase):

    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="ctrlprov_")
        self.padrones = os.path.join(self.dir, "padrones")
        self.export = os.path.join(self.dir, "export")
        os.makedirs(self.padrones)
        os.makedirs(self.export)
        with zipfile.ZipFile(os.path.join(self.padrones, "apellidoNombreDenominacion.zip"), "w") as z:
            z.writestr("utlfile/padr/apellidoNombreDenominacion.tmp",
                       _linea_arca(RI, "AC", "AC", "NI") + _linea_arca(MONO, "NI", "NI", "A ") + _linea_arca(DUP, "AC", "AC", "NI"))
        with open(os.path.join(self.padrones, "ARDJU008122026.txt"), "w", encoding="latin-1") as f:
            f.write(f"01122026;01122026;31122026;{RI};C;N;S;1,00;0,50;01;01;EMPRESA\n")
        with zipfile.ZipFile(os.path.join(self.padrones, "PadronRGS122026.zip"), "w") as z:
            z.writestr("PadronRGSPer122026.TXT", f"P;01122026;01122026;31122026;{RI};C;N;S;2,00;01\n")
            z.writestr("PadronRGSRet122026.TXT", f"R;01122026;01122026;31122026;{RI};C;N;S;1,50;01\n")
        self.patch = mock.patch.multiple(config, CARPETA_PADRONES=self.padrones, CARPETA_EXPORT_BEJERMAN=self.export,
                                         CARPETA_REPORTES_CONTROL_PROV=os.path.join(self.dir, "reportes"),
                                         LOGS_DIR=os.path.join(self.dir, "logs"), BEJERMAN_SQL_CONEXION="",
                                         BEJERMAN_SQL_CONSULTA="", CONTROL_PROV_MODO="desactivado",
                                         CONTROL_PROV_DESTINATARIOS=["compras@example.com"])
        self.patch.start()

    def tearDown(self):
        self.patch.stop()

    def test_cuit_valido(self):
        self.assertTrue(cp.cuit_valido(RI))
        self.assertFalse(cp.cuit_valido(RI[:-1] + str((int(RI[-1]) + 1) % 10)))
        self.assertFalse(cp.cuit_valido("3071234567"))

    def test_consulta_sql_solo_lectura(self):
        self.assertTrue(cp.validar_consulta_solo_lectura("SELECT a FROM t WITH (NOLOCK);").startswith("SELECT"))
        cp.validar_consulta_solo_lectura("WITH x AS (SELECT 1 a) SELECT a FROM x")
        for mala in ("UPDATE t SET a=1", "SELECT 1; DELETE FROM t", "SELECT * INTO copia FROM t",
                     "EXEC sp_who", "  delete from t", "SELECT 1 -- ok\n; DROP TABLE t"):
            with self.assertRaises(ValueError, msg=mala):
                cp.validar_consulta_solo_lectura(mala)

    def test_padrones(self):
        cuits = {RI, MONO, SIN_ARCA}
        arca = cp.leer_padron_arca(os.path.join(self.padrones, "apellidoNombreDenominacion.zip"), cuits)
        self.assertEqual(set(arca), {RI, MONO})
        self.assertEqual(cp.esperado_arca(arca[RI]), (1, 1))
        self.assertEqual(cp.esperado_arca(arca[MONO]), (6, 3))
        agip = cp.leer_padron_agip(os.path.join(self.padrones, "ARDJU008122026.txt"), cuits)
        arba = cp.leer_padron_arba(os.path.join(self.padrones, "PadronRGS122026.zip"), cuits)
        self.assertEqual(agip[RI]["percepcion"], "1,00")
        self.assertEqual(arba[RI], {"tipo": "C", "percepcion": "2,00", "retencion": "1,50"})
        self.assertEqual(cp.esperado_iibb(agip.get(RI), arba.get(RI)), 2)

    def test_controles(self):
        provs = [
            {"codigo": "P1", "razon_social": "BIEN CARGADO", "cuit": RI, "sit_iva": 1, "sit_ganancias": 1, "sit_iibb": 2},
            {"codigo": "P2", "razon_social": "MONO COMO RI", "cuit": MONO, "sit_iva": 1, "sit_ganancias": 1, "sit_iibb": 3},
            {"codigo": "P3", "razon_social": "NO ESTA", "cuit": SIN_ARCA, "sit_iva": 1, "sit_ganancias": 1, "sit_iibb": 1},
            {"codigo": "P4", "razon_social": "DV MAL", "cuit": "30123456780", "sit_iva": 1},
            {"codigo": "P5", "razon_social": "DUPLICADO A", "cuit": DUP, "sit_iva": 1, "sit_ganancias": 1, "sit_iibb": None},
            {"codigo": "P6", "razon_social": "DUPLICADO B", "cuit": float(DUP), "sit_iva": 1, "sit_ganancias": 1, "sit_iibb": None},
            {"codigo": "P7", "razon_social": "IIBB LOCAL", "cuit": RI, "sit_iva": "1", "sit_ganancias": "1", "sit_iibb": "1"},
        ]
        arca = cp.leer_padron_arca(os.path.join(self.padrones, "apellidoNombreDenominacion.zip"), {RI, MONO, SIN_ARCA, DUP})
        agip = cp.leer_padron_agip(os.path.join(self.padrones, "ARDJU008122026.txt"), {RI})
        obs = cp.controlar(provs, arca, agip, {})
        por = {}
        for o in obs:
            por.setdefault(o["codigo"], set()).add(o["control"])
        self.assertNotIn("P1", por)
        self.assertEqual(por["P2"], {"Situación de IVA", "Situación de Ganancias"})
        self.assertEqual(por["P3"], {"No figura en el padrón de ARCA", "IIBB: no figura en los padrones"})
        self.assertEqual(por["P4"], {"CUIT inválido"})
        self.assertNotIn("P5", por)
        self.assertEqual(por["P6"], {"CUIT repetido"})
        self.assertIn("Situación de IIBB", por["P7"])

    def test_marca_solo_lo_nuevo(self):
        estado = os.path.join(self.dir, "logs", "estado.json")
        o1 = {"cuit": RI, "codigo": "P1", "control": "Situación de IVA", "cargado": "1"}
        o2 = {"cuit": MONO, "codigo": "P2", "control": "Situación de IVA", "cargado": "1"}
        cp.marcar_nuevas([dict(o1)], estado)
        obs = cp.marcar_nuevas([dict(o1), dict(o2)], estado)
        self.assertEqual([o["nueva"] for o in obs], ["No", "Sí"])
        with open(estado, encoding="utf-8") as f:
            self.assertEqual(len(json.load(f)["claves"]), 2)

    def test_excel_de_respaldo_y_corrida_completa(self):
        import pandas as pd
        pd.DataFrame([
            {"Codigo de Proveedor": "P1", "Razon Social": "BIEN", "CUIT": RI, "Situacion de IVA": 1, "Situacion de Ganancias": 1, "Sit IIBB": 2},
            {"Codigo de Proveedor": "P2", "Razon Social": "MAL", "CUIT": MONO, "Situacion de IVA": 1, "Situacion de Ganancias": 1, "Sit IIBB": 3},
        ]).to_excel(os.path.join(self.export, "proveedores.xlsx"), sheet_name="Proveedores", index=False)
        # SQL configurado pero inaccesible: tiene que caer al Excel
        with mock.patch.multiple(config, BEJERMAN_SQL_CONEXION="DRIVER=x", BEJERMAN_SQL_CONSULTA="SELECT 1"), \
                mock.patch.object(cp, "leer_proveedores_sql", side_effect=RuntimeError("sin acceso")):
            provs, origen = cp.leer_proveedores()
        self.assertIn("Excel", origen)
        self.assertEqual([p["codigo"] for p in provs], ["P1", "P2"])
        self.assertEqual(cp.main([]), 0)
        reportes = os.listdir(os.path.join(self.dir, "reportes"))
        self.assertEqual(len([r for r in reportes if r.endswith(".xlsx")]), 1)
        previas = [a for a in os.listdir(os.path.join(self.dir, "logs", "control_proveedores")) if a.startswith("aviso_")]
        self.assertEqual(len(previas), 1)
        with open(os.path.join(self.dir, "logs", "control_proveedores", previas[0]), encoding="utf-8") as f:
            self.assertIn("MAL", f.read())

    def test_sin_novedades_no_avisa(self):
        self.assertEqual(cp.avisar([{"nueva": "No"}], {}, "x.xlsx"), "sin_novedades")


if __name__ == "__main__":
    unittest.main()
