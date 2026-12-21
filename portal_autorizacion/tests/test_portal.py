"""Tests del portal (sin red ni carpetas reales). Correr:  python -m unittest discover -s portal_autorizacion/tests"""
import os
import re
import shutil
import sys
import tempfile
import unittest

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(AQUI))

from fastapi.testclient import TestClient  # noqa: E402

import app as portal  # noqa: E402
import autenticacion  # noqa: E402
import carpetas  # noqa: E402
import crear_demo  # noqa: E402
from config_portal import Ajustes  # noqa: E402


def ajustes_temp(tmp, **kw):
    return Ajustes(modo="demo", carpeta_autorizacion=os.path.join(tmp, "AUTORIZACION"),
                   registro_facturas=os.path.join(tmp, "registro.json"), carpeta_datos=tmp,
                   sync_intervalo_seg=0, **kw)


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.aj = ajustes_temp(self.tmp)
        crear_demo.crear(self.aj)
        self.app = portal.crear_app(self.aj, iniciar_sync=False)
        self.base = self.app.state.base
        self.base.guardar_usuario("consulta@demo.local", "Consulta", "", True,
                                  {"RRHH": "CONSULTA", "OPERACIONES": "CONSULTA"})

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def cliente(self, email):
        c = TestClient(self.app)
        r = c.post("/ingresar/demo", data={"email": email}, follow_redirects=False)
        self.assertEqual(r.status_code, 303)
        return c

    def csrf(self, c, url="/"):
        return re.search(r'name="csrf" value="([^"]+)"', c.get(url).text).group(1)

    def factura(self, sector, estado="PENDIENTE"):
        return next(f for f in self.base.facturas(sectores=[sector], estados=[estado]))

    def ruta(self, f):
        return os.path.join(self.aj.carpeta_autorizacion, self.base.factura(f["id"])["ruta_rel"])


class TestAcceso(Base):
    def test_sin_sesion_va_al_ingreso(self):
        r = TestClient(self.app).get("/", follow_redirects=False)
        self.assertEqual(r.status_code, 303)
        self.assertEqual(r.headers["location"], "/ingresar")

    def test_bandeja_muestra_solo_sus_sectores(self):
        html = self.cliente("gerencia.rrhh@demo.local").get("/").text
        self.assertIn("LIMPIEZA DEL SUR SA", html)
        self.assertNotIn("REDES DEMO SRL", html)

    def test_no_ve_factura_de_otro_sector(self):
        f = self.factura("OPERACIONES")
        c = self.cliente("gerencia.rrhh@demo.local")
        self.assertEqual(c.get("/factura/%d" % f["id"]).status_code, 403)
        self.assertEqual(c.get("/factura/%d/pdf" % f["id"]).status_code, 403)

    def test_pdf_se_entrega_a_quien_tiene_permiso(self):
        f = self.factura("RRHH")
        r = self.cliente("consulta@demo.local").get("/factura/%d/pdf" % f["id"])
        self.assertEqual(r.status_code, 200)
        self.assertTrue(r.content.startswith(b"%PDF"))

    def test_usuario_inactivo_no_entra(self):
        self.base.guardar_usuario("gerencia.rrhh@demo.local", "x", "", False, {"RRHH": "AUTORIZANTE"})
        r = TestClient(self.app).post("/ingresar/demo", data={"email": "gerencia.rrhh@demo.local"})
        self.assertEqual(r.status_code, 403)

    def test_ingreso_demo_no_existe_en_modo_real(self):
        self.app.state.ajustes.modo = "real"
        try:
            r = TestClient(self.app).post("/ingresar/demo", data={"email": "gabriela@demo.local"})
            self.assertEqual(r.status_code, 403)
        finally:
            self.app.state.ajustes.modo = "demo"

    def _ingresar(self, c, usuario, clave):
        c.get("/ingresar")
        token = re.search(r'name="csrf" value="([^"]+)"', c.get("/ingresar").text).group(1)
        return c.post("/ingresar", data={"usuario_o_mail": usuario, "clave": clave, "csrf": token}, follow_redirects=False)

    def test_ingreso_con_usuario_y_contrasena(self):
        c = TestClient(self.app)
        self.assertEqual(self._ingresar(c, "gerencia.rrhh", "mal").status_code, 401)
        r = self._ingresar(c, "gerencia.rrhh", crear_demo.CLAVE_PRUEBA)
        self.assertEqual((r.status_code, r.headers["location"]), (303, "/"))
        self.assertIn("LIMPIEZA DEL SUR SA", c.get("/").text)
        c2 = TestClient(self.app)  # también con el mail
        self.assertEqual(self._ingresar(c2, "GERENCIA.RRHH@demo.local", crear_demo.CLAVE_PRUEBA).status_code, 303)

    def test_bloqueo_tras_cinco_intentos(self):
        c = TestClient(self.app)
        for _ in range(5):
            self._ingresar(c, "nicolas", "incorrecta")
        r = self._ingresar(c, "nicolas", crear_demo.CLAVE_PRUEBA)
        self.assertEqual(r.status_code, 401)
        self.assertIn("Demasiados intentos", r.text)

    def test_contrasena_temporal_obliga_a_cambiarla(self):
        admin = self.cliente("gabriela@demo.local")
        html = admin.post("/admin/usuarios/clave", data={"email": "ezequiel@demo.local", "csrf": self.csrf(admin, "/admin/usuarios")}).text
        temporal = re.search(r'<code class="clave">([^<]+)</code>', html).group(1)
        c = TestClient(self.app)
        self.assertEqual(self._ingresar(c, "ezequiel", crear_demo.CLAVE_PRUEBA).status_code, 401)  # la vieja ya no sirve
        r = self._ingresar(c, "ezequiel", temporal)
        self.assertEqual(r.headers["location"], "/cambiar-clave")
        self.assertEqual(c.get("/", follow_redirects=False).headers["location"], "/cambiar-clave")
        token = self.csrf(c, "/cambiar-clave")
        r = c.post("/cambiar-clave", data={"actual": temporal, "nueva": "corta", "repetida": "corta", "csrf": token})
        self.assertIn("al menos 10", r.text)
        c.post("/cambiar-clave", data={"actual": temporal, "nueva": "tres palabras 2027", "repetida": "tres palabras 2027",
                                       "csrf": token})
        self.assertEqual(c.get("/", follow_redirects=False).status_code, 200)
        self.assertTrue(self._ingresar(TestClient(self.app), "ezequiel", "tres palabras 2027").status_code == 303)

    def test_no_se_guarda_la_contrasena_en_claro(self):
        x = self.base.usuario("nicolas@demo.local")
        self.assertTrue(x["clave"].startswith("scrypt$"))
        self.assertNotIn(crear_demo.CLAVE_PRUEBA, x["clave"])

    def test_admin_es_solo_para_admin(self):
        self.assertEqual(self.cliente("nicolas@demo.local").get("/admin/usuarios").status_code, 403)
        self.assertEqual(self.cliente("gabriela@demo.local").get("/admin/usuarios").status_code, 200)

    def test_sesion_vence_por_inactividad(self):
        sesion = {}
        autenticacion.iniciar_sesion(sesion, "a@b.c")
        sesion["ultimo"] -= self.aj.sesion_inactiva_min * 60 + 1
        self.assertFalse(autenticacion.sesion_vigente(sesion, self.aj))


class TestAcciones(Base):
    def test_autorizar_mueve_el_pdf_y_registra(self):
        f = self.factura("RRHH")
        c = self.cliente("gerencia.rrhh@demo.local")
        r = c.post("/factura/%d/accion" % f["id"], data={"accion": "AUTORIZAR", "csrf": self.csrf(c)},
                   follow_redirects=False)
        self.assertEqual(r.status_code, 303)
        g = self.base.factura(f["id"])
        self.assertEqual(g["estado"], "AUTORIZADA")
        self.assertTrue(os.path.isfile(os.path.join(self.aj.carpeta_autorizacion, "RRHH", "AUTORIZADA", f["archivo"])))
        h = self.base.historial(f["id"])[0]
        self.assertEqual((h["accion"], h["usuario"]), ("AUTORIZAR", "gerencia.rrhh@demo.local"))

    def test_rechazar_exige_motivo(self):
        f = self.factura("RRHH")
        c = self.cliente("gerencia.rrhh@demo.local")
        c.post("/factura/%d/accion" % f["id"], data={"accion": "RECHAZAR", "motivo": " ", "csrf": self.csrf(c)})
        self.assertEqual(self.base.factura(f["id"])["estado"], "PENDIENTE")
        c.post("/factura/%d/accion" % f["id"], data={"accion": "RECHAZAR", "motivo": "No es de RRHH",
                                                   "csrf": self.csrf(c)})
        self.assertEqual(self.base.factura(f["id"])["estado"], "RECHAZADA")
        self.assertIn(os.sep + "RECHAZADA" + os.sep, self.ruta(f))

    def test_consulta_no_puede_autorizar(self):
        f = self.factura("RRHH")
        c = self.cliente("consulta@demo.local")
        r = c.post("/factura/%d/accion" % f["id"], data={"accion": "AUTORIZAR", "csrf": self.csrf(c)})
        self.assertEqual(r.status_code, 403)
        self.assertEqual(self.base.factura(f["id"])["estado"], "PENDIENTE")

    def test_consulta_puede_comentar(self):
        f = self.factura("RRHH")
        c = self.cliente("consulta@demo.local")
        c.post("/factura/%d/accion" % f["id"], data={"accion": "COMENTARIO", "motivo": "Falta la OC",
                                                   "csrf": self.csrf(c)})
        self.assertEqual(self.base.historial(f["id"])[0]["accion"], "COMENTARIO")

    def test_sin_csrf_se_rechaza(self):
        f = self.factura("RRHH")
        c = self.cliente("gerencia.rrhh@demo.local")
        r = c.post("/factura/%d/accion" % f["id"], data={"accion": "AUTORIZAR", "csrf": "otro"})
        self.assertEqual(r.status_code, 403)
        self.assertEqual(self.base.factura(f["id"])["estado"], "PENDIENTE")

    def test_primera_accion_gana(self):
        self.base.guardar_usuario("otro.rrhh@demo.local", "Otro", "", True, {"RRHH": "AUTORIZANTE"})
        f = self.factura("RRHH")
        a, b = self.cliente("gerencia.rrhh@demo.local"), self.cliente("otro.rrhh@demo.local")
        ta, tb = self.csrf(a), self.csrf(b)
        a.post("/factura/%d/accion" % f["id"], data={"accion": "AUTORIZAR", "csrf": ta})
        r = b.post("/factura/%d/accion" % f["id"], data={"accion": "RECHAZAR", "motivo": "x", "csrf": tb})
        self.assertEqual(self.base.factura(f["id"])["estado"], "AUTORIZADA")
        self.assertIn("otra persona", r.text)

    def test_observar_y_responder_compras(self):
        f = self.factura("RRHH")
        g = self.cliente("gerencia.rrhh@demo.local")
        g.post("/factura/%d/accion" % f["id"], data={"accion": "OBSERVAR", "motivo": "¿Qué OC es?", "csrf": self.csrf(g)})
        self.assertIn(os.sep + "A REVISION" + os.sep, self.ruta(f))
        c = self.cliente("nicolas@demo.local")
        c.post("/factura/%d/accion" % f["id"], data={"accion": "RESPONDER", "motivo": "OC 123", "csrf": self.csrf(c)})
        self.assertEqual(self.base.factura(f["id"])["estado"], "PENDIENTE")
        self.assertEqual(os.path.dirname(self.ruta(f)), os.path.join(self.aj.carpeta_autorizacion, "RRHH"))

    def test_compras_ve_en_revision_con_motivo_y_devolucion(self):
        f = self.factura("RRHH")
        g = self.cliente("gerencia.rrhh@demo.local")
        g.post("/factura/%d/accion" % f["id"], data={"accion": "OBSERVAR", "motivo": "Falta el remito", "csrf": self.csrf(g)})
        for quien in ("gabriela@demo.local", "nicolas@demo.local", "ezequiel@demo.local"):
            html = self.cliente(quien).get("/").text
            self.assertIn("Falta el remito", html)
            self.assertIn("Dar devolución", html)
        self.assertNotIn("Dar devolución", g.get("/").text)
        ficha = self.cliente("ezequiel@demo.local").get("/factura/%d" % f["id"]).text
        self.assertIn("Por qué está en revisión", ficha)
        self.assertIn("Enviar devolución", ficha)

    def test_autorizada_pasa_a_revision(self):
        f = self.factura("RRHH", "AUTORIZADA")
        consulta = self.cliente("consulta@demo.local")
        r = consulta.post("/factura/%d/accion" % f["id"], data={"accion": "REVISAR", "motivo": "x", "csrf": self.csrf(consulta)})
        self.assertEqual(self.base.factura(f["id"])["estado"], "AUTORIZADA")
        c = self.cliente("gabriela@demo.local")
        self.assertIn("Pasar a revisión", c.get("/factura/%d" % f["id"]).text)
        c.post("/factura/%d/accion" % f["id"], data={"accion": "REVISAR", "motivo": "El importe no coincide", "csrf": self.csrf(c)})
        self.assertEqual(self.base.factura(f["id"])["estado"], "OBSERVADA")
        self.assertIn(os.sep + "A REVISION" + os.sep, self.ruta(f))
        self.assertEqual(self.base.historial(f["id"])[0]["accion"], "REVISAR")
        g = self.cliente("gerencia.rrhh@demo.local")
        f2 = next(x for x in self.base.facturas(sectores=["RRHH"], estados=["AUTORIZADA"]))
        g.post("/factura/%d/accion" % f2["id"], data={"accion": "REVISAR", "motivo": "Revisar", "csrf": self.csrf(g)})
        self.assertEqual(self.base.factura(f2["id"])["estado"], "OBSERVADA")

    def test_compras_reasigna_rechazada(self):
        f = self.factura("RRHH")
        g = self.cliente("gerencia.rrhh@demo.local")
        g.post("/factura/%d/accion" % f["id"], data={"accion": "RECHAZAR", "motivo": "Es de Operaciones", "csrf": self.csrf(g)})
        c = self.cliente("nicolas@demo.local")
        c.post("/factura/%d/accion" % f["id"], data={"accion": "REASIGNAR", "sector_nuevo": "OPERACIONES",
                                                   "motivo": "Corresponde a Operaciones", "csrf": self.csrf(c)})
        g2 = self.base.factura(f["id"])
        self.assertEqual((g2["estado"], g2["sector"]), ("PENDIENTE", "OPERACIONES"))
        self.assertIn(f["razon_social"], self.cliente("gerencia.operaciones@demo.local").get("/").text)

    def test_gerente_no_reasigna_ni_anula(self):
        f = self.factura("RRHH")
        g = self.cliente("gerencia.rrhh@demo.local")
        r = g.post("/factura/%d/accion" % f["id"], data={"accion": "REASIGNAR", "sector_nuevo": "ADM",
                                                       "motivo": "x", "csrf": self.csrf(g)})
        self.assertEqual(r.status_code, 403)

    def test_deshacer_propia(self):
        f = self.factura("RRHH")
        g = self.cliente("gerencia.rrhh@demo.local")
        g.post("/factura/%d/accion" % f["id"], data={"accion": "AUTORIZAR", "csrf": self.csrf(g)})
        g.post("/factura/%d/accion" % f["id"], data={"accion": "DESHACER", "csrf": self.csrf(g)})
        self.assertEqual(self.base.factura(f["id"])["estado"], "PENDIENTE")

    def test_ayf_autoriza_y_queda_marcado(self):
        f = self.factura("RRHH")
        a = self.cliente("ezequiel@demo.local")
        a.post("/factura/%d/accion" % f["id"], data={"accion": "AUTORIZAR", "motivo": "Pidió avanzar por mail",
                                                   "csrf": self.csrf(a)})
        self.assertEqual(self.base.factura(f["id"])["estado"], "AUTORIZADA")
        h = self.base.historial(f["id"])[0]
        self.assertEqual(h["usuario"], "ezequiel@demo.local")
        self.assertTrue(h["motivo"].startswith(portal.MARCA_AYF))

    def test_ayf_no_rechaza_ni_observa(self):
        f = self.factura("RRHH")
        a = self.cliente("nicolas@demo.local")
        r = a.post("/factura/%d/accion" % f["id"], data={"accion": "RECHAZAR", "motivo": "x", "csrf": self.csrf(a)})
        self.assertEqual(r.status_code, 403)

    def test_general_la_autoriza_cualquier_gerente(self):
        f = self.factura("GENERAL")
        g = self.cliente("gerencia.operaciones@demo.local")
        self.assertIn("SEGURIDAD DEMO SA", g.get("/").text)
        g.post("/factura/%d/accion" % f["id"], data={"accion": "AUTORIZAR", "csrf": self.csrf(g)})
        self.assertEqual(self.base.factura(f["id"])["estado"], "AUTORIZADA")

    def test_presidencia_autoriza_todo(self):
        p = self.cliente("presidencia@demo.local")
        html = p.get("/").text
        for prov in ("LIMPIEZA DEL SUR SA", "REDES DEMO SRL", "PAPELERA DEMO SRL", "SEGURIDAD DEMO SA"):
            self.assertIn(prov, html)
        f = self.factura("ADM")
        p.post("/factura/%d/accion" % f["id"], data={"accion": "AUTORIZAR", "csrf": self.csrf(p)})
        self.assertEqual(self.base.factura(f["id"])["estado"], "AUTORIZADA")

    def test_gerente_no_ve_otro_sector_salvo_general(self):
        html = self.cliente("gerencia.rrhh@demo.local").get("/").text
        self.assertIn("SEGURIDAD DEMO SA", html)
        self.assertNotIn("PAPELERA DEMO SRL", html)

    def test_autorizar_varias(self):
        ids = [f["id"] for f in self.base.facturas(sectores=["RRHH"], estados=["PENDIENTE"])]
        g = self.cliente("gerencia.rrhh@demo.local")
        g.post("/bandeja/autorizar", data={"ids": [str(i) for i in ids], "csrf": self.csrf(g)})
        self.assertTrue(all(self.base.factura(i)["estado"] == "AUTORIZADA" for i in ids))

    def test_historial_no_se_puede_borrar(self):
        f = self.factura("RRHH")
        with self.assertRaises(Exception):
            with self.base.conexion() as c:
                c.execute("DELETE FROM historial WHERE factura_id = ?", (f["id"],))


class TestUsuariosYReportes(Base):
    def test_importar_usuarios_csv(self):
        texto = ("email;nombre;rol;sectores\n"
                 "pres@gmail.com;Presidencia;AUTORIZANTE;TODOS\n"
                 "rrhh@gmail.com;RRHH;AUTORIZANTE;RRHH\n"
                 ";Sin mail;AYF;\n"
                 "nico@gmail.com;Nicolás;AYF;\n"
                 "mal;x;AYF;\n")
        n, errores = portal.importar_usuarios(self.base, texto)
        self.assertEqual(n, 3)
        self.assertEqual(len(errores), 1)
        self.assertEqual(self.base.usuario("pres@gmail.com")["permisos"], {"*": "AUTORIZANTE"})
        self.assertEqual(self.base.usuario("nico@gmail.com")["rol_global"], "COMPRAS")

    def test_plantilla_trae_los_roles(self):
        r = self.cliente("gabriela@demo.local").get("/admin/usuarios/plantilla.csv")
        self.assertIn("Presidencia;AUTORIZANTE;TODOS", r.text)

    def test_reporte_de_precios(self):
        c = self.cliente("gabriela@demo.local")
        r = c.get("/reportes/precios?proveedor=30711111118")
        self.assertEqual(r.status_code, 200)
        self.assertIn("<svg", r.text)
        self.assertIn("LIMPIEZA DEL SUR SA", r.text)
        csv_ = c.get("/reportes/precios.csv?proveedor=30711111118").text
        self.assertEqual(len(csv_.strip().splitlines()) - 1, 4)

    def test_reporte_respeta_sectores(self):
        c = self.cliente("gerencia.rrhh@demo.local")
        self.assertEqual(c.get("/reportes/precios?proveedor=30744444441").status_code, 403)

    def test_reporte_no_suma_facturas_que_no_estan_en_el_portal(self):
        import json
        extra = os.path.join(self.tmp, "registro_nucleo.json")
        with open(extra, "w", encoding="utf-8") as fh:
            json.dump({"(MAYO) LIMPIEZA DEL SUR SA FC 999 RRHH.pdf": {
                "razon_social": "LIMPIEZA DEL SUR SA", "cuit": "30711111118", "fecha_emision": "01/05/2026",
                "neto": 1.0, "total": 1.21, "sector": "RRHH"}}, fh)
        self.aj.registros_reportes = [self.aj.registro_facturas, extra]
        csv_ = self.cliente("gabriela@demo.local").get("/reportes/precios.csv?proveedor=30711111118").text
        self.assertEqual(len(csv_.strip().splitlines()) - 1, 4)
        self.assertNotIn("FC;999", csv_.replace('"', ""))

    def test_reporte_compara_por_concepto(self):
        from datetime import datetime
        fila = lambda c, n, d, v: {"concepto": c, "tipo": "FC", "numero": n, "fecha": datetime(2026, d, 1),  # noqa: E731
                                   "importe": v, "periodo": "", "mes_recepcion": ""}
        fs = [fila("Alquiler", "1", 1, 100.0), fila("Mantenimiento", "2", 1, 900.0), fila("Alquiler", "3", 2, 110.0)]
        grupos = {g["concepto"]: g for g in portal.reportes.por_concepto(fs)}
        self.assertAlmostEqual(grupos["Alquiler"]["variacion"], 10.0)
        self.assertIsNone(grupos["Mantenimiento"]["variacion"])
        serie = portal.reportes.serie([dict(f, clave="x") for f in fs], "x")
        self.assertAlmostEqual(serie[-1]["variacion"], 10.0)  # contra el alquiler, no contra el mantenimiento


class TestConcepto(unittest.TestCase):
    def test_mes_de_recepcion_del_nombre(self):
        self.assertEqual(carpetas.mes_recepcion_de("(NOVIEMBRE) ECOSAN S. A. FC 152722 RRHH.pdf"), "Noviembre")
        self.assertEqual(carpetas.mes_recepcion_de("$100 (VISA CORPO) (SETIEMBRE 2026) X FC 1 ADM"), "Septiembre 2026")
        self.assertEqual(carpetas.mes_recepcion_de("(EUROSAT) X FC 1 ADM"), "")

    def test_periodo_del_servicio_en_el_pdf(self):
        # palabras como las da pymupdf: (x0, y0, x1, y1, texto); "Desde:" y su fecha en la misma línea
        palabras = [(10, 100, 60, 110, "Desde:"), (200, 100, 260, 110, "01/08/2026"),
                    (10, 120, 60, 130, "Hasta:"), (200, 120, 260, 130, "31/08/2026"),
                    (200, 140, 260, 150, "07/10/2026")]
        self.assertEqual(carpetas.periodo_servicio_texto(palabras, "Período Facturado Desde: Hasta:"), "Agosto 2026")
        palabras[3] = (200, 120, 260, 130, "15/09/2026")
        self.assertEqual(carpetas.periodo_servicio_texto(palabras, ""), "01/08/2026 al 15/09/2026")
        self.assertEqual(carpetas.periodo_servicio_texto([], "PERIODO 08/2026 CUOTA"), "Agosto 2026")
        self.assertEqual(carpetas.periodo_servicio_texto([], "Multiviaje: Mes Julio 2026 - Calle 2"), "Julio 2026")
        self.assertEqual(carpetas.periodo_servicio_texto([], "PERIODO ANTERIOR $ 100"), "")

    def test_de_otro_mes(self):
        self.assertTrue(carpetas.es_de_otro_mes("Septiembre", "Agosto 2026"))
        self.assertTrue(carpetas.es_de_otro_mes("Septiembre", "16/08/2026 al 31/08/2026"))
        self.assertFalse(carpetas.es_de_otro_mes("Septiembre", "Septiembre 2026"))
        self.assertFalse(carpetas.es_de_otro_mes("Septiembre", "01/09/2026 al 30/09/2026"))
        self.assertFalse(carpetas.es_de_otro_mes("Septiembre", ""))

    def test_concepto_de_los_items(self):
        self.assertEqual(carpetas.concepto_de([{"descripcion": "ALQUILER DE GS-EQ Tarifa creada desde cotización comercial"}]),
                         "Alquiler de GS-EQ")
        self.assertEqual(carpetas.concepto_de([{"descripcion": "MANTENIMIENTO GS-EQLR OT Nro"}, {"descripcion": "OTRO"}]),
                         "Mantenimiento GS-EQLR y 1 ítem(s) más")
        self.assertEqual(carpetas.concepto_de([]), "")

    def test_base_vieja_suma_columnas(self):
        import sqlite3
        tmp = tempfile.mkdtemp()
        try:
            ruta = os.path.join(tmp, "vieja.sqlite3")
            import db
            vieja = db.ESQUEMA.replace("    concepto TEXT NOT NULL DEFAULT '',\n", "").replace(
                "    mes_recepcion TEXT NOT NULL DEFAULT '',\n", "").replace("    periodo_servicio TEXT,\n", "")
            with sqlite3.connect(ruta) as c:
                c.executescript(vieja)
            __import__("db").Base(ruta)
            with sqlite3.connect(ruta) as c:
                cols = {r[1] for r in c.execute("PRAGMA table_info(facturas)")}
            self.assertTrue({"concepto", "mes_recepcion", "periodo_servicio"} <= cols)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class TestHistorialDemo(unittest.TestCase):
    def test_copia_las_procesadas_sin_mover_las_reales(self):
        import json
        tmp = tempfile.mkdtemp()
        try:
            real = os.path.join(tmp, "REAL")
            os.makedirs(os.path.join(real, "RRHH", "AUTORIZADA"))
            nombre = "(NOVIEMBRE) ECOSAN S. A. FC 152722 RRHH.pdf"
            with open(os.path.join(real, "RRHH", "AUTORIZADA", nombre), "wb") as fh:
                fh.write(crear_demo.pdf_simple(["x"]))
            reg = os.path.join(tmp, "registro_real.json")
            with open(reg, "w", encoding="utf-8") as fh:
                json.dump({nombre: {"razon_social": "ECOSAN S. A.", "cuit": "30-70000000-1", "sector": "RRHH",
                                    "fecha_emision": "03/11/2026", "neto": 25068.0, "total": 30332.28,
                                    "items": [{"descripcion": "ALQUILER DE GS-EQ Tarifa creada desde cotización comercial"}]},
                           "(NOVIEMBRE) NO ESTA FC 1 RRHH.pdf": {"sector": "RRHH"},
                           "(NOVIEMBRE) SIN CUIT SA FC 5 RRHH.pdf": {"sector": "RRHH", "cuit": None, "fecha_emision": None}}, fh)
            with open(os.path.join(real, "RRHH", "(NOVIEMBRE) SIN CUIT SA FC 5 RRHH.pdf"), "wb") as fh:
                fh.write(crear_demo.pdf_simple(["x"]))
            aj = ajustes_temp(os.path.join(tmp, "demo"), carpeta_historial_demo=real, registro_historial_demo=reg)
            base = crear_demo.crear(aj)
            f = next(x for x in base.facturas() if x["archivo"] == nombre)
            self.assertEqual((f["estado"], f["concepto"], f["mes_recepcion"]), ("AUTORIZADA", "Alquiler de GS-EQ", "Noviembre"))
            self.assertTrue(os.path.exists(os.path.join(real, "RRHH", "AUTORIZADA", nombre)))  # el original sigue ahí
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class TestCarpetas(Base):
    def test_movimiento_manual_queda_registrado(self):
        f = self.factura("RRHH")
        destino = os.path.join(self.aj.carpeta_autorizacion, "RRHH", "AUTORIZADA")
        shutil.move(self.ruta(f), os.path.join(destino, f["archivo"]))
        r = carpetas.sincronizar(self.base, self.aj.carpeta_autorizacion)
        self.assertEqual(r["movidas"], 1)
        self.assertEqual(self.base.factura(f["id"])["estado"], "AUTORIZADA")
        self.assertEqual(self.base.historial(f["id"])[0]["usuario"], "desconocido")

    def test_pdf_repetido_en_dos_carpetas_no_salta(self):
        f = self.factura("RRHH", "AUTORIZADA")
        copia = os.path.join(self.aj.carpeta_autorizacion, "RRHH", "A REVISION")
        os.makedirs(copia, exist_ok=True)
        shutil.copy(self.ruta(f), os.path.join(copia, f["archivo"]))
        for _ in range(2):
            r = carpetas.sincronizar(self.base, self.aj.carpeta_autorizacion)
            self.assertEqual(r["movidas"], 0)
            self.assertEqual(len(r["duplicados"]), 1)
        self.assertEqual(self.base.factura(f["id"])["estado"], "AUTORIZADA")

    def test_pdf_nuevo_entra_como_pendiente(self):
        ruta = os.path.join(self.aj.carpeta_autorizacion, "ADM", "(DICIEMBRE) NUEVO SA FC 77 ADM -OC 21029.pdf")
        with open(ruta, "wb") as fh:
            fh.write(crear_demo.pdf_simple(["x"]))
        carpetas.sincronizar(self.base, self.aj.carpeta_autorizacion)
        f = next(x for x in self.base.facturas(sectores=["ADM"]) if x["razon_social"] == "NUEVO SA")
        self.assertEqual((f["estado"], f["numero"], f["oc"]), ("PENDIENTE", "77", "21029"))

    def test_ruta_fuera_de_la_carpeta(self):
        with self.assertRaises(ValueError):
            carpetas.ruta_segura(self.aj.carpeta_autorizacion, os.path.join("..", "..", "secreto.pdf"))

    def test_parsear_nombre_visa(self):
        d = carpetas.parsear_nombre("$176428 (VISA CORPO) (NOVIEMBRE) TELMEX ARGENTINA SA FC 376625 REDES Y SOPORTE.pdf")
        self.assertEqual((d["razon_social"], d["numero"], d["visa"], d["total"]),
                         ("TELMEX ARGENTINA SA", "376625", 1, 176428.0))


class TestGoogle(unittest.TestCase):
    def test_rechaza_mail_no_verificado(self):
        class R:
            def __init__(self, code, data):
                self.status_code, self._d = code, data

            def json(self):
                return self._d

        class Cliente:
            def post(self, *a, **k):
                return R(200, {"access_token": "t"})

            def get(self, *a, **k):
                return R(200, {"email": "x@gmail.com", "email_verified": False})

        with self.assertRaises(ValueError):
            autenticacion.mail_de_google(Ajustes(), "codigo", Cliente())


if __name__ == "__main__":
    unittest.main()
