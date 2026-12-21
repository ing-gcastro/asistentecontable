"""Portal AyF: autorización de facturas (piloto).

Arranque:  python app.py         (o INICIAR_PORTAL.bat)
Diseño:    docs/SDD.md §13 y el documento "Portal de autorización de facturas: diseño funcional".
"""
import csv
import io
import os
import secrets
import sys
import threading
import time
from datetime import date, datetime, timedelta

BASE_PORTAL = os.path.dirname(os.path.abspath(__file__))
if BASE_PORTAL not in sys.path:
    sys.path.insert(0, BASE_PORTAL)

from fastapi import FastAPI, Form, Request  # noqa: E402
from fastapi.responses import FileResponse, RedirectResponse, Response  # noqa: E402
from fastapi.staticfiles import StaticFiles  # noqa: E402
from fastapi.templating import Jinja2Templates  # noqa: E402
from starlette.middleware.sessions import SessionMiddleware  # noqa: E402

import autenticacion  # noqa: E402
import carpetas  # noqa: E402
import reportes  # noqa: E402
from db import ESTADOS, ROLES_GLOBALES, Base, ahora  # noqa: E402

# acción -> (estado requerido, estado nuevo, motivo obligatorio)
ACCIONES_AUTORIZANTE = {
    "AUTORIZAR": ("PENDIENTE", "AUTORIZADA", False),
    "RECHAZAR": ("PENDIENTE", "RECHAZADA", True),
    "OBSERVAR": ("PENDIENTE", "OBSERVADA", True),
}
ACCIONES_COMPRAS = {
    "RESPONDER": ("OBSERVADA", "PENDIENTE", True),
    "ANULAR": ("RECHAZADA", "ANULADA", True),
}
ACCIONES_DESHACIBLES = ("AUTORIZAR", "RECHAZAR", "OBSERVAR")
ESTADO_TXT = {"OBSERVADA": "EN REVISIÓN"}  # en la carpeta es A REVISION
MARCA_AYF = "[Autorizada por AyF en nombre del sector]"
NOMBRE_ACCION = {
    "ALTA": "Alta", "AUTORIZAR": "Autorizó", "RECHAZAR": "Rechazó", "OBSERVAR": "Observó",
    "RESPONDER": "Dio la devolución", "REVISAR": "Pasó a revisión", "ANULAR": "Anuló", "REASIGNAR": "Reasignó", "DESHACER": "Deshizo",
    "COMENTARIO": "Comentó", "MOVIDA_EN_CARPETA": "Movida en carpeta", "NO_ENCONTRADA": "No encontrada",
}


class IrAlIngreso(Exception):
    pass


class IrACambiarClave(Exception):
    pass


class Prohibido(Exception):
    pass


def formato_pesos(v):
    if v is None or v == "":
        return "—"
    s = f"{float(v):,.2f}"
    return "$ " + s.replace(",", "X").replace(".", ",").replace("X", ".")


def formato_fecha(v):
    """2026-12-09 -> 09/12/2026 (deja igual lo que no tenga ese formato)."""
    try:
        return datetime.strptime(str(v)[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError:
        return v or "—"


def dias_habiles(desde_txt, hasta=None):
    try:
        d = datetime.strptime(desde_txt[:10], "%Y-%m-%d").date()
    except (TypeError, ValueError):
        return 0
    hasta = hasta or date.today()
    n = 0
    while d < hasta:
        d += timedelta(days=1)
        if d.weekday() < 5:
            n += 1
    return n


def _clave_sesion(carpeta_datos):
    os.makedirs(carpeta_datos, exist_ok=True)
    ruta = os.path.join(carpeta_datos, "clave_sesion.txt")
    if not os.path.exists(ruta):
        with open(ruta, "w", encoding="utf-8") as f:
            f.write(secrets.token_urlsafe(48))
    with open(ruta, encoding="utf-8") as f:
        return f.read().strip()


# ── permisos ─────────────────────────────────────────────────────────────
def es_admin(u):
    return u["rol_global"] == "ADMIN"


def es_compras(u):
    return u["rol_global"] in ("ADMIN", "COMPRAS")


TODOS = "*"  # permiso sobre todos los sectores (Presidencia)


def autoriza_todo(u):
    return u["permisos"].get(TODOS) == "AUTORIZANTE"


def es_autorizante(u, sector, compartidos=()):
    """Autoriza su sector, los compartidos (GENERAL) si autoriza alguno, y todo si tiene el permiso '*'."""
    p = u["permisos"]
    if p.get(sector) == "AUTORIZANTE" or autoriza_todo(u):
        return True
    return sector in compartidos and "AUTORIZANTE" in p.values()


def sectores_visibles(u, base, compartidos=()):
    if es_compras(u) or TODOS in u["permisos"]:
        return base.sectores()
    propios = set(u["permisos"].keys())
    if "AUTORIZANTE" in u["permisos"].values():
        propios |= set(compartidos)
    return sorted(propios)


def puede_ver(u, f, compartidos=()):
    p = u["permisos"]
    if es_compras(u) or TODOS in p or f["sector"] in p:
        return True
    return f["sector"] in compartidos and "AUTORIZANTE" in p.values()


PLANTILLA_USUARIOS = """email;usuario;nombre;rol;sectores
;presidencia;Presidencia;AUTORIZANTE;TODOS
;gerencia.ayf;Gerencia de Administración y Finanzas;AUTORIZANTE;ADM
;gerencia.rrhh;Gerencia de RRHH;AUTORIZANTE;RRHH
;gerencia.operaciones;Gerencia de Operaciones;AUTORIZANTE;OPERACIONES|INTERNET
;gerencia.atencion;Gerencia de Atención al Cliente;AUTORIZANTE;CALL
;gerencia.redes;Gerencia de Redes y Soporte;AUTORIZANTE;REDES Y SOPORTE
;gerencia.programacion;Gerencia de Programación;AUTORIZANTE;PROGRAMACION
;compras;Compras;ADMIN;
;finanzas;Finanzas;AYF;
;pagos;Pago a proveedores;AYF;
"""


def importar_usuarios(base, texto, email_propio=""):
    """Carga usuarios desde CSV (email;usuario;nombre;rol;sectores; la columna usuario es opcional). rol: ADMIN, AYF, AUTORIZANTE o CONSULTA.
    sectores separados por | (TODOS = todos los sectores). Devuelve (cargados, errores)."""
    delim = ";" if texto.count(";") >= texto.count(",") else ","
    cargados, errores = 0, []
    for n, fila in enumerate(csv.DictReader(io.StringIO(texto), delimiter=delim), start=2):
        fila = {(k or "").strip().lower(): (v or "").strip() for k, v in fila.items()}
        email = fila.get("email", "").lower()
        if not email:
            continue
        if "@" not in email or " " in email:
            errores.append("Fila %d: mail no válido." % n)
            continue
        rol = fila.get("rol", "").upper()
        sectores = [x.strip().upper() for x in fila.get("sectores", "").replace(",", "|").split("|") if x.strip()]
        if rol in ("ADMIN", "AYF", "COMPRAS"):
            rol_global, permisos = ("ADMIN" if rol == "ADMIN" else "COMPRAS"), {}
        elif rol in ("AUTORIZANTE", "CONSULTA"):
            rol_global = ""
            permisos = {TODOS: rol} if "TODOS" in sectores or TODOS in sectores else {x: rol for x in sectores}
            if not permisos:
                errores.append("Fila %d: faltan los sectores." % n)
                continue
        else:
            errores.append("Fila %d: rol desconocido (%s)." % (n, rol or "vacío"))
            continue
        if email == email_propio and rol_global != "ADMIN":
            errores.append("Fila %d: no te podés quitar el rol de administrador." % n)
            continue
        with base.conexion() as c:
            for x in permisos:
                if x != TODOS:
                    base.asegurar_sector(c, x)
        try:
            base.guardar_usuario(email, fila.get("nombre", ""), rol_global, True, permisos,
                                 usuario=fila.get("usuario") or None)
        except ValueError as e:
            errores.append("Fila %d: %s" % (n, e))
            continue
        cargados += 1
    return cargados, errores


def crear_app(ajustes, iniciar_sync=True):
    base = Base(ajustes.db_path)
    for email in ajustes.admins_iniciales:
        if not base.usuario(email):
            base.guardar_usuario(email, "", "ADMIN", True, {})
    comp = tuple(ajustes.sectores_compartidos)

    def autorizante(u, sector):
        return es_autorizante(u, sector, comp)

    def visibles(u):
        return sectores_visibles(u, base, comp)

    def ve(u, f):
        return puede_ver(u, f, comp)

    candado = threading.Lock()
    with candado:
        r = carpetas.sincronizar(base, ajustes.carpeta_autorizacion, ajustes.registro_facturas)
    for rutas in r["duplicados"]:
        print("[aviso] El mismo PDF está en dos carpetas; el portal usa la primera:", " | ".join(rutas))

    app = FastAPI(title="Portal AyF", docs_url=None, redoc_url=None, openapi_url=None)
    app.add_middleware(SessionMiddleware, secret_key=_clave_sesion(ajustes.carpeta_datos),
                       session_cookie="portal_ayf", same_site="lax",
                       https_only=ajustes.url_publica.startswith("https"), max_age=ajustes.sesion_max_min * 60)
    app.mount("/static", StaticFiles(directory=os.path.join(BASE_PORTAL, "static")), name="static")
    plantillas = Jinja2Templates(directory=os.path.join(BASE_PORTAL, "templates"))
    plantillas.env.filters["pesos"] = formato_pesos
    plantillas.env.filters["fecha"] = formato_fecha
    plantillas.env.filters["estado_txt"] = lambda e: ESTADO_TXT.get(e, e)
    plantillas.env.globals["otro_mes"] = lambda f: carpetas.es_de_otro_mes(
        f.get("mes_recepcion"), f.get("periodo_servicio") or f.get("periodo"))
    plantillas.env.globals["NOMBRE_ACCION"] = NOMBRE_ACCION
    app.state.base, app.state.ajustes = base, ajustes

    if iniciar_sync and ajustes.sync_intervalo_seg > 0:
        def bucle():
            while True:
                time.sleep(ajustes.sync_intervalo_seg)
                try:
                    with candado:
                        carpetas.sincronizar(base, ajustes.carpeta_autorizacion, ajustes.registro_facturas)
                except Exception as e:  # la red puede no estar: se reintenta en la próxima vuelta
                    print("[sync] error:", e)
        threading.Thread(target=bucle, daemon=True, name="sync-carpetas").start()

    # ── utilidades de request ───────────────────────────────────────────
    def usuario(request):
        if not autenticacion.sesion_vigente(request.session, ajustes):
            request.session.clear()
            raise IrAlIngreso()
        u = base.usuario(request.session["email"])
        if not u or not u["activo"]:
            request.session.clear()
            raise IrAlIngreso()
        if u["debe_cambiar"] and request.url.path not in ("/cambiar-clave", "/salir"):
            raise IrACambiarClave()
        return u

    def verificar_csrf(request, token):
        if not token or not secrets.compare_digest(token, request.session.get("csrf", "")):
            raise Prohibido("El formulario venció. Volvé a cargar la página.")

    def origen(request):
        return request.headers.get("x-forwarded-for", request.client.host if request.client else "")

    def avisar(request, texto, tipo="ok"):
        request.session["aviso"] = {"texto": texto, "tipo": tipo}

    def pagina(request, nombre, u=None, **ctx):
        aviso = request.session.pop("aviso", None)
        ctx.update(request=request, u=u, aviso=aviso, demo=ajustes.demo, modo=ajustes.modo,
                   carpeta=ajustes.carpeta_autorizacion,
                   csrf=request.session.get("csrf", ""), es_admin=u and es_admin(u),
                   es_compras=u and es_compras(u))
        return plantillas.TemplateResponse(request, nombre, ctx, status_code=ctx.pop("status", 200))

    @app.exception_handler(IrAlIngreso)
    async def _ir_al_ingreso(request, exc):
        return RedirectResponse("/ingresar", status_code=303)

    @app.exception_handler(IrACambiarClave)
    async def _ir_a_cambiar_clave(request, exc):
        return RedirectResponse("/cambiar-clave", status_code=303)

    @app.exception_handler(Prohibido)
    async def _prohibido(request, exc):
        return pagina(request, "error.html", None, mensaje=str(exc) or "No tenés permiso para esto.", status=403)

    # ── aplicar acciones ────────────────────────────────────────────────
    def aplicar(u, fid, accion, motivo, sector_nuevo="", ip=""):
        """Ejecuta una acción sobre una factura. Devuelve (ok, mensaje)."""
        motivo = (motivo or "").strip()
        with candado:
            f = base.factura(fid)
            if not f or not ve(u, f):
                raise Prohibido()
            if accion == "COMENTARIO":
                if not motivo:
                    return False, "Escribí el comentario."
                with base.conexion() as c:
                    base.registrar(c, fid, u["email"], "COMENTARIO", f["estado"], f["estado"], motivo, ip)
                return True, "Comentario guardado."

            sector_destino = f["sector"]
            if accion in ACCIONES_AUTORIZANTE:
                requerido, nuevo, obligatorio = ACCIONES_AUTORIZANTE[accion]
                if not autorizante(u, f["sector"]):
                    # AyF (Compras / administración) puede autorizar, y queda marcado; no rechaza ni observa.
                    if not (es_compras(u) and accion == "AUTORIZAR"):
                        raise Prohibido("No sos autorizante del sector " + f["sector"] + ".")
                    motivo = (MARCA_AYF + " " + motivo).strip()
            elif accion in ACCIONES_COMPRAS:
                requerido, nuevo, obligatorio = ACCIONES_COMPRAS[accion]
                if not es_compras(u):
                    raise Prohibido("Solo Compras puede hacer esto.")
            elif accion == "REVISAR":
                # una autorizada que hay que volver a mirar: la pasa a A REVISION quien autoriza el sector o Compras
                if not (autorizante(u, f["sector"]) or es_compras(u)):
                    raise Prohibido("Solo el autorizante del sector o Compras pueden pasarla a revisión.")
                requerido, nuevo, obligatorio = "AUTORIZADA", "OBSERVADA", True
            elif accion == "REASIGNAR":
                if not es_compras(u):
                    raise Prohibido("Solo Compras puede cambiar el sector.")
                if sector_nuevo not in base.sectores() or sector_nuevo == f["sector"]:
                    return False, "Elegí un sector distinto al actual."
                if f["estado"] not in ("PENDIENTE", "OBSERVADA", "RECHAZADA"):
                    return False, "Una factura " + f["estado"].lower() + " no se puede reasignar."
                requerido, nuevo, obligatorio, sector_destino = f["estado"], "PENDIENTE", True, sector_nuevo
            elif accion == "DESHACER":
                ultimo = next((h for h in base.historial(fid) if h["estado_anterior"] != h["estado_nuevo"]), None)
                if not ultimo or ultimo["accion"] not in ACCIONES_DESHACIBLES or ultimo["estado_nuevo"] != f["estado"]:
                    return False, "No hay una acción para deshacer."
                vencido = datetime.now() - datetime.strptime(ultimo["fecha"], "%Y-%m-%d %H:%M:%S") > timedelta(
                    hours=ajustes.horas_deshacer)
                if ultimo["usuario"] != u["email"] or vencido:
                    if not es_admin(u):
                        return False, "Solo quien hizo la acción puede deshacerla, dentro de las %d horas." % ajustes.horas_deshacer
                    if not motivo:
                        return False, "Como administrador tenés que indicar el motivo."
                requerido, nuevo, obligatorio = f["estado"], "PENDIENTE", False
            else:
                return False, "Acción desconocida."

            if f["estado"] != requerido:
                return False, "La factura ya está %s: otra persona la resolvió antes." % f["estado"].lower()
            if obligatorio and not motivo:
                return False, "Para %s tenés que escribir el motivo." % accion.lower()
            if not f["presente"]:
                return False, "El PDF ya no está en la carpeta de autorización. Avisá a Compras."
            try:
                ruta_nueva = carpetas.mover(ajustes.carpeta_autorizacion, f["ruta_rel"], sector_destino, nuevo)
            except (OSError, ValueError) as e:
                return False, "No se pudo mover el PDF: %s" % e
            with base.conexion() as c:
                c.execute("UPDATE facturas SET estado=?, sector=?, ruta_rel=?, actualizado=? WHERE id=?",
                          (nuevo, sector_destino, ruta_nueva, ahora(), fid))
                if sector_destino != f["sector"]:
                    motivo = "De %s a %s. %s" % (f["sector"], sector_destino, motivo)
                base.registrar(c, fid, u["email"], accion, f["estado"], nuevo, motivo, ip)
            return True, "Listo: %s %s." % (f["razon_social"], NOMBRE_ACCION.get(accion, accion).lower())

    def sectores_que_autoriza(u):
        return [s for s in base.sectores() if autorizante(u, s)]

    def mis_pendientes(u):
        return [f for f in base.facturas(sectores=sectores_que_autoriza(u), estados=["PENDIENTE"]) if not f["visa"]]

    # ── ingreso ─────────────────────────────────────────────────────────
    def pantalla_ingreso(request, error="", ingresado=""):
        if not request.session.get("csrf_ingreso"):
            request.session["csrf_ingreso"] = secrets.token_urlsafe(24)
        usuarios_demo = [x for x in base.usuarios() if x["activo"]] if ajustes.demo else []
        r = pagina(request, "ingresar.html", None, usuarios_demo=usuarios_demo, google=bool(ajustes.google_client_id),
                   csrf_ingreso=request.session["csrf_ingreso"], error=error, ingresado=ingresado)
        if error:
            r.status_code = 401
        return r

    @app.get("/ingresar")
    def ingresar(request: Request):
        return pantalla_ingreso(request)

    @app.post("/ingresar")
    def ingresar_clave(request: Request, usuario_o_mail: str = Form(""), clave: str = Form(""), csrf: str = Form("")):
        esperado = request.session.get("csrf_ingreso", "")
        if not csrf or not esperado or not secrets.compare_digest(csrf, esperado):
            return pantalla_ingreso(request, "El formulario venció. Probá de nuevo.")
        texto = usuario_o_mail.strip()[:200]
        x = base.usuario_por_ingreso(texto)
        if x and x["bloqueada_hasta"] and x["bloqueada_hasta"] > ahora():
            autenticacion.clave_correcta(clave, "")  # mismo tiempo de respuesta
            return pantalla_ingreso(request, "Demasiados intentos. Probá de nuevo en %d minutos o pedile a AyF que "
                                    "te dé una contraseña nueva." % autenticacion.BLOQUEO_MIN, texto)
        if not x or not x["activo"] or not autenticacion.clave_correcta(clave, x["clave"]):
            if x and x["activo"]:
                base.intento_fallido(x["email"], autenticacion.INTENTOS_MAX, autenticacion.BLOQUEO_MIN)
            return pantalla_ingreso(request, "Usuario o contraseña incorrectos.", texto)
        base.ingreso_correcto(x["email"])
        autenticacion.iniciar_sesion(request.session, x["email"])
        return RedirectResponse("/cambiar-clave" if x["debe_cambiar"] else "/", status_code=303)

    @app.get("/cambiar-clave")
    def cambiar_clave(request: Request):
        u = usuario(request)
        return pagina(request, "cambiar_clave.html", u, obligatorio=bool(u["debe_cambiar"]))

    @app.post("/cambiar-clave")
    def cambiar_clave_guardar(request: Request, actual: str = Form(""), nueva: str = Form(""), repetida: str = Form(""),
                              csrf: str = Form("")):
        u = usuario(request)
        verificar_csrf(request, csrf)
        if u["clave"] and not autenticacion.clave_correcta(actual, u["clave"]):
            avisar(request, "La contraseña actual no es correcta.", "error")
            return RedirectResponse("/cambiar-clave", status_code=303)
        problema = autenticacion.problema_clave_nueva(nueva, repetida, u["usuario"] or u["email"])
        if not problema and actual and actual == nueva:
            problema = "La contraseña nueva tiene que ser distinta de la actual."
        if problema:
            avisar(request, problema, "error")
            return RedirectResponse("/cambiar-clave", status_code=303)
        base.fijar_clave(u["email"], autenticacion.huella_clave(nueva), False)
        avisar(request, "Contraseña cambiada.")
        return RedirectResponse("/", status_code=303)

    @app.post("/ingresar/demo")
    def ingresar_demo(request: Request, email: str = Form(...)):
        if not ajustes.demo:
            raise Prohibido("El ingreso de prueba solo existe en modo demo.")
        u = base.usuario(email)
        if not u or not u["activo"]:
            raise Prohibido("Usuario no habilitado.")
        autenticacion.iniciar_sesion(request.session, u["email"])
        return RedirectResponse("/", status_code=303)

    @app.get("/ingresar/google")
    def ingresar_google(request: Request):
        if not ajustes.google_client_id:
            raise Prohibido("Falta configurar el ingreso con Google (GOOGLE_CLIENT_ID).")
        return RedirectResponse(autenticacion.url_ingreso_google(ajustes, request.session), status_code=303)

    @app.get("/auth/google")
    def auth_google(request: Request, code: str = "", state: str = ""):
        esperado = request.session.pop("oauth_state", "")
        if not code or not esperado or not secrets.compare_digest(state, esperado):
            raise Prohibido("El ingreso venció. Probá de nuevo.")
        try:
            email, nombre = autenticacion.mail_de_google(ajustes, code)
        except ValueError as e:
            raise Prohibido(str(e))
        u = base.usuario(email)
        if not u or not u["activo"]:
            raise Prohibido("La cuenta %s no está habilitada en el portal. Pedile el acceso a AyF." % email)
        if not u["nombre"] and nombre:
            base.guardar_usuario(email, nombre, u["rol_global"], True, u["permisos"])
        autenticacion.iniciar_sesion(request.session, email)
        return RedirectResponse("/", status_code=303)

    @app.post("/salir")
    def salir(request: Request):
        request.session.clear()
        return RedirectResponse("/ingresar", status_code=303)

    # ── bandeja ─────────────────────────────────────────────────────────
    @app.get("/")
    def bandeja(request: Request, sector: str = "", q: str = ""):
        u = usuario(request)
        pendientes = mis_pendientes(u)
        if sector:
            pendientes = [f for f in pendientes if f["sector"] == sector]
        if q:
            ql = q.lower()
            pendientes = [f for f in pendientes if ql in (f["razon_social"] + " " + f["numero"] + " " + f["oc"]).lower()]
        for f in pendientes:
            f["dias"] = dias_habiles(f["alta"])
            f["alerta"] = f["dias"] >= ajustes.dias_alerta
        vis = visibles(u)
        mes = date.today().strftime("%Y-%m")
        autorizadas_mes = [f for f in base.facturas(sectores=vis, estados=["AUTORIZADA"])
                           if f["actualizado"].startswith(mes)]
        observadas = base.facturas(sectores=vis, estados=["OBSERVADA"])
        rechazadas = base.facturas(sectores=vis, estados=["RECHAZADA"]) if es_compras(u) else []
        for f in observadas + rechazadas:
            h = next((h for h in base.historial(f["id"]) if h["estado_nuevo"] == f["estado"]
                      and h["estado_anterior"] != h["estado_nuevo"]), None)
            f["motivo"] = (h or {}).get("motivo", "")
            f["dias"] = dias_habiles(h["fecha"]) if h else dias_habiles(f["alta"])
        sectores_aut = sectores_que_autoriza(u)
        # quien no autoriza (consulta o AyF) ve las pendientes de lo que puede ver
        consulta = [] if sectores_aut else [f for f in base.facturas(sectores=vis, estados=["PENDIENTE"])
                                            if not f["visa"]]
        for f in consulta:
            f["dias"] = dias_habiles(f["alta"])
            f["alerta"] = f["dias"] >= ajustes.dias_alerta
        return pagina(request, "bandeja.html", u, pendientes=pendientes, observadas=observadas,
                      rechazadas=rechazadas, consulta=consulta, autorizadas_mes=len(autorizadas_mes),
                      sectores_aut=sectores_aut, sector=sector, q=q, dias_alerta=ajustes.dias_alerta,
                      total_pendientes=len(pendientes) if sectores_aut else len(consulta))

    @app.post("/bandeja/autorizar")
    async def autorizar_varias(request: Request):
        u = usuario(request)
        form = await request.form()
        verificar_csrf(request, form.get("csrf"))
        ids = [int(x) for x in form.getlist("ids") if str(x).isdigit()]
        ok, errores = 0, []
        for fid in ids:
            hecho, msj = aplicar(u, fid, "AUTORIZAR", "", ip=origen(request))
            ok += hecho
            if not hecho:
                errores.append(msj)
        avisar(request, "Se autorizaron %d factura(s). %s" % (ok, " ".join(errores)), "ok" if not errores else "error")
        return RedirectResponse("/", status_code=303)

    # ── ficha ───────────────────────────────────────────────────────────
    @app.get("/factura/{fid}")
    def ficha(request: Request, fid: int):
        u = usuario(request)
        f = base.factura(fid)
        if not f or not ve(u, f):
            raise Prohibido("No tenés acceso a esta factura.")
        pend = [x["id"] for x in mis_pendientes(u)]
        if fid in pend:
            despues = pend[pend.index(fid) + 1:]
            siguiente = despues[0] if despues else None
        else:
            siguiente = pend[0] if pend else None
        historial = base.historial(fid)
        ultimo = next((h for h in historial if h["estado_anterior"] != h["estado_nuevo"]), None)
        puede_deshacer = bool(ultimo and ultimo["accion"] in ACCIONES_DESHACIBLES and ultimo["estado_nuevo"] == f["estado"]
                              and (es_admin(u) or ultimo["usuario"] == u["email"]))
        motivo_estado = None
        if f["estado"] in ("OBSERVADA", "RECHAZADA", "ANULADA"):
            motivo_estado = next((h for h in historial if h["estado_nuevo"] == f["estado"] and h["motivo"]
                                  and h["estado_anterior"] != h["estado_nuevo"]), None)
            if motivo_estado:
                quien = base.usuario(motivo_estado["usuario"]) if "@" in motivo_estado["usuario"] else None
                motivo_estado = dict(motivo_estado, nombre=(quien or {}).get("nombre") or motivo_estado["usuario"])
        return pagina(request, "ficha.html", u, f=f, historial=historial, siguiente=siguiente,
                      motivo_estado=motivo_estado,
                      puede_revisar=f["estado"] == "AUTORIZADA" and (autorizante(u, f["sector"]) or es_compras(u)),
                      autoriza=f["estado"] == "PENDIENTE" and autorizante(u, f["sector"]),
                      autoriza_ayf=f["estado"] == "PENDIENTE" and not autorizante(u, f["sector"]) and es_compras(u),
                      puede_deshacer=puede_deshacer, sectores=base.sectores(), dias=dias_habiles(f["alta"]))

    @app.get("/factura/{fid}/pdf")
    def pdf(request: Request, fid: int):
        u = usuario(request)
        f = base.factura(fid)
        if not f or not ve(u, f):
            raise Prohibido("No tenés acceso a esta factura.")
        try:
            ruta = carpetas.ruta_segura(ajustes.carpeta_autorizacion, f["ruta_rel"])
        except ValueError:
            raise Prohibido()
        if not os.path.isfile(ruta):
            return Response("El PDF no está en la carpeta.", status_code=404)
        return FileResponse(ruta, media_type="application/pdf", content_disposition_type="inline",
                            filename=f["archivo"], headers={"Cache-Control": "private, no-store"})

    @app.post("/factura/{fid}/accion")
    def accion(request: Request, fid: int, accion: str = Form(...), motivo: str = Form(""),
               sector_nuevo: str = Form(""), csrf: str = Form(""), seguir: str = Form("")):
        u = usuario(request)
        verificar_csrf(request, csrf)
        ok, msj = aplicar(u, fid, accion, motivo, sector_nuevo, origen(request))
        avisar(request, msj, "ok" if ok else "error")
        if ok and seguir and accion in ACCIONES_AUTORIZANTE:
            pend = [x["id"] for x in mis_pendientes(u)]
            return RedirectResponse("/factura/%d" % pend[0] if pend else "/", status_code=303)
        return RedirectResponse("/factura/%d" % fid, status_code=303)

    # ── buscador ────────────────────────────────────────────────────────
    def _buscar(u, q, estado, sector, desde, hasta):
        vis = visibles(u)
        if sector:
            vis = [s for s in vis if s == sector]
        return base.facturas(sectores=vis, estados=[estado] if estado in ESTADOS else None,
                             texto=q.strip(), desde=desde, hasta=hasta)

    @app.get("/buscar")
    def buscar(request: Request, q: str = "", estado: str = "", sector: str = "", desde: str = "", hasta: str = ""):
        u = usuario(request)
        filas = list(reversed(_buscar(u, q, estado, sector, desde, hasta)))
        return pagina(request, "buscar.html", u, filas=filas, q=q, estado=estado, sector=sector, desde=desde,
                      hasta=hasta, estados=ESTADOS, sectores=visibles(u))

    @app.get("/buscar.csv")
    def buscar_csv(request: Request, q: str = "", estado: str = "", sector: str = "", desde: str = "", hasta: str = ""):
        u = usuario(request)
        salida = io.StringIO()
        w = csv.writer(salida, delimiter=";")
        w.writerow(["Proveedor", "CUIT", "Tipo", "Número", "OC", "Concepto", "Mes de recepción", "Período del servicio",
                    "Sector", "Estado",
                    "Fecha emisión", "Total",
                    "Alta en portal", "Último cambio", "Archivo"])
        for f in _buscar(u, q, estado, sector, desde, hasta):
            total = "" if f["total"] is None else ("%.2f" % f["total"]).replace(".", ",")
            w.writerow([f["razon_social"], f["cuit"], f["tipo"], f["numero"], f["oc"], f["concepto"], f["mes_recepcion"],
                        f["periodo_servicio"] or "", f["sector"], f["estado"],
                        f["fecha_emision"], total, f["alta"], f["actualizado"], f["archivo"]])
        return Response("\ufeff" + salida.getvalue(), media_type="text/csv; charset=utf-8",
                        headers={"Content-Disposition": 'attachment; filename="facturas.csv"'})

    # ── reporte de precios ──────────────────────────────────────────────
    def _reporte(u, proveedor):
        facturas = reportes.cargar(base, visibles(u), ajustes.registros_reportes or [ajustes.registro_facturas])
        lista = reportes.proveedores(facturas)
        clave = proveedor or (lista[0][0] if lista else "")
        if clave and clave not in {x[0] for x in lista}:
            raise Prohibido("No tenés acceso a ese proveedor.")
        fs = reportes.serie(facturas, clave) if clave else []
        return lista, clave, fs

    @app.get("/reportes/precios")
    def reporte_precios(request: Request, proveedor: str = ""):
        u = usuario(request)
        lista, clave, fs = _reporte(u, proveedor)
        nombre = next((x[1] for x in lista if x[0] == clave), "")
        grafico = reportes.grafico(fs, "Neto facturado por mes · " + nombre) if fs else ""
        its = reportes.items(fs)
        return pagina(request, "precios.html", u, lista=lista, clave=clave, proveedor_nombre=nombre, filas=list(reversed(fs)),
                      resumen=reportes.resumen(fs), grafico=grafico, items=its, conceptos=reportes.por_concepto(fs))

    @app.get("/reportes/precios.csv")
    def reporte_precios_csv(request: Request, proveedor: str = ""):
        u = usuario(request)
        _, _, fs = _reporte(u, proveedor)
        salida = io.StringIO()
        w = csv.writer(salida, delimiter=";")
        w.writerow(["Fecha emisión", "Proveedor", "CUIT", "Tipo", "Número", "Concepto", "Mes de recepción", "Período del servicio",
                    "Sector",
                    "Neto", "Total", "Variación vs anterior del mismo concepto %", "Archivo"])
        num = lambda v: "" if v is None else ("%.2f" % v).replace(".", ",")  # noqa: E731
        for f in fs:
            w.writerow([f["fecha"].strftime("%d/%m/%Y"), f["razon_social"], f["cuit"], f["tipo"], f["numero"],
                        f["concepto"], f["mes_recepcion"], f["periodo"], f["sector"],
                        num(f["neto"]), num(f["total"]), num(f["variacion"]), f["archivo"]])
        return Response("\ufeff" + salida.getvalue(), media_type="text/csv; charset=utf-8",
                        headers={"Content-Disposition": 'attachment; filename="evolucion_precios.csv"'})

    # ── administración ──────────────────────────────────────────────────
    @app.get("/admin/usuarios")
    def admin_usuarios(request: Request, editar: str = "", clave_nueva=None):
        u = usuario(request)
        if not es_admin(u):
            raise Prohibido("Solo administradores.")
        return pagina(request, "admin_usuarios.html", u, usuarios=base.usuarios(), sectores=base.sectores(),
                      clave_nueva=clave_nueva,
                      sin_autorizante=[x for x in base.sectores_sin_autorizante() if x not in comp]
                      if not any(TODOS in x["permisos"] and x["activo"] for x in base.usuarios()) else [],
                      roles=ROLES_GLOBALES, compartidos=comp,
                      editar=base.usuario(editar) if editar else None)

    @app.post("/admin/usuarios")
    async def admin_guardar(request: Request):
        u = usuario(request)
        if not es_admin(u):
            raise Prohibido("Solo administradores.")
        form = await request.form()
        verificar_csrf(request, form.get("csrf"))
        email = str(form.get("email", "")).strip().lower()
        if "@" not in email or " " in email or len(email) > 200:
            avisar(request, "El mail no es válido.", "error")
            return RedirectResponse("/admin/usuarios", status_code=303)
        rol = str(form.get("rol_global", ""))
        activo = form.get("activo") == "1"
        if email == u["email"] and (rol != "ADMIN" or not activo):
            avisar(request, "No podés quitarte a vos misma el rol de administrador.", "error")
            return RedirectResponse("/admin/usuarios", status_code=303)
        permisos = {s: str(form.get("perm_" + s, "")) for s in base.sectores()}
        if form.get("todos") == "1":
            permisos = {TODOS: "AUTORIZANTE"}
        try:
            base.guardar_usuario(email, str(form.get("nombre", "")), rol, activo, permisos,
                                 usuario=str(form.get("usuario", "")).strip())
        except ValueError as e:
            avisar(request, str(e), "error")
            return RedirectResponse("/admin/usuarios", status_code=303)
        avisar(request, "Usuario %s guardado." % email)
        return RedirectResponse("/admin/usuarios", status_code=303)

    @app.post("/admin/usuarios/clave")
    def admin_clave(request: Request, email: str = Form(""), csrf: str = Form("")):
        u = usuario(request)
        if not es_admin(u):
            raise Prohibido("Solo administradores.")
        verificar_csrf(request, csrf)
        x = base.usuario(email)
        if not x:
            raise Prohibido("Ese usuario no existe.")
        temporal = autenticacion.clave_temporal()
        base.fijar_clave(x["email"], autenticacion.huella_clave(temporal), True)
        # se muestra una sola vez en esta pantalla; no queda guardada en ningún lado
        return admin_usuarios(request, "", {"email": x["email"], "usuario": x["usuario"] or x["email"], "clave": temporal})

    @app.get("/admin/usuarios/plantilla.csv")
    def admin_plantilla(request: Request):
        u = usuario(request)
        if not es_admin(u):
            raise Prohibido("Solo administradores.")
        return Response("\ufeff" + PLANTILLA_USUARIOS, media_type="text/csv; charset=utf-8",
                        headers={"Content-Disposition": 'attachment; filename="usuarios_portal.csv"'})

    @app.post("/admin/usuarios/importar")
    async def admin_importar(request: Request):
        u = usuario(request)
        if not es_admin(u):
            raise Prohibido("Solo administradores.")
        form = await request.form()
        verificar_csrf(request, form.get("csrf"))
        archivo = form.get("archivo")
        if not archivo or not hasattr(archivo, "read"):
            avisar(request, "Elegí el archivo CSV.", "error")
            return RedirectResponse("/admin/usuarios", status_code=303)
        texto = (await archivo.read())[:500_000].decode("utf-8-sig", errors="replace")
        cargados, errores = importar_usuarios(base, texto, u["email"])
        avisar(request, "Se cargaron %d usuario(s). %s" % (cargados, " ".join(errores[:10])),
               "ok" if not errores else "error")
        return RedirectResponse("/admin/usuarios", status_code=303)

    @app.get("/admin/auditoria")
    def admin_auditoria(request: Request, usuario_q: str = "", q: str = ""):
        u = usuario(request)
        if not es_admin(u):
            raise Prohibido("Solo administradores.")
        return pagina(request, "auditoria.html", u, filas=base.auditoria(usuario_q, q), usuario_q=usuario_q, q=q)

    @app.post("/admin/sincronizar")
    async def admin_sincronizar(request: Request):
        u = usuario(request)
        if not es_admin(u):
            raise Prohibido("Solo administradores.")
        form = await request.form()
        verificar_csrf(request, form.get("csrf"))
        with candado:
            r = carpetas.sincronizar(base, ajustes.carpeta_autorizacion, ajustes.registro_facturas)
        texto = "Carpetas revisadas: %(nuevas)d nuevas, %(movidas)d movidas a mano, %(faltantes)d que ya no están." % r
        if r["duplicados"]:
            texto += " PDF repetidos en dos carpetas (se usa la primera): " + "; ".join(" y ".join(d) for d in r["duplicados"])
        avisar(request, texto, "error" if r["duplicados"] else "ok")
        return RedirectResponse("/admin/auditoria", status_code=303)

    return app


if __name__ == "__main__":
    import uvicorn
    import config_portal

    aj = config_portal.cargar_ajustes()
    if len(sys.argv) == 3 and sys.argv[1] == "--clave":
        # python app.py --clave <usuario o mail>: contraseña temporal (para el primer administrador)
        b = Base(aj.db_path)
        for email in aj.admins_iniciales:
            if not b.usuario(email):
                b.guardar_usuario(email, "", "ADMIN", True, {})
        x = b.usuario_por_ingreso(sys.argv[2])
        if not x:
            raise SystemExit("No existe el usuario %s. Cargalo en ADMINS_INICIALES o desde Usuarios." % sys.argv[2])
        t = autenticacion.clave_temporal()
        b.fijar_clave(x["email"], autenticacion.huella_clave(t), True)
        print("Contraseña temporal de %s: %s  (al entrar se pide cambiarla)" % (x["usuario"] or x["email"], t))
        raise SystemExit(0)
    if aj.modo == "copia":
        import crear_demo
        b = Base(aj.db_path)
        if not b.usuarios():
            crear_demo.sembrar_usuarios(b)
        print("MODO COPIA: el portal mueve los PDF dentro de %s (no en la carpeta real)." % aj.carpeta_autorizacion)
    if aj.modo == "demo":
        import crear_demo
        if crear_demo.desactualizada(aj):
            print("Armando la demo (puede tardar un minuto la primera vez)...")
            crear_demo.crear(aj)
    print("Leyendo la carpeta de facturas (la primera vez lee cada PDF y puede tardar unos minutos)...", flush=True)
    app_portal = crear_app(aj)
    print("Portal AyF en modo %s. Carpeta: %s" % (aj.modo, aj.carpeta_autorizacion))
    print("Abrí %s en el navegador. Para cerrarlo, cerrá esta ventana." % aj.url_publica)
    uvicorn.run(app_portal, host=config_portal.HOST, port=config_portal.PUERTO,
                proxy_headers=True, forwarded_allow_ips="127.0.0.1")
