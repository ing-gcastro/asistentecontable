"""Base SQLite del portal: usuarios, permisos por sector, facturas e historial (auditoría)."""
import os
import re
import sqlite3
from contextlib import contextmanager
from datetime import datetime, timedelta

ESTADOS = ("PENDIENTE", "AUTORIZADA", "OBSERVADA", "RECHAZADA", "ANULADA")
ROLES_GLOBALES = ("", "COMPRAS", "ADMIN")
ROLES_SECTOR = ("AUTORIZANTE", "CONSULTA")

ESQUEMA = """
CREATE TABLE IF NOT EXISTS usuarios (
    email TEXT PRIMARY KEY,
    nombre TEXT NOT NULL DEFAULT '',
    rol_global TEXT NOT NULL DEFAULT '',
    activo INTEGER NOT NULL DEFAULT 1,
    creado TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS permisos (
    email TEXT NOT NULL REFERENCES usuarios(email),
    sector TEXT NOT NULL,
    rol TEXT NOT NULL,
    PRIMARY KEY (email, sector)
);
CREATE TABLE IF NOT EXISTS sectores (
    nombre TEXT PRIMARY KEY
);
CREATE TABLE IF NOT EXISTS facturas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    archivo TEXT NOT NULL UNIQUE,
    ruta_rel TEXT NOT NULL,
    sector TEXT NOT NULL,
    estado TEXT NOT NULL,
    razon_social TEXT NOT NULL DEFAULT '',
    cuit TEXT NOT NULL DEFAULT '',
    tipo TEXT NOT NULL DEFAULT '',
    numero TEXT NOT NULL DEFAULT '',
    oc TEXT NOT NULL DEFAULT '',
    empresa TEXT NOT NULL DEFAULT '',
    fecha_emision TEXT NOT NULL DEFAULT '',
    neto REAL,
    iva REAL,
    total REAL,
    visa INTEGER NOT NULL DEFAULT 0,
    concepto TEXT NOT NULL DEFAULT '',
    mes_recepcion TEXT NOT NULL DEFAULT '',
    periodo_servicio TEXT,
    presente INTEGER NOT NULL DEFAULT 1,
    alta TEXT NOT NULL,
    actualizado TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS historial (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    factura_id INTEGER NOT NULL REFERENCES facturas(id),
    fecha TEXT NOT NULL,
    usuario TEXT NOT NULL,
    accion TEXT NOT NULL,
    estado_anterior TEXT NOT NULL DEFAULT '',
    estado_nuevo TEXT NOT NULL DEFAULT '',
    motivo TEXT NOT NULL DEFAULT '',
    origen TEXT NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS ix_facturas_estado ON facturas(estado, sector);
CREATE INDEX IF NOT EXISTS ix_historial_factura ON historial(factura_id);
-- El historial no se puede modificar ni borrar.
CREATE TRIGGER IF NOT EXISTS historial_sin_update BEFORE UPDATE ON historial
BEGIN SELECT RAISE(ABORT, 'el historial no se modifica'); END;
CREATE TRIGGER IF NOT EXISTS historial_sin_delete BEFORE DELETE ON historial
BEGIN SELECT RAISE(ABORT, 'el historial no se borra'); END;
"""


def ahora():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class Base:
    def __init__(self, ruta):
        self.ruta = ruta
        os.makedirs(os.path.dirname(os.path.abspath(ruta)), exist_ok=True)
        with self.conexion() as c:
            c.executescript(ESQUEMA)
            cols_u = {r[1] for r in c.execute("PRAGMA table_info(usuarios)")}
            for col, tipo in (("usuario", "TEXT"), ("clave", "TEXT NOT NULL DEFAULT ''"),
                              ("debe_cambiar", "INTEGER NOT NULL DEFAULT 0"), ("intentos", "INTEGER NOT NULL DEFAULT 0"),
                              ("bloqueada_hasta", "TEXT NOT NULL DEFAULT ''")):
                if col not in cols_u:
                    c.execute("ALTER TABLE usuarios ADD COLUMN %s %s" % (col, tipo))
            c.execute("CREATE UNIQUE INDEX IF NOT EXISTS ix_usuarios_usuario ON usuarios(usuario)")
            columnas = {r[1] for r in c.execute("PRAGMA table_info(facturas)")}
            for col, tipo in (("concepto", "TEXT NOT NULL DEFAULT ''"), ("mes_recepcion", "TEXT NOT NULL DEFAULT ''"),
                              ("periodo_servicio", "TEXT")):  # bases creadas antes de que existieran
                if col not in columnas:
                    c.execute("ALTER TABLE facturas ADD COLUMN %s %s" % (col, tipo))

    @contextmanager
    def conexion(self):
        c = sqlite3.connect(self.ruta, timeout=30)
        c.row_factory = sqlite3.Row
        c.execute("PRAGMA foreign_keys = ON")
        try:
            yield c
            c.commit()
        except Exception:
            c.rollback()
            raise
        finally:
            c.close()

    # ── usuarios y permisos ─────────────────────────────────────────────
    def usuario(self, email):
        with self.conexion() as c:
            u = c.execute("SELECT * FROM usuarios WHERE email = ?", (email.lower(),)).fetchone()
            if not u:
                return None
            u = dict(u)
            u["permisos"] = {r["sector"]: r["rol"] for r in c.execute(
                "SELECT sector, rol FROM permisos WHERE email = ?", (u["email"],))}
            return u

    def usuario_por_ingreso(self, texto):
        """El usuario que ingresa con su nombre de usuario o su mail."""
        t = (texto or "").strip().lower()
        if not t:
            return None
        with self.conexion() as c:
            fila = c.execute("SELECT email FROM usuarios WHERE usuario = ? OR email = ?", (t, t)).fetchone()
        return self.usuario(fila["email"]) if fila else None

    def fijar_clave(self, email, clave_hash, debe_cambiar):
        with self.conexion() as c:
            c.execute("UPDATE usuarios SET clave = ?, debe_cambiar = ?, intentos = 0, bloqueada_hasta = '' WHERE email = ?",
                      (clave_hash, 1 if debe_cambiar else 0, email))

    def intento_fallido(self, email, maximo, minutos):
        """Suma un intento fallido; al llegar a `maximo` bloquea la cuenta `minutos` minutos."""
        with self.conexion() as c:
            n = c.execute("SELECT intentos FROM usuarios WHERE email = ?", (email,)).fetchone()["intentos"] + 1
            hasta = ""
            if n >= maximo:
                hasta = (datetime.now() + timedelta(minutes=minutos)).strftime("%Y-%m-%d %H:%M:%S")
                n = 0
            c.execute("UPDATE usuarios SET intentos = ?, bloqueada_hasta = ? WHERE email = ?", (n, hasta, email))

    def ingreso_correcto(self, email):
        with self.conexion() as c:
            c.execute("UPDATE usuarios SET intentos = 0, bloqueada_hasta = '' WHERE email = ?", (email,))

    def usuarios(self):
        with self.conexion() as c:
            filas = [dict(r) for r in c.execute("SELECT * FROM usuarios ORDER BY activo DESC, nombre, email")]
            for u in filas:
                u["permisos"] = {r["sector"]: r["rol"] for r in c.execute(
                    "SELECT sector, rol FROM permisos WHERE email = ?", (u["email"],))}
            return filas

    def guardar_usuario(self, email, nombre, rol_global, activo, permisos, usuario=None):
        """usuario=None deja el nombre de usuario como está; '' lo borra."""
        email = email.strip().lower()
        if rol_global not in ROLES_GLOBALES:
            raise ValueError("rol no válido")
        if usuario:
            usuario = usuario.strip().lower()
            if not re.fullmatch(r"[a-z0-9._-]{3,40}", usuario):
                raise ValueError("El usuario va en minúsculas, sin espacios ni acentos (3 a 40 letras, números, . _ -).")
        with self.conexion() as c:
            if usuario:
                otro = c.execute("SELECT email FROM usuarios WHERE (usuario = ? OR email = ?) AND email <> ?",
                                 (usuario, usuario, email)).fetchone()
                if otro:
                    raise ValueError("El usuario %s ya lo tiene otra persona." % usuario)
            c.execute(
                "INSERT INTO usuarios (email, nombre, rol_global, activo, creado) VALUES (?,?,?,?,?) "
                "ON CONFLICT(email) DO UPDATE SET nombre=excluded.nombre, rol_global=excluded.rol_global, "
                "activo=excluded.activo", (email, nombre.strip(), rol_global, 1 if activo else 0, ahora()))
            if usuario is not None:
                c.execute("UPDATE usuarios SET usuario = ? WHERE email = ?", (usuario or None, email))
            c.execute("DELETE FROM permisos WHERE email = ?", (email,))
            for sector, rol in permisos.items():
                if rol in ROLES_SECTOR:
                    c.execute("INSERT INTO permisos (email, sector, rol) VALUES (?,?,?)", (email, sector, rol))

    # ── sectores ───────────────────────────────────────────────────────
    def sectores(self):
        with self.conexion() as c:
            return [r["nombre"] for r in c.execute("SELECT nombre FROM sectores ORDER BY nombre")]

    def asegurar_sector(self, c, nombre):
        c.execute("INSERT OR IGNORE INTO sectores (nombre) VALUES (?)", (nombre,))

    def sectores_sin_autorizante(self):
        with self.conexion() as c:
            return [r["nombre"] for r in c.execute(
                "SELECT s.nombre FROM sectores s WHERE NOT EXISTS ("
                " SELECT 1 FROM permisos p JOIN usuarios u ON u.email = p.email"
                " WHERE p.sector = s.nombre AND p.rol = 'AUTORIZANTE' AND u.activo = 1)"
                " ORDER BY s.nombre")]

    # ── facturas ───────────────────────────────────────────────────────
    def factura(self, fid):
        with self.conexion() as c:
            f = c.execute("SELECT * FROM facturas WHERE id = ?", (fid,)).fetchone()
            return dict(f) if f else None

    def historial(self, fid):
        with self.conexion() as c:
            return [dict(r) for r in c.execute(
                "SELECT * FROM historial WHERE factura_id = ? ORDER BY id DESC", (fid,))]

    def facturas(self, sectores=None, estados=None, texto="", desde="", hasta="", limite=1000):
        sql, args = ["SELECT * FROM facturas WHERE presente = 1"], []
        if sectores is not None:
            if not sectores:
                return []
            sql.append("AND sector IN (%s)" % ",".join("?" * len(sectores)))
            args += list(sectores)
        if estados:
            sql.append("AND estado IN (%s)" % ",".join("?" * len(estados)))
            args += list(estados)
        if texto:
            sql.append("AND (razon_social LIKE ? OR numero LIKE ? OR cuit LIKE ? OR oc LIKE ? OR archivo LIKE ?"
                       " OR concepto LIKE ?)")
            args += ["%" + texto + "%"] * 6
        if desde:
            sql.append("AND substr(alta, 1, 10) >= ?")
            args.append(desde)
        if hasta:
            sql.append("AND substr(alta, 1, 10) <= ?")
            args.append(hasta)
        sql.append("ORDER BY alta ASC, id ASC LIMIT ?")
        args.append(limite)
        with self.conexion() as c:
            return [dict(r) for r in c.execute(" ".join(sql), args)]

    def registrar(self, c, fid, usuario, accion, anterior="", nuevo="", motivo="", origen=""):
        c.execute(
            "INSERT INTO historial (factura_id, fecha, usuario, accion, estado_anterior, estado_nuevo, motivo, origen)"
            " VALUES (?,?,?,?,?,?,?,?)", (fid, ahora(), usuario, accion, anterior, nuevo, motivo, origen))

    def auditoria(self, usuario="", texto="", limite=500):
        sql = ("SELECT h.*, f.archivo, f.sector FROM historial h JOIN facturas f ON f.id = h.factura_id WHERE 1=1")
        args = []
        if usuario:
            sql += " AND h.usuario LIKE ?"
            args.append("%" + usuario + "%")
        if texto:
            sql += " AND (f.archivo LIKE ? OR h.motivo LIKE ?)"
            args += ["%" + texto + "%"] * 2
        sql += " ORDER BY h.id DESC LIMIT ?"
        args.append(limite)
        with self.conexion() as c:
            return [dict(r) for r in c.execute(sql, args)]
