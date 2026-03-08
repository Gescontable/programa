from __future__ import annotations

import io
import os
import re
import sqlite3
from contextlib import contextmanager
from datetime import date
import calendar as pycal
from typing import Any

from flask import (
    Flask,
    flash,
    redirect,
    render_template_string,
    request,
    send_file,
    url_for,
)

# =========================
# Config
# =========================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "tarjas.db")
APP_EMPRESA = "GESCONTABLE"
APP_LOGO_PATH = "logo new gescontable.jpg"
SECRET_KEY = "gescontable-web-tarjas-2026"

app = Flask(__name__)
app.config["SECRET_KEY"] = SECRET_KEY


# =========================
# Helpers numéricos
# =========================
def _safe_float(v, default=0.0):
    try:
        if v is None:
            return float(default)
        if isinstance(v, (int, float)):
            return float(v)
        s = str(v).strip()
        if not s:
            return float(default)
        s = s.replace("\u00A0", " ").strip()
        s = s.replace(" ", "")
        if "," in s:
            if "." in s:
                s = s.replace(".", "")
            s = s.replace(",", ".")
        return float(s)
    except Exception:
        return float(default)


def _fmt_cl_num(x, decimals=2):
    try:
        n = 0.0 if x is None else float(x)
    except Exception:
        return str(x)
    s = f"{n:,.{decimals}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_cl_money(x):
    return _fmt_cl_num(x, decimals=0)


def fmt_cl_qty(x):
    return _fmt_cl_num(x, decimals=2)


def fmt_cl_rate(x):
    return _fmt_cl_num(x, decimals=6)


# =========================
# Dependencias opcionales
# =========================
try:
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except Exception:
    HAS_OPENPYXL = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    from reportlab.lib.units import mm
    HAS_REPORTLAB = True
except Exception:
    HAS_REPORTLAB = False


# =========================
# RUT
# =========================
def limpiar_rut(rut: str) -> str:
    rut = (rut or "").strip().upper()
    rut = rut.replace(".", "").replace(" ", "")
    return rut


def rut_valido(rut: str) -> bool:
    rut = limpiar_rut(rut)
    m = re.match(r"^(\d{7,8})-([0-9K])$", rut)
    if not m:
        return False

    cuerpo = m.group(1)
    dv = m.group(2)

    suma = 0
    multiplo = 2
    for c in reversed(cuerpo):
        suma += int(c) * multiplo
        multiplo += 1
        if multiplo > 7:
            multiplo = 2

    resto = 11 - (suma % 11)
    dv_calc = "0" if resto == 11 else "K" if resto == 10 else str(resto)
    return dv == dv_calc


# =========================
# DB helpers
# =========================
@contextmanager
def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA foreign_keys = ON;")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def _table_exists(conn, name: str) -> bool:
    r = conn.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (name,)).fetchone()
    return r is not None


def _get_columns(conn, table: str):
    return [r[1] for r in conn.execute(f"PRAGMA table_info({table});").fetchall()]


def init_db():
    conn = sqlite3.connect(DB_PATH)
    try:
        conn.execute("PRAGMA foreign_keys = ON;")

        conn.execute("""
            CREATE TABLE IF NOT EXISTS empresas(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT NOT NULL,
                rut TEXT DEFAULT '',
                giro TEXT DEFAULT '',
                direccion TEXT DEFAULT '',
                comuna TEXT DEFAULT '',
                correo TEXT DEFAULT '',
                telefono TEXT DEFAULT ''
            );
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS contratistas(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                rut TEXT NOT NULL UNIQUE,
                razon_social TEXT NOT NULL,
                giro TEXT DEFAULT '',
                direccion TEXT DEFAULT '',
                comuna TEXT DEFAULT '',
                correo TEXT DEFAULT '',
                telefono TEXT DEFAULT ''
            );
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS trabajadores(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                rut TEXT NOT NULL UNIQUE,
                nombre TEXT NOT NULL,
                apellido TEXT DEFAULT '',
                cargo TEXT DEFAULT '',
                tipo TEXT NOT NULL DEFAULT 'PLANTA',
                contratista_id INTEGER,
                valor_planta REAL,
                FOREIGN KEY (contratista_id) REFERENCES contratistas(id)
            );
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS centros_costo(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT DEFAULT '',
                nombre TEXT NOT NULL,
                hectareas REAL DEFAULT 0
            );
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS labores(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT DEFAULT '',
                nombre TEXT NOT NULL
            );
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS tarjas(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fecha TEXT NOT NULL,
                centro_costo_id INTEGER NOT NULL,
                labor_id INTEGER NOT NULL,
                jornada REAL NOT NULL DEFAULT 0,
                observacion TEXT DEFAULT '',
                creado_en TEXT DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (centro_costo_id) REFERENCES centros_costo(id),
                FOREIGN KEY (labor_id) REFERENCES labores(id)
            );
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS tarja_detalle(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tarja_id INTEGER NOT NULL,
                trabajador_id INTEGER NOT NULL,
                valor REAL,
                FOREIGN KEY (tarja_id) REFERENCES tarjas(id) ON DELETE CASCADE,
                FOREIGN KEY (trabajador_id) REFERENCES trabajadores(id)
            );
        """)

        conn.execute("""
            CREATE TABLE IF NOT EXISTS ordenes_compra(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                numero TEXT NOT NULL,
                fecha_emision TEXT NOT NULL,
                fecha_despacho TEXT NOT NULL,
                aprobada_por TEXT DEFAULT '',
                forma_pago TEXT DEFAULT '',
                condicion_pago TEXT DEFAULT '',
                condiciones_comerciales TEXT DEFAULT '',
                neto REAL DEFAULT 0,
                iva REAL DEFAULT 0,
                total REAL DEFAULT 0,
                contratista_id INTEGER,
                FOREIGN KEY (contratista_id) REFERENCES contratistas(id)
            );
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS ordenes_compra_detalle(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                oc_id INTEGER NOT NULL,
                descripcion TEXT NOT NULL,
                cantidad REAL NOT NULL DEFAULT 1,
                precio_unitario REAL NOT NULL DEFAULT 0,
                total REAL NOT NULL DEFAULT 0,
                centro TEXT DEFAULT '',
                labor TEXT DEFAULT '',
                jornadas REAL DEFAULT 0,
                FOREIGN KEY (oc_id) REFERENCES ordenes_compra(id) ON DELETE CASCADE
            );
        """)

        conn.execute("""
            CREATE TABLE IF NOT EXISTS empresa_config(
                id INTEGER PRIMARY KEY,
                razon_social TEXT DEFAULT '',
                rut TEXT DEFAULT '',
                direccion TEXT DEFAULT '',
                comuna TEXT DEFAULT '',
                correo TEXT DEFAULT '',
                condicion_pago TEXT DEFAULT '',
                condiciones_comerciales TEXT DEFAULT '',
                aprobado_por TEXT DEFAULT ''
            );
        """)
        conn.execute("INSERT OR IGNORE INTO empresa_config(id) VALUES(1);")

        def ensure_col(table: str, col: str, ddl: str):
            cols = _get_columns(conn, table)
            if col not in cols:
                conn.execute(f"ALTER TABLE {table} ADD COLUMN {ddl};")

        ensure_col("trabajadores", "apellido", "apellido TEXT DEFAULT ''")
        ensure_col("trabajadores", "valor_planta", "valor_planta REAL")
        ensure_col("trabajadores", "contratista_id", "contratista_id INTEGER")
        ensure_col("trabajadores", "cargo", "cargo TEXT DEFAULT ''")
        ensure_col("tarjas", "creado_en", "creado_en TEXT DEFAULT (datetime('now','localtime'))")
        ensure_col("ordenes_compra", "forma_pago", "forma_pago TEXT DEFAULT ''")
        ensure_col("ordenes_compra", "condicion_pago", "condicion_pago TEXT DEFAULT ''")
        ensure_col("ordenes_compra", "condiciones_comerciales", "condiciones_comerciales TEXT DEFAULT ''")
        ensure_col("ordenes_compra", "contratista_id", "contratista_id INTEGER")
        ensure_col("ordenes_compra", "neto", "neto REAL DEFAULT 0")
        ensure_col("ordenes_compra", "iva", "iva REAL DEFAULT 0")
        ensure_col("ordenes_compra", "total", "total REAL DEFAULT 0")

        conn.commit()
    finally:
        conn.close()


# =========================
# Fechas / mes
# =========================
def month_start_end(year: int, month: int):
    start = f"{year:04d}-{month:02d}-01"
    if month == 12:
        end = f"{year+1:04d}-01-01"
    else:
        end = f"{year:04d}-{month+1:02d}-01"
    return start, end


# =========================
# Empresa config
# =========================
def get_empresa_config():
    with get_conn() as conn:
        return conn.execute(
            """
            SELECT razon_social, rut, direccion, comuna, correo, condicion_pago, condiciones_comerciales, aprobado_por
            FROM empresa_config WHERE id=1
            """
        ).fetchone()


def save_empresa_config(razon_social, rut, direccion, comuna, correo, condicion_pago, condiciones_comerciales, aprobado_por):
    with get_conn() as conn:
        conn.execute(
            """
            UPDATE empresa_config
            SET razon_social=?, rut=?, direccion=?, comuna=?, correo=?,
                condicion_pago=?, condiciones_comerciales=?, aprobado_por=?
            WHERE id=1
            """,
            (
                (razon_social or "").strip(),
                limpiar_rut(rut),
                (direccion or "").strip(),
                (comuna or "").strip(),
                (correo or "").strip(),
                (condicion_pago or "").strip(),
                (condiciones_comerciales or "").strip(),
                (aprobado_por or "").strip(),
            ),
        )


# =========================
# Contratistas
# =========================
def add_contratista(rut, razon_social, giro="", direccion="", comuna="", correo="", telefono=""):
    rut = limpiar_rut(rut)
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO contratistas(rut, razon_social, giro, direccion, comuna, correo, telefono)
            VALUES(?,?,?,?,?,?,?)
            """,
            (rut, razon_social.strip(), giro.strip(), direccion.strip(), comuna.strip(), correo.strip(), telefono.strip()),
        )


def list_contratistas():
    with get_conn() as conn:
        return conn.execute(
            """
            SELECT id, rut, razon_social, giro, direccion, comuna, correo, telefono
            FROM contratistas ORDER BY razon_social
            """
        ).fetchall()


def get_contratista(cid: int):
    with get_conn() as conn:
        return conn.execute(
            """
            SELECT id, rut, razon_social, giro, direccion, comuna, correo, telefono
            FROM contratistas WHERE id=?
            """,
            (cid,),
        ).fetchone()


def update_contratista(cid, rut, razon_social, giro="", direccion="", comuna="", correo="", telefono=""):
    rut = limpiar_rut(rut)
    with get_conn() as conn:
        conn.execute(
            """
            UPDATE contratistas
            SET rut=?, razon_social=?, giro=?, direccion=?, comuna=?, correo=?, telefono=?
            WHERE id=?
            """,
            (rut, razon_social.strip(), giro.strip(), direccion.strip(), comuna.strip(), correo.strip(), telefono.strip(), cid),
        )


def delete_contratista(cid):
    with get_conn() as conn:
        conn.execute("DELETE FROM contratistas WHERE id=?", (cid,))


# =========================
# Trabajadores
# =========================
def add_trabajador(rut: str, nombre: str, apellido: str, tipo: str, cargo: str, contratista_id):
    rut = limpiar_rut(rut)
    with get_conn() as conn:
        conn.execute(
            "INSERT INTO trabajadores(rut, nombre, apellido, tipo, cargo, contratista_id) VALUES(?,?,?,?,?,?)",
            (rut, nombre.strip(), (apellido or "").strip(), tipo, (cargo or "").strip(), contratista_id),
        )


def list_trabajadores():
    with get_conn() as conn:
        return conn.execute(
            """
            SELECT id, rut, nombre, apellido, tipo, cargo, contratista_id, valor_planta
            FROM trabajadores ORDER BY nombre, apellido
            """
        ).fetchall()


def get_trabajador(trabajador_id: int):
    with get_conn() as conn:
        return conn.execute(
            """
            SELECT id, rut, nombre, apellido, tipo, cargo, contratista_id, valor_planta
            FROM trabajadores WHERE id=?
            """,
            (trabajador_id,),
        ).fetchone()


def update_trabajador(trabajador_id: int, rut: str, nombre: str, apellido: str, tipo: str, cargo: str, contratista_id):
    rut = limpiar_rut(rut)
    with get_conn() as conn:
        conn.execute(
            """
            UPDATE trabajadores
            SET rut=?, nombre=?, apellido=?, tipo=?, cargo=?, contratista_id=?
            WHERE id=?
            """,
            (rut, nombre.strip(), (apellido or "").strip(), tipo, (cargo or "").strip(), contratista_id, trabajador_id),
        )


def delete_trabajador(trabajador_id: int):
    with get_conn() as conn:
        conn.execute("DELETE FROM trabajadores WHERE id=?", (trabajador_id,))


def set_valor_planta(trabajador_id: int, valor):
    with get_conn() as conn:
        conn.execute("UPDATE trabajadores SET valor_planta=? WHERE id=?", (valor, trabajador_id))


# =========================
# Centros / labores
# =========================
def add_centro_costo(codigo: str, nombre: str, hectareas: float):
    with get_conn() as conn:
        conn.execute("INSERT INTO centros_costo(codigo, nombre, hectareas) VALUES(?,?,?)", ((codigo or "").strip(), (nombre or "").strip(), hectareas))


def list_centros_costo():
    with get_conn() as conn:
        return conn.execute("SELECT id, codigo, nombre, hectareas FROM centros_costo ORDER BY nombre").fetchall()


def get_centro_costo(cc_id: int):
    with get_conn() as conn:
        return conn.execute("SELECT id, codigo, nombre, hectareas FROM centros_costo WHERE id=?", (cc_id,)).fetchone()


def update_centro_costo(cc_id: int, codigo: str, nombre: str, hectareas: float):
    with get_conn() as conn:
        conn.execute("UPDATE centros_costo SET codigo=?, nombre=?, hectareas=? WHERE id=?", ((codigo or "").strip(), (nombre or "").strip(), hectareas, cc_id))


def delete_centro_costo(cc_id: int):
    with get_conn() as conn:
        conn.execute("DELETE FROM centros_costo WHERE id=?", (cc_id,))


def add_labor(codigo: str, nombre: str):
    with get_conn() as conn:
        conn.execute("INSERT INTO labores(codigo, nombre) VALUES(?,?)", ((codigo or "").strip(), (nombre or "").strip()))


def list_labores():
    with get_conn() as conn:
        return conn.execute("SELECT id, codigo, nombre FROM labores ORDER BY nombre").fetchall()


def get_labor(labor_id: int):
    with get_conn() as conn:
        return conn.execute("SELECT id, codigo, nombre FROM labores WHERE id=?", (labor_id,)).fetchone()


def update_labor(labor_id: int, codigo: str, nombre: str):
    with get_conn() as conn:
        conn.execute("UPDATE labores SET codigo=?, nombre=? WHERE id=?", ((codigo or "").strip(), (nombre or "").strip(), labor_id))


def delete_labor(labor_id: int):
    with get_conn() as conn:
        conn.execute("DELETE FROM labores WHERE id=?", (labor_id,))


# =========================
# Tarjas
# =========================
def crear_tarja(fecha: str, centro_costo_id: int, labor_id: int, jornada: float, observacion: str, detalles: list[dict[str, Any]]):
    with get_conn() as conn:
        cur = conn.execute(
            """
            INSERT INTO tarjas(fecha, centro_costo_id, labor_id, jornada, observacion)
            VALUES(?,?,?,?,?)
            """,
            (fecha, centro_costo_id, labor_id, float(jornada), observacion or ""),
        )
        tarja_id = cur.lastrowid
        for d in detalles:
            conn.execute(
                "INSERT INTO tarja_detalle(tarja_id, trabajador_id, valor) VALUES(?,?,?)",
                (tarja_id, int(d["trabajador_id"]), d.get("valor", None)),
            )
        return tarja_id


def get_tarja(tarja_id: int):
    with get_conn() as conn:
        return conn.execute(
            "SELECT id, fecha, centro_costo_id, labor_id, jornada, observacion FROM tarjas WHERE id=?",
            (tarja_id,),
        ).fetchone()


def leer_tarja_detalle(tarja_id: int):
    with get_conn() as conn:
        return conn.execute(
            """
            SELECT tr.id, tr.rut, tr.nombre, tr.apellido, tr.tipo, tr.cargo, tr.contratista_id, td.valor
            FROM tarja_detalle td
            JOIN trabajadores tr ON tr.id = td.trabajador_id
            WHERE td.tarja_id=?
            ORDER BY tr.nombre, tr.apellido
            """,
            (tarja_id,),
        ).fetchall()


def update_tarja(tarja_id: int, fecha: str, centro_costo_id: int, labor_id: int, jornada: float, observacion: str, detalles: list[dict[str, Any]]):
    with get_conn() as conn:
        conn.execute(
            """
            UPDATE tarjas
            SET fecha=?, centro_costo_id=?, labor_id=?, jornada=?, observacion=?
            WHERE id=?
            """,
            (fecha, centro_costo_id, labor_id, float(jornada), observacion or "", tarja_id),
        )
        conn.execute("DELETE FROM tarja_detalle WHERE tarja_id=?", (tarja_id,))
        for d in detalles:
            conn.execute(
                "INSERT INTO tarja_detalle(tarja_id, trabajador_id, valor) VALUES(?,?,?)",
                (tarja_id, int(d["trabajador_id"]), d.get("valor", None)),
            )


def borrar_tarja(tarja_id: int):
    with get_conn() as conn:
        conn.execute("DELETE FROM tarjas WHERE id=?", (tarja_id,))


def listar_tarjas_resumen(year=None, month=None):
    with get_conn() as conn:
        if year and month:
            start, end = month_start_end(year, month)
            return conn.execute(
                """
                SELECT t.id, t.fecha, cc.nombre, l.nombre, t.jornada, t.observacion, t.creado_en
                FROM tarjas t
                JOIN centros_costo cc ON cc.id = t.centro_costo_id
                JOIN labores l ON l.id = t.labor_id
                WHERE t.fecha >= ? AND t.fecha < ?
                ORDER BY t.fecha DESC, t.id DESC
                """,
                (start, end),
            ).fetchall()
        return conn.execute(
            """
            SELECT t.id, t.fecha, cc.nombre, l.nombre, t.jornada, t.observacion, t.creado_en
            FROM tarjas t
            JOIN centros_costo cc ON cc.id = t.centro_costo_id
            JOIN labores l ON l.id = t.labor_id
            ORDER BY t.fecha DESC, t.id DESC
            """
        ).fetchall()


def delete_tarjas_mes(year: int, month: int):
    start, end = month_start_end(year, month)
    with get_conn() as conn:
        conn.execute("DELETE FROM tarjas WHERE fecha >= ? AND fecha < ?", (start, end))


# =========================
# Costos / OC
# =========================
def costos_planta_resumen(year: int, month: int):
    start, end = month_start_end(year, month)
    with get_conn() as conn:
        return conn.execute(
            """
            SELECT
                tr.id,
                tr.nombre,
                tr.apellido,
                tr.cargo,
                COALESCE(SUM(CASE WHEN t.fecha >= ? AND t.fecha < ? THEN t.jornada ELSE 0 END), 0) AS jornadas,
                tr.valor_planta
            FROM trabajadores tr
            LEFT JOIN tarja_detalle td ON td.trabajador_id = tr.id
            LEFT JOIN tarjas t ON t.id = td.tarja_id
            WHERE tr.tipo='PLANTA'
            GROUP BY tr.id
            ORDER BY tr.nombre, tr.apellido
            """,
            (start, end),
        ).fetchall()


def costos_contratistas_por_labor(year: int, month: int, contratista_id: int):
    start, end = month_start_end(year, month)
    with get_conn() as conn:
        return conn.execute(
            """
            SELECT
                COALESCE(cc.nombre,'') AS centro,
                COALESCE(l.nombre,'') AS labor,
                COALESCE(SUM(t.jornada), 0) AS jornadas,
                COALESCE(SUM(COALESCE(td.valor,0)), 0) AS total
            FROM tarjas t
            JOIN tarja_detalle td ON td.tarja_id = t.id
            JOIN trabajadores tr ON tr.id = td.trabajador_id
            JOIN centros_costo cc ON cc.id = t.centro_costo_id
            JOIN labores l ON l.id = t.labor_id
            WHERE t.fecha >= ? AND t.fecha < ?
              AND tr.tipo='CONTRATISTA'
              AND tr.contratista_id = ?
            GROUP BY cc.id, l.id
            ORDER BY cc.nombre, l.nombre
            """,
            (start, end, contratista_id),
        ).fetchall()


def get_next_oc_numero():
    with get_conn() as conn:
        r = conn.execute("SELECT COALESCE(MAX(CAST(numero AS INTEGER)), 0) + 1 FROM ordenes_compra").fetchone()
        return int(r[0] or 1)


def crear_oc_en_bd(numero: str, fecha_emision: str, fecha_despacho: str, aprobada_por: str, contratista_id: int, forma_pago: str = "", condicion_pago: str = "", condiciones_comerciales: str = "", detalle_rows=None) -> int:
    detalle_rows = detalle_rows or []
    norm_rows = []
    for r in detalle_rows:
        if isinstance(r, dict):
            centro = str(r.get("centro", "") or "")
            labor = str(r.get("labor", "") or "")
            jornadas = _safe_float(r.get("jornadas", 0.0), 0.0)
            total = _safe_float(r.get("total", 0.0), 0.0)
        else:
            rr = list(r) if isinstance(r, (list, tuple)) else [r]
            centro = str(rr[0]) if len(rr) > 0 else ""
            labor = str(rr[1]) if len(rr) > 1 else ""
            jornadas = _safe_float(rr[2] if len(rr) > 2 else 0.0, 0.0)
            total = _safe_float(rr[3] if len(rr) > 3 else 0.0, 0.0)
        norm_rows.append((centro, labor, float(jornadas), float(total)))

    neto = sum(t for (_c, _l, _j, t) in norm_rows)
    iva = round(neto * 0.19)
    total_oc = neto + iva

    with get_conn() as conn:
        cur = conn.execute(
            """
            INSERT INTO ordenes_compra(numero, fecha_emision, fecha_despacho, aprobada_por, forma_pago, condicion_pago, condiciones_comerciales, neto, iva, total, contratista_id)
            VALUES(?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                str(numero).strip(),
                fecha_emision.strip(),
                fecha_despacho.strip(),
                (aprobada_por or "").strip(),
                (forma_pago or "").strip(),
                (condicion_pago or "").strip(),
                (condiciones_comerciales or "").strip(),
                float(neto),
                float(iva),
                float(total_oc),
                int(contratista_id),
            ),
        )
        oc_id = int(cur.lastrowid)
        for centro, labor, jornadas, total_row in norm_rows:
            descripcion = f"{centro} - {labor}".strip(" -")
            pu = (float(total_row) / float(jornadas)) if float(jornadas) > 0 else 0.0
            conn.execute(
                """
                INSERT INTO ordenes_compra_detalle(oc_id, descripcion, cantidad, precio_unitario, total, centro, labor, jornadas)
                VALUES(?,?,?,?,?,?,?,?)
                """,
                (oc_id, descripcion, float(jornadas), float(pu), float(total_row), centro, labor, float(jornadas)),
            )
        return oc_id


def export_oc_excel_desde_bd(oc_id: int, output_stream: io.BytesIO):
    if not HAS_OPENPYXL:
        raise RuntimeError("Falta openpyxl. Instala con: pip install openpyxl")

    emp = get_empresa_config() or ("", "", "", "", "", "", "", "")
    emp_razon, emp_rut, emp_dir, emp_comuna, emp_correo, _emp_pago, _emp_cond, _emp_apr = emp

    with get_conn() as conn:
        row = conn.execute(
            """
            SELECT id, numero, fecha_emision, fecha_despacho, aprobada_por, contratista_id, neto, iva, total, forma_pago, condicion_pago, condiciones_comerciales
            FROM ordenes_compra WHERE id=?
            """,
            (oc_id,),
        ).fetchone()
        if not row:
            raise RuntimeError("OC no encontrada.")
        numero, f_emis, f_desp, aprobada_por = row[1], row[2], row[3], row[4]
        ct_id, neto, iva, total = row[5], row[6], row[7], row[8]
        forma_pago, condicion_pago, condiciones_comerciales = row[9] or "", row[10] or "", row[11] or ""
        contr = get_contratista(ct_id) if ct_id else None
        det = conn.execute("SELECT centro, labor, jornadas, total FROM ordenes_compra_detalle WHERE oc_id=?", (oc_id,)).fetchall()

    wb = Workbook()
    ws = wb.active
    ws.title = "OC"
    r = 1
    ws.cell(r, 1).value = "ORDEN DE COMPRA"
    r += 2
    data = [
        ("Empresa", emp_razon),
        ("RUT", emp_rut),
        ("Dirección", emp_dir),
        ("Comuna", emp_comuna),
        ("N° OC", numero),
        ("Fecha emisión", f_emis),
        ("Fecha despacho", f_desp),
        ("Aprobada por", aprobada_por),
        ("Contratista", contr[2] if contr else ""),
        ("RUT contratista", contr[1] if contr else ""),
        ("Forma de pago", forma_pago),
        ("Condición de pago", condicion_pago),
        ("Condiciones comerciales", condiciones_comerciales),
    ]
    for k, v in data:
        ws.cell(r, 1).value = k
        ws.cell(r, 2).value = v
        r += 1
    r += 1
    ws.cell(r, 1).value = "Centro"
    ws.cell(r, 2).value = "Labor"
    ws.cell(r, 3).value = "Jornadas"
    ws.cell(r, 4).value = "Total"
    r += 1
    for centro, labor, jornadas, total_row in det:
        ws.cell(r, 1).value = centro
        ws.cell(r, 2).value = labor
        ws.cell(r, 3).value = float(jornadas or 0)
        ws.cell(r, 4).value = float(total_row or 0)
        r += 1
    r += 1
    ws.cell(r, 3).value = "Neto"
    ws.cell(r, 4).value = float(neto or 0)
    r += 1
    ws.cell(r, 3).value = "IVA"
    ws.cell(r, 4).value = float(iva or 0)
    r += 1
    ws.cell(r, 3).value = "Total"
    ws.cell(r, 4).value = float(total or 0)
    for col in range(1, 5):
        ws.column_dimensions[get_column_letter(col)].width = 22
    wb.save(output_stream)
    output_stream.seek(0)


def _render_oc_pdf_reportlab(output_stream: io.BytesIO, emp, oc_row, contr, detalle_rows):
    c = canvas.Canvas(output_stream, pagesize=A4)
    w, h = A4
    x = 18 * mm
    y = h - 18 * mm
    emp_razon, emp_rut, emp_dir, emp_comuna, emp_correo, _pago, _cond, _apr = emp
    numero, fecha_emision, fecha_despacho, aprobada_por = oc_row[1], oc_row[2], oc_row[3], oc_row[4]
    neto, iva, total, forma_pago, condicion_pago, condiciones_comerciales = oc_row[6], oc_row[7], oc_row[8], oc_row[9] or "", oc_row[10] or "", oc_row[11] or ""

    c.setFont("Helvetica-Bold", 14)
    c.drawString(x, y, "ORDEN DE COMPRA")
    c.setFont("Helvetica", 10)
    c.drawRightString(w - x, y, f"N° {numero}")
    y -= 10 * mm

    c.setFont("Helvetica-Bold", 10)
    c.drawString(x, y, "Empresa")
    c.setFont("Helvetica", 10)
    c.drawString(x + 30 * mm, y, emp_razon or "")
    y -= 5 * mm
    c.drawString(x, y, f"RUT: {emp_rut or ''}")
    y -= 5 * mm
    c.drawString(x, y, f"Dirección: {emp_dir or ''}, {emp_comuna or ''}")
    y -= 5 * mm
    c.drawString(x, y, f"Correo: {emp_correo or ''}")
    y -= 8 * mm

    c.setFont("Helvetica-Bold", 10)
    c.drawString(x, y, "Datos OC")
    c.setFont("Helvetica", 10)
    y -= 5 * mm
    c.drawString(x, y, f"Fecha emisión: {fecha_emision}")
    c.drawString(x + 70 * mm, y, f"Fecha despacho: {fecha_despacho}")
    y -= 5 * mm
    c.drawString(x, y, f"Aprobada por: {aprobada_por}")
    y -= 8 * mm

    c.setFont("Helvetica-Bold", 10)
    c.drawString(x, y, "Contratista")
    c.setFont("Helvetica", 10)
    y -= 5 * mm
    c.drawString(x, y, f"{(contr[2] if contr else '')}  RUT: {(contr[1] if contr else '')}")
    y -= 8 * mm

    c.drawString(x, y, f"Forma de pago: {forma_pago}")
    y -= 5 * mm
    c.drawString(x, y, f"Condición de pago: {condicion_pago}")
    y -= 5 * mm
    c.drawString(x, y, f"Condiciones comerciales: {condiciones_comerciales}")
    y -= 8 * mm

    c.setFont("Helvetica-Bold", 9)
    c.drawString(x, y, "Centro")
    c.drawString(x + 55 * mm, y, "Labor")
    c.drawRightString(w - x - 45 * mm, y, "Jornadas")
    c.drawRightString(w - x, y, "Total")
    y -= 4 * mm
    c.line(x, y, w - x, y)
    y -= 4 * mm
    c.setFont("Helvetica", 9)

    for centro, labor, jornadas, total_row in detalle_rows:
        if y < 35 * mm:
            c.showPage()
            y = h - 18 * mm
            c.setFont("Helvetica", 9)
        c.drawString(x, y, str(centro or "")[:30])
        c.drawString(x + 55 * mm, y, str(labor or "")[:55])
        c.drawRightString(w - x - 45 * mm, y, fmt_cl_qty(jornadas))
        c.drawRightString(w - x, y, fmt_cl_money(total_row))
        y -= 5 * mm

    y -= 4 * mm
    c.line(x, y, w - x, y)
    y -= 6 * mm
    c.setFont("Helvetica-Bold", 10)
    c.drawRightString(w - x - 45 * mm, y, "Neto")
    c.drawRightString(w - x, y, fmt_cl_money(neto))
    y -= 5 * mm
    c.drawRightString(w - x - 45 * mm, y, "IVA")
    c.drawRightString(w - x, y, fmt_cl_money(iva))
    y -= 5 * mm
    c.drawRightString(w - x - 45 * mm, y, "Total")
    c.drawRightString(w - x, y, fmt_cl_money(total))
    c.save()
    output_stream.seek(0)


def export_oc_pdf_desde_bd(oc_id: int, output_stream: io.BytesIO):
    if not HAS_REPORTLAB:
        raise RuntimeError("Falta reportlab. Instala con: pip install reportlab")
    emp = get_empresa_config() or ("", "", "", "", "", "", "", "")
    with get_conn() as conn:
        oc_row = conn.execute(
            """
            SELECT id, numero, fecha_emision, fecha_despacho, aprobada_por, contratista_id, neto, iva, total, forma_pago, condicion_pago, condiciones_comerciales
            FROM ordenes_compra WHERE id=?
            """,
            (oc_id,),
        ).fetchone()
        if not oc_row:
            raise RuntimeError("OC no encontrada.")
        contr = get_contratista(oc_row[5]) if oc_row[5] else None
        det = conn.execute("SELECT centro, labor, jornadas, total FROM ordenes_compra_detalle WHERE oc_id=?", (oc_id,)).fetchall()
    _render_oc_pdf_reportlab(output_stream, emp, oc_row, contr, det)


# =========================
# Helpers web
# =========================
def parse_int(v, default=None):
    try:
        return int(v)
    except Exception:
        return default


def page(title: str, content: str, **ctx):
    base = """
    <!doctype html>
    <html lang="es">
    <head>
      <meta charset="utf-8">
      <meta name="viewport" content="width=device-width, initial-scale=1">
      <title>{{ title }}</title>
      <style>
        :root{--bg:#eef3f8;--panel:#fff;--accent:#2e6fbd;--accent2:#1f4e79;--text:#1f2937;--muted:#6b7280;--soft:#dce8f8;--line:#d7dee8;--ok:#edf7ed;--warn:#fff4d6;}
        *{box-sizing:border-box} body{margin:0;font-family:Segoe UI,Arial,sans-serif;background:var(--bg);color:var(--text)}
        a{color:var(--accent2);text-decoration:none} a:hover{text-decoration:underline}
        .wrap{max-width:1380px;margin:0 auto;padding:18px}
        .top{display:flex;gap:16px;justify-content:space-between;align-items:center;margin-bottom:16px}
        .brand{font-size:28px;font-weight:700;color:var(--accent2)}
        .sub{color:var(--muted)}
        .nav{display:flex;flex-wrap:wrap;gap:8px;margin:14px 0 18px}
        .nav a{background:#fff;border:1px solid var(--line);padding:10px 14px;border-radius:10px}
        .nav a.active{background:var(--accent);color:#fff;border-color:var(--accent)}
        .card{background:var(--panel);border:1px solid var(--line);border-radius:16px;padding:18px;margin-bottom:16px;box-shadow:0 1px 2px rgba(0,0,0,.03)}
        h1,h2,h3{margin:0 0 12px} .grid{display:grid;gap:12px} .g2{grid-template-columns:repeat(2,minmax(0,1fr))} .g3{grid-template-columns:repeat(3,minmax(0,1fr))} .g4{grid-template-columns:repeat(4,minmax(0,1fr))}
        label{display:block;font-size:13px;font-weight:600;margin-bottom:5px}
        input,select,textarea{width:100%;padding:10px 12px;border:1px solid #c8d2df;border-radius:10px;background:#fff;font:inherit}
        textarea{min-height:80px;resize:vertical}
        .btns{display:flex;flex-wrap:wrap;gap:8px;margin-top:12px}
        button,.btn{display:inline-block;background:var(--accent);color:#fff;border:none;border-radius:10px;padding:10px 14px;font:inherit;cursor:pointer}
        .btn.soft{background:var(--soft);color:var(--accent2)} .btn.gray{background:#6b7280} .btn.red{background:#b42318} .btn.green{background:#027a48}
        table{width:100%;border-collapse:collapse;font-size:14px;background:#fff} th,td{border-bottom:1px solid #e6ecf2;padding:10px 8px;text-align:left;vertical-align:top} th{background:#f8fbff;color:var(--accent2);position:sticky;top:0}
        .flash{padding:12px 14px;border-radius:12px;margin-bottom:10px} .flash.ok{background:var(--ok);border:1px solid #b7dfb9} .flash.warn{background:var(--warn);border:1px solid #f2d27b}
        .muted{color:var(--muted)} .pill{display:inline-block;background:#eef4ff;border:1px solid #d6e8ff;color:var(--accent2);padding:3px 8px;border-radius:999px;font-size:12px}
        .two-col{display:grid;grid-template-columns:1.2fr .8fr;gap:16px} .toolbar{display:flex;gap:8px;flex-wrap:wrap;align-items:end}
        .center{display:flex;align-items:center;justify-content:center;text-align:center;min-height:48vh}
        @media(max-width:980px){.g2,.g3,.g4,.two-col{grid-template-columns:1fr}.top{flex-direction:column;align-items:flex-start}}
      </style>
    </head>
    <body>
      <div class="wrap">
        <div class="top">
          <div>
            <div class="brand">GESCONTABLE WEB</div>
            <div class="sub">Mano de Obra, Tarjas y Órdenes de Compra</div>
          </div>
          <div class="pill">Base web Flask + SQLite</div>
        </div>
        <div class="nav">
          {% set ep = request.endpoint %}
          <a class="{% if ep == 'home' %}active{% endif %}" href="{{ url_for('home') }}">Inicio</a>
          <a class="{% if ep == 'empresa' %}active{% endif %}" href="{{ url_for('empresa') }}">Nombre Empresa</a>
          <a class="{% if ep == 'contratistas' %}active{% endif %}" href="{{ url_for('contratistas') }}">Nombre Contratistas</a>
          <a class="{% if ep == 'trabajadores' %}active{% endif %}" href="{{ url_for('trabajadores') }}">Trabajadores</a>
          <a class="{% if ep == 'centros' %}active{% endif %}" href="{{ url_for('centros') }}">Centro de Costos</a>
          <a class="{% if ep == 'labores_view' %}active{% endif %}" href="{{ url_for('labores_view') }}">Labores</a>
          <a class="{% if ep in ['tarjas_view','tarja_edit','tarja_detalle'] %}active{% endif %}" href="{{ url_for('tarjas_view') }}">Tarjas</a>
          <a class="{% if ep == 'costos' %}active{% endif %}" href="{{ url_for('costos') }}">Costos / OC</a>
        </div>
        {% with messages = get_flashed_messages(with_categories=true) %}
          {% if messages %}
            {% for category, message in messages %}
              <div class="flash {{ 'ok' if category == 'success' else 'warn' }}">{{ message }}</div>
            {% endfor %}
          {% endif %}
        {% endwith %}
        {{ content|safe }}
      </div>
    </body>
    </html>
    """
    return render_template_string(base, title=title, content=content, **ctx)


@app.context_processor
def inject_helpers():
    return dict(fmt_cl_money=fmt_cl_money, fmt_cl_qty=fmt_cl_qty, fmt_cl_rate=fmt_cl_rate, month_name=pycal.month_name)


# =========================
# Rutas
# =========================
@app.route("/")
def home():
    content = """
    <div class="center">
      <div class="card" style="max-width:900px;width:100%">
        <h1>Bienvenido al módulo web de Mano de Obra</h1>
        <p class="muted">Aquí ya no se abre una ventana Tkinter. Ahora trabajas desde el navegador.</p>
        <div class="grid g3" style="margin-top:18px">
          <a class="btn" href="{{ url_for('empresa') }}">Nombre Empresa</a>
          <a class="btn" href="{{ url_for('contratistas') }}">Nombre Contratistas</a>
          <a class="btn" href="{{ url_for('trabajadores') }}">Trabajadores</a>
          <a class="btn" href="{{ url_for('centros') }}">Centro de Costos</a>
          <a class="btn" href="{{ url_for('labores_view') }}">Labores</a>
          <a class="btn" href="{{ url_for('tarjas_view') }}">Tarjas</a>
          <a class="btn" href="{{ url_for('costos') }}">Costos / OC</a>
        </div>
      </div>
    </div>
    """
    return page("GESCONTABLE WEB", content)


@app.route("/empresa", methods=["GET", "POST"])
def empresa():
    if request.method == "POST":
        rut = limpiar_rut(request.form.get("rut", ""))
        if rut and not rut_valido(rut):
            flash("El RUT de la empresa no es válido.", "error")
            return redirect(url_for("empresa"))
        save_empresa_config(
            request.form.get("razon_social", ""),
            rut,
            request.form.get("direccion", ""),
            request.form.get("comuna", ""),
            request.form.get("correo", ""),
            request.form.get("condicion_pago", ""),
            request.form.get("condiciones_comerciales", ""),
            request.form.get("aprobado_por", ""),
        )
        flash("Datos de empresa guardados.", "success")
        return redirect(url_for("empresa"))

    row = get_empresa_config() or ("", "", "", "", "", "", "", "")
    content = """
    <div class="card">
      <h2>Datos de tu empresa</h2>
      <form method="post" class="grid g2">
        <div><label>Razón social</label><input name="razon_social" value="{{ r[0] }}"></div>
        <div><label>RUT</label><input name="rut" value="{{ r[1] }}"></div>
        <div><label>Dirección</label><input name="direccion" value="{{ r[2] }}"></div>
        <div><label>Comuna</label><input name="comuna" value="{{ r[3] }}"></div>
        <div><label>Correo</label><input name="correo" value="{{ r[4] }}"></div>
        <div><label>Condición de pago</label><input name="condicion_pago" value="{{ r[5] }}"></div>
        <div class="g2" style="grid-column:1/-1"><div><label>Condiciones comerciales</label><textarea name="condiciones_comerciales">{{ r[6] }}</textarea></div><div><label>Aprobado por</label><input name="aprobado_por" value="{{ r[7] }}"></div></div>
        <div class="btns" style="grid-column:1/-1"><button type="submit">Guardar</button></div>
      </form>
    </div>
    """
    return page("Empresa", content, r=row)


@app.route("/contratistas", methods=["GET", "POST"])
def contratistas():
    edit_id = parse_int(request.args.get("edit"))
    actual = get_contratista(edit_id) if edit_id else None

    if request.method == "POST":
        action = request.form.get("action")
        cid = parse_int(request.form.get("id"))
        rut = limpiar_rut(request.form.get("rut", ""))
        razon = (request.form.get("razon_social", "") or "").strip()
        giro = request.form.get("giro", "")
        direccion = request.form.get("direccion", "")
        comuna = request.form.get("comuna", "")
        correo = request.form.get("correo", "")
        telefono = request.form.get("telefono", "")
        try:
            if action in ("add", "update"):
                if not rut or not razon:
                    raise ValueError("Completa RUT y Razón Social.")
                if not rut_valido(rut):
                    raise ValueError("El RUT del contratista no es válido.")
                if action == "add":
                    add_contratista(rut, razon, giro, direccion, comuna, correo, telefono)
                    flash("Contratista agregado.", "success")
                else:
                    update_contratista(cid, rut, razon, giro, direccion, comuna, correo, telefono)
                    flash("Contratista actualizado.", "success")
            elif action == "delete":
                delete_contratista(cid)
                flash("Contratista eliminado.", "success")
        except sqlite3.IntegrityError:
            flash("No se pudo guardar: RUT duplicado o contratista en uso.", "error")
        except Exception as e:
            flash(str(e), "error")
        return redirect(url_for("contratistas"))

    rows = list_contratistas()
    content = """
    <div class="two-col">
      <div class="card">
        <h2>{{ 'Editar contratista' if actual else 'Nuevo contratista' }}</h2>
        <form method="post" class="grid g2">
          <input type="hidden" name="id" value="{{ actual[0] if actual else '' }}">
          <input type="hidden" name="action" value="{{ 'update' if actual else 'add' }}">
          <div><label>RUT</label><input name="rut" value="{{ actual[1] if actual else '' }}"></div>
          <div><label>Razón social</label><input name="razon_social" value="{{ actual[2] if actual else '' }}"></div>
          <div><label>Giro</label><input name="giro" value="{{ actual[3] if actual else '' }}"></div>
          <div><label>Dirección</label><input name="direccion" value="{{ actual[4] if actual else '' }}"></div>
          <div><label>Comuna</label><input name="comuna" value="{{ actual[5] if actual else '' }}"></div>
          <div><label>Correo</label><input name="correo" value="{{ actual[6] if actual else '' }}"></div>
          <div><label>Teléfono</label><input name="telefono" value="{{ actual[7] if actual else '' }}"></div>
          <div class="btns" style="grid-column:1/-1">
            <button type="submit">{{ 'Guardar cambios' if actual else 'Agregar' }}</button>
            {% if actual %}<a class="btn soft" href="{{ url_for('contratistas') }}">Cancelar</a>{% endif %}
          </div>
        </form>
      </div>
      <div class="card"><h3>Consejo</h3><p class="muted">Los contratistas se usan en trabajadores, tarjas y órdenes de compra.</p></div>
    </div>
    <div class="card">
      <h2>Listado</h2>
      <table>
        <thead><tr><th>ID</th><th>RUT</th><th>Razón social</th><th>Giro</th><th>Dirección</th><th>Comuna</th><th>Correo</th><th>Teléfono</th><th>Acciones</th></tr></thead>
        <tbody>
        {% for r in rows %}
          <tr>
            <td>{{ r[0] }}</td><td>{{ r[1] }}</td><td>{{ r[2] }}</td><td>{{ r[3] }}</td><td>{{ r[4] }}</td><td>{{ r[5] }}</td><td>{{ r[6] }}</td><td>{{ r[7] }}</td>
            <td>
              <a class="btn soft" href="{{ url_for('contratistas', edit=r[0]) }}">Editar</a>
              <form method="post" style="display:inline" onsubmit="return confirm('¿Eliminar contratista?')">
                <input type="hidden" name="action" value="delete"><input type="hidden" name="id" value="{{ r[0] }}">
                <button class="btn red" type="submit">Eliminar</button>
              </form>
            </td>
          </tr>
        {% endfor %}
        </tbody>
      </table>
    </div>
    """
    return page("Contratistas", content, rows=rows, actual=actual)


@app.route("/trabajadores", methods=["GET", "POST"])
def trabajadores():
    edit_id = parse_int(request.args.get("edit"))
    actual = get_trabajador(edit_id) if edit_id else None
    contratistas_rows = list_contratistas()

    if request.method == "POST":
        action = request.form.get("action")
        tid = parse_int(request.form.get("id"))
        rut = limpiar_rut(request.form.get("rut", ""))
        nombre = (request.form.get("nombre", "") or "").strip()
        apellido = request.form.get("apellido", "")
        tipo = request.form.get("tipo", "PLANTA")
        cargo = request.form.get("cargo", "")
        contratista_id = parse_int(request.form.get("contratista_id")) if tipo == "CONTRATISTA" else None
        try:
            if action in ("add", "update"):
                if not rut or not rut_valido(rut):
                    raise ValueError("El RUT del trabajador no es válido.")
                if not nombre:
                    raise ValueError("Completa al menos el nombre.")
                if tipo == "CONTRATISTA" and not contratista_id:
                    raise ValueError("Para tipo CONTRATISTA debes seleccionar un contratista.")
                if action == "add":
                    add_trabajador(rut, nombre, apellido, tipo, cargo, contratista_id)
                    flash("Trabajador agregado.", "success")
                else:
                    update_trabajador(tid, rut, nombre, apellido, tipo, cargo, contratista_id)
                    flash("Trabajador actualizado.", "success")
            elif action == "delete":
                delete_trabajador(tid)
                flash("Trabajador eliminado.", "success")
        except sqlite3.IntegrityError:
            flash("No se pudo guardar: RUT duplicado o trabajador en uso.", "error")
        except Exception as e:
            flash(str(e), "error")
        return redirect(url_for("trabajadores"))

    ct_map = {r[0]: r[2] for r in contratistas_rows}
    rows = list_trabajadores()
    content = """
    <div class="card">
      <h2>{{ 'Editar trabajador' if actual else 'Nuevo trabajador' }}</h2>
      <form method="post" class="grid g3">
        <input type="hidden" name="id" value="{{ actual[0] if actual else '' }}">
        <input type="hidden" name="action" value="{{ 'update' if actual else 'add' }}">
        <div><label>RUT</label><input name="rut" value="{{ actual[1] if actual else '' }}"></div>
        <div><label>Nombre</label><input name="nombre" value="{{ actual[2] if actual else '' }}"></div>
        <div><label>Apellido</label><input name="apellido" value="{{ actual[3] if actual else '' }}"></div>
        <div><label>Tipo</label>
          <select name="tipo">
            {% set tipo_actual = actual[4] if actual else 'PLANTA' %}
            <option value="PLANTA" {% if tipo_actual=='PLANTA' %}selected{% endif %}>PLANTA</option>
            <option value="CONTRATISTA" {% if tipo_actual=='CONTRATISTA' %}selected{% endif %}>CONTRATISTA</option>
          </select>
        </div>
        <div><label>Cargo</label><input name="cargo" value="{{ actual[5] if actual else '' }}"></div>
        <div><label>Contratista</label>
          <select name="contratista_id">
            <option value="">(Sin contratista)</option>
            {% for c in contratistas_rows %}
              <option value="{{ c[0] }}" {% if actual and actual[6] == c[0] %}selected{% endif %}>{{ c[2] }} ({{ c[1] }})</option>
            {% endfor %}
          </select>
        </div>
        <div class="btns" style="grid-column:1/-1">
          <button type="submit">{{ 'Guardar cambios' if actual else 'Agregar' }}</button>
          {% if actual %}<a class="btn soft" href="{{ url_for('trabajadores') }}">Cancelar</a>{% endif %}
        </div>
      </form>
    </div>
    <div class="card">
      <h2>Listado</h2>
      <table>
        <thead><tr><th>ID</th><th>RUT</th><th>Nombre</th><th>Apellido</th><th>Tipo</th><th>Cargo</th><th>Contratista</th><th>Valor planta</th><th>Acciones</th></tr></thead>
        <tbody>
        {% for r in rows %}
          <tr>
            <td>{{ r[0] }}</td><td>{{ r[1] }}</td><td>{{ r[2] }}</td><td>{{ r[3] }}</td><td>{{ r[4] }}</td><td>{{ r[5] }}</td><td>{{ ct_map.get(r[6], '') }}</td><td>{{ '' if r[7] is none else fmt_cl_money(r[7]) }}</td>
            <td>
              <a class="btn soft" href="{{ url_for('trabajadores', edit=r[0]) }}">Editar</a>
              <form method="post" style="display:inline" onsubmit="return confirm('¿Eliminar trabajador?')">
                <input type="hidden" name="action" value="delete"><input type="hidden" name="id" value="{{ r[0] }}">
                <button class="btn red" type="submit">Eliminar</button>
              </form>
            </td>
          </tr>
        {% endfor %}
        </tbody>
      </table>
    </div>
    """
    return page("Trabajadores", content, actual=actual, rows=rows, contratistas_rows=contratistas_rows, ct_map=ct_map)


@app.route("/centros", methods=["GET", "POST"])
def centros():
    edit_id = parse_int(request.args.get("edit"))
    actual = get_centro_costo(edit_id) if edit_id else None
    if request.method == "POST":
        action = request.form.get("action")
        cid = parse_int(request.form.get("id"))
        codigo = request.form.get("codigo", "")
        nombre = (request.form.get("nombre", "") or "").strip()
        hectareas = round(_safe_float(request.form.get("hectareas", "0"), 0.0), 1)
        try:
            if action in ("add", "update"):
                if not nombre:
                    raise ValueError("Escribe el nombre del centro de costo.")
                if action == "add":
                    add_centro_costo(codigo, nombre, hectareas)
                    flash("Centro de costo agregado.", "success")
                else:
                    update_centro_costo(cid, codigo, nombre, hectareas)
                    flash("Centro de costo actualizado.", "success")
            elif action == "delete":
                delete_centro_costo(cid)
                flash("Centro de costo eliminado.", "success")
        except sqlite3.IntegrityError:
            flash("No se pudo guardar o eliminar el centro de costo porque está en uso.", "error")
        except Exception as e:
            flash(str(e), "error")
        return redirect(url_for("centros"))

    rows = list_centros_costo()
    content = """
    <div class="card">
      <h2>{{ 'Editar centro de costo' if actual else 'Nuevo centro de costo' }}</h2>
      <form method="post" class="grid g3">
        <input type="hidden" name="id" value="{{ actual[0] if actual else '' }}"><input type="hidden" name="action" value="{{ 'update' if actual else 'add' }}">
        <div><label>Código</label><input name="codigo" value="{{ actual[1] if actual else '' }}"></div>
        <div><label>Nombre</label><input name="nombre" value="{{ actual[2] if actual else '' }}"></div>
        <div><label>Hectáreas</label><input name="hectareas" value="{{ actual[3] if actual else '0.0' }}"></div>
        <div class="btns" style="grid-column:1/-1"><button type="submit">{{ 'Guardar cambios' if actual else 'Agregar' }}</button>{% if actual %}<a class="btn soft" href="{{ url_for('centros') }}">Cancelar</a>{% endif %}</div>
      </form>
    </div>
    <div class="card"><h2>Listado</h2><table><thead><tr><th>ID</th><th>Código</th><th>Nombre</th><th>Hectáreas</th><th>Acciones</th></tr></thead><tbody>{% for r in rows %}<tr><td>{{ r[0] }}</td><td>{{ r[1] }}</td><td>{{ r[2] }}</td><td>{{ fmt_cl_qty(r[3]) }}</td><td><a class="btn soft" href="{{ url_for('centros', edit=r[0]) }}">Editar</a><form method="post" style="display:inline" onsubmit="return confirm('¿Eliminar centro?')"><input type="hidden" name="action" value="delete"><input type="hidden" name="id" value="{{ r[0] }}"><button class="btn red" type="submit">Eliminar</button></form></td></tr>{% endfor %}</tbody></table></div>
    """
    return page("Centro de costos", content, actual=actual, rows=rows)


@app.route("/labores", methods=["GET", "POST"])
def labores_view():
    edit_id = parse_int(request.args.get("edit"))
    actual = get_labor(edit_id) if edit_id else None
    if request.method == "POST":
        action = request.form.get("action")
        lid = parse_int(request.form.get("id"))
        codigo = request.form.get("codigo", "")
        nombre = (request.form.get("nombre", "") or "").strip()
        try:
            if action in ("add", "update"):
                if not nombre:
                    raise ValueError("Escribe el nombre de la labor.")
                if action == "add":
                    add_labor(codigo, nombre)
                    flash("Labor agregada.", "success")
                else:
                    update_labor(lid, codigo, nombre)
                    flash("Labor actualizada.", "success")
            elif action == "delete":
                delete_labor(lid)
                flash("Labor eliminada.", "success")
        except sqlite3.IntegrityError:
            flash("No se pudo guardar o eliminar la labor porque está en uso.", "error")
        except Exception as e:
            flash(str(e), "error")
        return redirect(url_for("labores_view"))

    rows = list_labores()
    content = """
    <div class="card">
      <h2>{{ 'Editar labor' if actual else 'Nueva labor' }}</h2>
      <form method="post" class="grid g2">
        <input type="hidden" name="id" value="{{ actual[0] if actual else '' }}"><input type="hidden" name="action" value="{{ 'update' if actual else 'add' }}">
        <div><label>Código</label><input name="codigo" value="{{ actual[1] if actual else '' }}"></div>
        <div><label>Nombre</label><input name="nombre" value="{{ actual[2] if actual else '' }}"></div>
        <div class="btns" style="grid-column:1/-1"><button type="submit">{{ 'Guardar cambios' if actual else 'Agregar' }}</button>{% if actual %}<a class="btn soft" href="{{ url_for('labores_view') }}">Cancelar</a>{% endif %}</div>
      </form>
    </div>
    <div class="card"><h2>Listado</h2><table><thead><tr><th>ID</th><th>Código</th><th>Nombre</th><th>Acciones</th></tr></thead><tbody>{% for r in rows %}<tr><td>{{ r[0] }}</td><td>{{ r[1] }}</td><td>{{ r[2] }}</td><td><a class="btn soft" href="{{ url_for('labores_view', edit=r[0]) }}">Editar</a><form method="post" style="display:inline" onsubmit="return confirm('¿Eliminar labor?')"><input type="hidden" name="action" value="delete"><input type="hidden" name="id" value="{{ r[0] }}"><button class="btn red" type="submit">Eliminar</button></form></td></tr>{% endfor %}</tbody></table></div>
    """
    return page("Labores", content, actual=actual, rows=rows)


def _tarja_form_data_from_request():
    fecha = (request.form.get("fecha", "") or "").strip()
    cc_id = parse_int(request.form.get("centro_costo_id"))
    lab_id = parse_int(request.form.get("labor_id"))
    jornada = _safe_float(request.form.get("jornada", "1"), 1.0)
    observacion = request.form.get("observacion", "")
    if not re.match(r"^\d{4}-\d{2}-\d{2}$", fecha):
        raise ValueError("Usa fecha con formato YYYY-MM-DD.")
    if jornada not in (1.0, 0.5):
        raise ValueError("La jornada debe ser 1 o 0.5.")
    if not cc_id or not get_centro_costo(cc_id):
        raise ValueError("Selecciona un centro de costo válido.")
    if not lab_id or not get_labor(lab_id):
        raise ValueError("Selecciona una labor válida.")

    detalles = []
    for tr in list_trabajadores():
        tid, _rut, nombre, apellido, tipo, _cargo, _contratista_id, _valor_planta = tr
        if request.form.get(f"trab_{tid}"):
            valor = None
            if tipo == "CONTRATISTA":
                vtxt = (request.form.get(f"valor_{tid}", "") or "").strip()
                if not vtxt:
                    raise ValueError(f"Debes ingresar valor para el contratista {nombre} {apellido}.".strip())
                valor = _safe_float(vtxt, None)
                if valor is None:
                    raise ValueError(f"Valor inválido para {nombre} {apellido}.".strip())
            detalles.append({"trabajador_id": tid, "valor": valor})
    if not detalles:
        raise ValueError("Selecciona uno o más trabajadores.")
    return fecha, cc_id, lab_id, jornada, observacion, detalles


@app.route("/tarjas", methods=["GET", "POST"])
def tarjas_view():
    today = date.today()
    y = parse_int(request.args.get("year"), today.year)
    m = parse_int(request.args.get("month"), today.month)
    centros_rows = list_centros_costo()
    labores_rows = list_labores()
    trabajadores_rows = list_trabajadores()
    ct_map = {c[0]: c[2] for c in list_contratistas()}

    if request.method == "POST":
        action = request.form.get("action")
        try:
            if action == "create":
                fecha, cc_id, lab_id, jornada, observacion, detalles = _tarja_form_data_from_request()
                crear_tarja(fecha, cc_id, lab_id, jornada, observacion, detalles)
                flash("Tarja creada correctamente.", "success")
            elif action == "delete_month":
                delete_tarjas_mes(parse_int(request.form.get("year")), parse_int(request.form.get("month")))
                flash("Tarjas del mes eliminadas.", "success")
        except Exception as e:
            flash(str(e), "error")
        return redirect(url_for("tarjas_view", year=y, month=m))

    rows = listar_tarjas_resumen(y, m)
    content = """
    <div class="card">
      <h2>Formulario Tarja</h2>
      <form method="post">
        <input type="hidden" name="action" value="create">
        <div class="grid g4">
          <div><label>Fecha</label><input type="date" name="fecha" value="{{ today }}"></div>
          <div><label>Centro de costo</label><select name="centro_costo_id">{% for c in centros_rows %}<option value="{{ c[0] }}">{{ c[1] ~ ' | ' if c[1] else '' }}{{ c[2] }} ({{ '%.1f'|format(c[3] or 0) }} ha)</option>{% endfor %}</select></div>
          <div><label>Labor</label><select name="labor_id">{% for l in labores_rows %}<option value="{{ l[0] }}">{{ l[1] ~ ' | ' if l[1] else '' }}{{ l[2] }}</option>{% endfor %}</select></div>
          <div><label>Jornada</label><select name="jornada"><option value="1">1</option><option value="0.5">0.5</option></select></div>
        </div>
        <div style="margin-top:12px"><label>Observación</label><input name="observacion"></div>
        <div class="card" style="margin-top:14px;background:#f8fbff">
          <h3>Trabajadores</h3>
          <table>
            <thead><tr><th>Sel.</th><th>RUT</th><th>Nombre</th><th>Tipo</th><th>Cargo</th><th>Contratista</th><th>Valor</th></tr></thead>
            <tbody>
              {% for t in trabajadores_rows %}
              <tr>
                <td><input type="checkbox" name="trab_{{ t[0] }}"></td>
                <td>{{ t[1] }}</td>
                <td>{{ t[2] }} {{ t[3] }}</td>
                <td>{{ t[4] }}</td>
                <td>{{ t[5] }}</td>
                <td>{{ ct_map.get(t[6], '') }}</td>
                <td>{% if t[4] == 'CONTRATISTA' %}<input name="valor_{{ t[0] }}" placeholder="Valor contratista">{% else %}<span class="muted">PLANTA</span>{% endif %}</td>
              </tr>
              {% endfor %}
            </tbody>
          </table>
        </div>
        <div class="btns"><button type="submit">Crear tarja</button></div>
      </form>
    </div>

    <div class="card">
      <h2>Resumen del mes</h2>
      <form method="get" class="toolbar" style="margin-bottom:12px">
        <div><label>Año</label><input type="number" name="year" value="{{ y }}"></div>
        <div><label>Mes</label><input type="number" min="1" max="12" name="month" value="{{ m }}"></div>
        <div class="btns"><button type="submit">Ver resumen del mes</button></div>
      </form>
      <form method="post" onsubmit="return confirm('¿Eliminar todas las tarjas del mes?')" style="margin-bottom:12px">
        <input type="hidden" name="action" value="delete_month"><input type="hidden" name="year" value="{{ y }}"><input type="hidden" name="month" value="{{ m }}">
        <button class="btn red" type="submit">Eliminar TARJAS del mes</button>
      </form>
      <table>
        <thead><tr><th>ID</th><th>Fecha</th><th>Centro</th><th>Labor</th><th>Jornada</th><th>Observación</th><th>Creado</th><th>Acciones</th></tr></thead>
        <tbody>
        {% for r in rows %}
          <tr>
            <td>{{ r[0] }}</td><td>{{ r[1] }}</td><td>{{ r[2] }}</td><td>{{ r[3] }}</td><td>{{ '0.5' if r[4] == 0.5 else '1' }}</td><td>{{ r[5] }}</td><td>{{ r[6] }}</td>
            <td><a class="btn soft" href="{{ url_for('tarja_detalle', tarja_id=r[0], year=y, month=m) }}">Ver detalle</a> <a class="btn soft" href="{{ url_for('tarja_edit', tarja_id=r[0], year=y, month=m) }}">Editar</a></td>
          </tr>
        {% endfor %}
        </tbody>
      </table>
    </div>
    """
    return page("Tarjas", content, rows=rows, y=y, m=m, today=str(today), centros_rows=centros_rows, labores_rows=labores_rows, trabajadores_rows=trabajadores_rows, ct_map=ct_map)


@app.route("/tarjas/<int:tarja_id>/detalle")
def tarja_detalle(tarja_id: int):
    det = leer_tarja_detalle(tarja_id)
    y = request.args.get("year")
    m = request.args.get("month")
    content = """
    <div class="card">
      <div class="btns"><a class="btn soft" href="{{ url_for('tarjas_view', year=y, month=m) }}">Volver</a></div>
      <h2>Detalle tarja {{ tarja_id }}</h2>
      <table><thead><tr><th>ID</th><th>RUT</th><th>Nombre</th><th>Apellido</th><th>Tipo</th><th>Cargo</th><th>Contratista</th><th>Valor</th></tr></thead><tbody>{% for r in det %}<tr><td>{{ r[0] }}</td><td>{{ r[1] }}</td><td>{{ r[2] }}</td><td>{{ r[3] }}</td><td>{{ r[4] }}</td><td>{{ r[5] }}</td><td>{{ r[6] or '' }}</td><td>{{ '' if r[7] is none else fmt_cl_money(r[7]) }}</td></tr>{% endfor %}</tbody></table>
    </div>
    """
    return page("Detalle Tarja", content, det=det, tarja_id=tarja_id, y=y, m=m)


@app.route("/tarjas/<int:tarja_id>/editar", methods=["GET", "POST"])
def tarja_edit(tarja_id: int):
    t = get_tarja(tarja_id)
    if not t:
        flash("Tarja no encontrada.", "error")
        return redirect(url_for("tarjas_view"))
    y = request.args.get("year")
    m = request.args.get("month")
    centros_rows = list_centros_costo()
    labores_rows = list_labores()
    trabajadores_rows = list_trabajadores()
    det_rows = leer_tarja_detalle(tarja_id)
    det_map = {r[0]: r[7] for r in det_rows}
    selected_ids = {r[0] for r in det_rows}
    ct_map = {c[0]: c[2] for c in list_contratistas()}

    if request.method == "POST":
        action = request.form.get("action")
        try:
            if action == "update":
                fecha, cc_id, lab_id, jornada, observacion, detalles = _tarja_form_data_from_request()
                update_tarja(tarja_id, fecha, cc_id, lab_id, jornada, observacion, detalles)
                flash("Tarja actualizada.", "success")
            elif action == "delete":
                borrar_tarja(tarja_id)
                flash("Tarja eliminada.", "success")
                return redirect(url_for("tarjas_view", year=y, month=m))
        except Exception as e:
            flash(str(e), "error")
        return redirect(url_for("tarja_edit", tarja_id=tarja_id, year=y, month=m))

    content = """
    <div class="card">
      <div class="btns"><a class="btn soft" href="{{ url_for('tarjas_view', year=y, month=m) }}">Volver</a></div>
      <h2>Editar tarja {{ tarja_id }}</h2>
      <form method="post">
        <input type="hidden" name="action" value="update">
        <div class="grid g4">
          <div><label>Fecha</label><input type="date" name="fecha" value="{{ t[1] }}"></div>
          <div><label>Centro de costo</label><select name="centro_costo_id">{% for c in centros_rows %}<option value="{{ c[0] }}" {% if c[0]==t[2] %}selected{% endif %}>{{ c[1] ~ ' | ' if c[1] else '' }}{{ c[2] }}</option>{% endfor %}</select></div>
          <div><label>Labor</label><select name="labor_id">{% for l in labores_rows %}<option value="{{ l[0] }}" {% if l[0]==t[3] %}selected{% endif %}>{{ l[1] ~ ' | ' if l[1] else '' }}{{ l[2] }}</option>{% endfor %}</select></div>
          <div><label>Jornada</label><select name="jornada"><option value="1" {% if t[4] != 0.5 %}selected{% endif %}>1</option><option value="0.5" {% if t[4] == 0.5 %}selected{% endif %}>0.5</option></select></div>
        </div>
        <div style="margin-top:12px"><label>Observación</label><input name="observacion" value="{{ t[5] or '' }}"></div>
        <div class="card" style="margin-top:14px;background:#f8fbff">
          <table>
            <thead><tr><th>Sel.</th><th>RUT</th><th>Nombre</th><th>Tipo</th><th>Cargo</th><th>Contratista</th><th>Valor</th></tr></thead>
            <tbody>{% for tr in trabajadores_rows %}<tr><td><input type="checkbox" name="trab_{{ tr[0] }}" {% if tr[0] in selected_ids %}checked{% endif %}></td><td>{{ tr[1] }}</td><td>{{ tr[2] }} {{ tr[3] }}</td><td>{{ tr[4] }}</td><td>{{ tr[5] }}</td><td>{{ ct_map.get(tr[6], '') }}</td><td>{% if tr[4]=='CONTRATISTA' %}<input name="valor_{{ tr[0] }}" value="{{ '' if det_map.get(tr[0]) is none else det_map.get(tr[0]) }}">{% else %}<span class="muted">PLANTA</span>{% endif %}</td></tr>{% endfor %}</tbody>
          </table>
        </div>
        <div class="btns"><button type="submit">Guardar cambios</button></div>
      </form>
      <form method="post" onsubmit="return confirm('¿Eliminar tarja?')" style="margin-top:12px"><input type="hidden" name="action" value="delete"><button class="btn red" type="submit">Eliminar tarja</button></form>
    </div>
    """
    return page("Editar Tarja", content, t=t, tarja_id=tarja_id, y=y, m=m, centros_rows=centros_rows, labores_rows=labores_rows, trabajadores_rows=trabajadores_rows, selected_ids=selected_ids, det_map=det_map, ct_map=ct_map)


@app.route("/costos", methods=["GET", "POST"])
def costos():
    today = date.today()
    y = parse_int(request.values.get("year"), today.year)
    m = parse_int(request.values.get("month"), today.month)
    contratistas_rows = list_contratistas()
    selected_ct = parse_int(request.values.get("contratista_id"), contratistas_rows[0][0] if contratistas_rows else None)

    if request.method == "POST":
        action = request.form.get("action")
        try:
            if action == "save_valor_planta":
                tid = parse_int(request.form.get("trabajador_id"))
                valor = request.form.get("valor_planta", "")
                set_valor_planta(tid, None if not valor.strip() else _safe_float(valor, None))
                flash("Valor planta guardado.", "success")
            elif action in ("oc_excel", "oc_pdf"):
                ct_id = parse_int(request.form.get("contratista_id"))
                fecha_emision = request.form.get("fecha_emision", str(today))
                fecha_despacho = request.form.get("fecha_despacho", str(today))
                aprobada_por = request.form.get("aprobada_por", "")
                detalle_rows = costos_contratistas_por_labor(y, m, ct_id)
                if not detalle_rows:
                    raise ValueError("No hay costos para ese contratista en el mes seleccionado.")
                emp = get_empresa_config() or ("", "", "", "", "", "", "", "")
                _rs, _rut, _dir, _com, _cor, emp_condicion_pago, emp_condiciones_comerciales, emp_apr = emp
                numero = get_next_oc_numero()
                oc_id = crear_oc_en_bd(
                    str(numero),
                    fecha_emision,
                    fecha_despacho,
                    aprobada_por or emp_apr,
                    ct_id,
                    "",
                    emp_condicion_pago,
                    emp_condiciones_comerciales,
                    detalle_rows,
                )
                if action == "oc_excel":
                    out = io.BytesIO()
                    export_oc_excel_desde_bd(oc_id, out)
                    return send_file(out, as_attachment=True, download_name=f"OC_{numero}_{y}_{m:02d}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                out = io.BytesIO()
                export_oc_pdf_desde_bd(oc_id, out)
                return send_file(out, as_attachment=True, download_name=f"OC_{numero}_{y}_{m:02d}.pdf", mimetype="application/pdf")
        except Exception as e:
            flash(str(e), "error")
        return redirect(url_for("costos", year=y, month=m, contratista_id=selected_ct))

    planta_rows = costos_planta_resumen(y, m)
    total_planta_general = 0.0
    planta_view = []
    for tid, nombre, apellido, cargo, jornadas, valor_planta in planta_rows:
        j = float(jornadas or 0.0)
        v_mensual = None if valor_planta is None else float(valor_planta)
        vj = (v_mensual / j) if (v_mensual is not None and j > 0) else 0.0
        total_linea = vj * j
        total_planta_general += total_linea
        planta_view.append((tid, f"{nombre} {apellido}".strip(), cargo or "", j, v_mensual, vj, total_linea))

    contratista_costos = costos_contratistas_por_labor(y, m, selected_ct) if selected_ct else []
    total_ct = sum(float(r[3] or 0) for r in contratista_costos)
    emp = get_empresa_config() or ("", "", "", "", "", "", "", "")
    content = """
    <div class="card">
      <h2>Mes de costos / OC</h2>
      <form method="get" class="toolbar">
        <div><label>Año</label><input type="number" name="year" value="{{ y }}"></div>
        <div><label>Mes</label><input type="number" min="1" max="12" name="month" value="{{ m }}"></div>
        <div><label>Contratista</label><select name="contratista_id">{% for c in contratistas_rows %}<option value="{{ c[0] }}" {% if c[0]==selected_ct %}selected{% endif %}>{{ c[2] }} ({{ c[1] }})</option>{% endfor %}</select></div>
        <div class="btns"><button type="submit">Refrescar</button></div>
      </form>
    </div>

    <div class="card">
      <h2>PLANTA</h2>
      <table>
        <thead><tr><th>Trabajador</th><th>Cargo</th><th>Jornadas</th><th>Valor mensual</th><th>Valor/jornada</th><th>Total mes</th><th>Guardar</th></tr></thead>
        <tbody>
        {% for r in planta_view %}
          <tr>
            <td>{{ r[1] }}</td><td>{{ r[2] }}</td><td>{{ fmt_cl_qty(r[3]) }}</td><td>
              <form method="post" class="toolbar"><input type="hidden" name="action" value="save_valor_planta"><input type="hidden" name="trabajador_id" value="{{ r[0] }}"><input type="hidden" name="year" value="{{ y }}"><input type="hidden" name="month" value="{{ m }}"><input type="hidden" name="contratista_id" value="{{ selected_ct or '' }}"><input name="valor_planta" value="{{ '' if r[4] is none else r[4]|int }}"></td>
            <td>{{ fmt_cl_rate(r[5]) }}</td><td>{{ fmt_cl_money(r[6]) }}</td><td><button class="btn green" type="submit">Aceptar</button></form></td>
          </tr>
        {% endfor %}
        </tbody>
      </table>
      <p><strong>TOTAL PLANTA:</strong> {{ fmt_cl_money(total_planta_general) }}</p>
    </div>

    <div class="card">
      <h2>CONTRATISTA</h2>
      <table><thead><tr><th>Centro</th><th>Labor</th><th>Jornadas</th><th>Total</th></tr></thead><tbody>{% for r in contratista_costos %}<tr><td>{{ r[0] }}</td><td>{{ r[1] }}</td><td>{{ fmt_cl_qty(r[2]) }}</td><td>{{ fmt_cl_money(r[3]) }}</td></tr>{% endfor %}</tbody></table>
      <p><strong>TOTAL CONTRATISTA:</strong> {{ fmt_cl_money(total_ct) }}</p>
    </div>

    <div class="card">
      <h2>Orden de Compra</h2>
      <form method="post" class="grid g4">
        <input type="hidden" name="year" value="{{ y }}"><input type="hidden" name="month" value="{{ m }}">
        <div><label>Contratista</label><select name="contratista_id">{% for c in contratistas_rows %}<option value="{{ c[0] }}" {% if c[0]==selected_ct %}selected{% endif %}>{{ c[2] }} ({{ c[1] }})</option>{% endfor %}</select></div>
        <div><label>Fecha emisión</label><input type="date" name="fecha_emision" value="{{ today }}"></div>
        <div><label>Fecha despacho</label><input type="date" name="fecha_despacho" value="{{ today }}"></div>
        <div><label>Aprobada por</label><input name="aprobada_por" value="{{ emp[7] or '' }}"></div>
        <div class="btns" style="grid-column:1/-1">
          <button type="submit" name="action" value="oc_excel">Generar OC + Excel</button>
          <button type="submit" name="action" value="oc_pdf">Generar OC + PDF</button>
        </div>
      </form>
    </div>
    """
    return page("Costos / OC", content, y=y, m=m, selected_ct=selected_ct, contratistas_rows=contratistas_rows, planta_view=planta_view, total_planta_general=total_planta_general, contratista_costos=contratista_costos, total_ct=total_ct, today=str(today), emp=emp)


if __name__ == "__main__":
    init_db()
    app.run(debug=True)
