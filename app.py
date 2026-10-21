import os
import re
import sqlite3
import unicodedata
from datetime import datetime
from functools import wraps
from io import BytesIO

import pandas as pd
from flask import Flask, request, render_template, redirect, url_for, flash, abort, send_file, send_from_directory
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from flask_login import (
    LoginManager, UserMixin, login_user, logout_user,
    login_required, current_user,
)
from flask_wtf import CSRFProtect
from flask_wtf.csrf import CSRFError
from werkzeug.security import generate_password_hash, check_password_hash

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get("DATA_DIR", APP_DIR)
DB_PATH = os.path.join(DATA_DIR, "data.db")

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "cambia-esta-clave")
app.config["MAX_CONTENT_LENGTH"] = 15 * 1024 * 1024  # 15 MB
# El token de seguridad no caduca por tiempo (solo si cambia la sesion/se cierra
# sesion), para que no falle si alguien deja la pagina abierta un rato antes de subir.
app.config["WTF_CSRF_TIME_LIMIT"] = None

csrf = CSRFProtect(app)


@app.errorhandler(CSRFError)
def manejar_error_csrf(e):
    flash("La página estuvo abierta mucho tiempo y se venció la sesión del formulario. Intenta de nuevo.", "error")
    return redirect(url_for("index"))

login_manager = LoginManager()
login_manager.login_view = "login"
login_manager.login_message = "Inicia sesión para continuar."
login_manager.init_app(app)

# Columnas obligatorias para que el análisis funcione (dinero y cantidades)
COLUMN_ALIASES = {
    "fecha": ["fecha", "date", "fechaventa", "dia", "diadeventa"],
    # Nombres de columna de "nombre" van primero: muchos ERP traen también una
    # columna de código (ej. "Cliente"=00000071) separada del nombre real.
    "cliente": ["nombrecliente", "razonsocial", "cliente", "customer", "comprador"],
    "producto": ["nomart", "nombrearticulo", "producto", "product", "descripcion", "articulo", "item"],
    "cantidad": ["cantidad", "qty", "quantity", "unidades", "cant"],
    "monto": ["monto", "total", "importe", "venta", "montototal", "preciototal", "subtotal", "valor"],
}
# Columnas opcionales: si no están, simplemente no se usan
OPTIONAL_ALIASES = {
    "bodega": ["bodega", "almacen", "sucursal"],
    "categoria": ["nomgrupo", "grupo", "categoria", "familia", "rubro"],
    "equivalencia": ["equivalencia", "factorequivalencia", "factor"],
    "vendedor": ["nombrevendedor", "vendedor", "asesor", "ejecutivo"],
    "numfact": ["numfact", "numfac", "numerofactura", "nrofactura", "numfactura", "factura", "nfactura"],
    "finca": ["hacienda", "finca", "predio"],
}


def normalize(s):
    s = str(s).strip().lower()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")
    s = s.replace("_", " ").replace("-", " ")
    s = "".join(s.split())
    return s


def normalizar_numfact(valor):
    """Quita el ".0" que deja Excel cuando una misma columna de NumFact tiene
    celdas guardadas a veces como texto y a veces como numero (ej. "1234" vs
    "1234.0" para la MISMA factura). Sin esto, una sola factura se partia en
    varios "ciclos" o facturas distintas por error al agrupar/contar."""
    s = str(valor).strip()
    if s.endswith(".0") and s[:-2].lstrip("-").isdigit():
        s = s[:-2]
    return s


def map_columns(columns):
    norm_cols = {normalize(c): c for c in columns}
    mapping = {}
    for target, aliases in {**COLUMN_ALIASES, **OPTIONAL_ALIASES}.items():
        found = None
        for alias in aliases:
            if alias in norm_cols:
                found = norm_cols[alias]
                break
        if not found:
            for norm_c, orig_c in norm_cols.items():
                if any(a in norm_c for a in aliases):
                    found = orig_c
                    break
        mapping[target] = found
    return mapping


ALL_ALIASES = [a for group in {**COLUMN_ALIASES, **OPTIONAL_ALIASES}.values() for a in group]


def find_header_row(file, max_scan_rows=15, alias_list=None):
    """Muchos exports (ventas o presupuesto) traen filas de título (empresa,
    nombre del reporte, "Presupuesto 2026", etc.) antes de la fila real de
    encabezados. Buscamos la fila con más coincidencias con los alias dados
    (por defecto los de ventas; para presupuesto se pasa otra lista)."""
    aliases = alias_list if alias_list is not None else ALL_ALIASES
    raw = pd.read_excel(file, header=None, nrows=max_scan_rows)
    best_row, best_score = 0, 0
    for i in range(len(raw)):
        celdas = [normalize(v) for v in raw.iloc[i].tolist() if pd.notna(v)]
        score = sum(1 for c in celdas if any(alias == c or (len(alias) > 3 and alias in c) for alias in aliases))
        if score > best_score:
            best_score, best_row = score, i
    return best_row if best_score >= 2 else 0


def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_conn()
    conn.execute(
        """CREATE TABLE IF NOT EXISTS lotes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            filename TEXT,
            uploaded_at TEXT,
            rows_count INTEGER,
            uploaded_by TEXT
        )"""
    )
    try:
        conn.execute("ALTER TABLE lotes ADD COLUMN uploaded_by TEXT")
    except sqlite3.OperationalError:
        pass
    conn.execute(
        """CREATE TABLE IF NOT EXISTS ventas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            lote_id INTEGER,
            fecha TEXT,
            anio_mes TEXT,
            cliente TEXT,
            producto TEXT,
            cantidad REAL,
            monto REAL,
            bodega TEXT,
            categoria TEXT,
            cantidad_litros REAL,
            vendedor TEXT,
            numfact TEXT,
            finca TEXT
        )"""
    )
    for col in ("bodega", "categoria", "cantidad_litros", "vendedor", "numfact", "finca"):
        try:
            conn.execute(f"ALTER TABLE ventas ADD COLUMN {col} TEXT")
        except sqlite3.OperationalError:
            pass

    # Corrige NumFact ya guardados con el ".0" que deja Excel cuando la misma
    # columna tenia celdas a veces como texto y a veces como numero -- partia
    # una misma factura en varias facturas/ciclos distintos por error. Se
    # corre en cada arranque pero es un no-op una vez ya corregido.
    for fila in conn.execute(
        "SELECT DISTINCT numfact FROM ventas WHERE numfact LIKE '%.0'"
    ).fetchall():
        crudo = fila["numfact"]
        limpio = normalizar_numfact(crudo)
        if limpio != crudo:
            conn.execute("UPDATE ventas SET numfact = ? WHERE numfact = ?", (limpio, crudo))
    conn.commit()
    conn.execute(
        """CREATE TABLE IF NOT EXISTS usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            nombre TEXT,
            rol TEXT NOT NULL DEFAULT 'empleado',
            activo INTEGER NOT NULL DEFAULT 1,
            creado_en TEXT
        )"""
    )
    conn.execute(
        """CREATE TABLE IF NOT EXISTS presupuestos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            usuario TEXT NOT NULL,
            anio TEXT NOT NULL,
            monto REAL NOT NULL,
            UNIQUE(usuario, anio)
        )"""
    )
    conn.execute(
        """CREATE TABLE IF NOT EXISTS presupuestos_mensuales (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            usuario TEXT NOT NULL,
            anio_mes TEXT NOT NULL,
            monto REAL NOT NULL,
            UNIQUE(usuario, anio_mes)
        )"""
    )
    conn.commit()

    existe_admin = conn.execute("SELECT COUNT(*) AS n FROM usuarios").fetchone()["n"]
    if not existe_admin:
        admin_user = os.environ.get("ADMIN_USERNAME", "admin")
        admin_pass = os.environ.get("ADMIN_PASSWORD", "cambiar123")
        conn.execute(
            "INSERT INTO usuarios (username, password_hash, nombre, rol, activo, creado_en) "
            "VALUES (?, ?, ?, 'admin', 1, ?)",
            (
                admin_user,
                generate_password_hash(admin_pass, method="pbkdf2:sha256"),
                "Administrador",
                datetime.now().isoformat(timespec="seconds"),
            ),
        )
        conn.commit()
        print(f"[setup] Usuario admin creado -> usuario: {admin_user} / clave: {admin_pass} (cámbiala luego).")
    conn.close()


init_db()


class Usuario(UserMixin):
    def __init__(self, row):
        self.id = str(row["id"])
        self.username = row["username"]
        self.nombre = row["nombre"]
        self.rol = row["rol"]
        self.activo = row["activo"]


@login_manager.user_loader
def load_user(user_id):
    conn = get_conn()
    row = conn.execute("SELECT * FROM usuarios WHERE id = ?", (user_id,)).fetchone()
    conn.close()
    if row and row["activo"]:
        return Usuario(row)
    return None


def admin_required(f):
    @wraps(f)
    def wrapper(*args, **kwargs):
        if not current_user.is_authenticated or current_user.rol != "admin":
            abort(403)
        return f(*args, **kwargs)
    return wrapper


@app.route("/sw.js")
def service_worker():
    """Se sirve en la raiz (no en /static/) para que el service worker pueda
    controlar toda la app, no solo /static/."""
    response = send_from_directory("static", "sw.js")
    response.headers["Service-Worker-Allowed"] = "/"
    response.headers["Cache-Control"] = "no-cache"
    return response


@app.route("/offline")
def offline():
    """Pantalla de respaldo que el service worker muestra cuando no hay
    conexion y esa pagina nunca se guardo en la cache del celular."""
    return render_template("offline.html")


@app.route("/login", methods=["GET", "POST"])
def login():
    if current_user.is_authenticated:
        return redirect(url_for("index"))
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        conn = get_conn()
        row = conn.execute("SELECT * FROM usuarios WHERE username = ?", (username,)).fetchone()
        conn.close()
        if row and row["activo"] and check_password_hash(row["password_hash"], password):
            login_user(Usuario(row))
            return redirect(url_for("index"))
        flash("Usuario o contraseña incorrectos.", "error")
    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("login"))


@app.route("/")
@login_required
def index():
    bodega_sel = request.args.get("bodega") or None
    mes_sel = request.args.get("mes") or None
    if current_user.rol == "admin":
        vendedor_filter = request.args.get("vendedor") or None
    else:
        vendedor_filter = current_user.username
    data = build_dashboard_data(bodega_sel, vendedor_filter, current_user.username, mes_sel)
    conn = get_conn()
    periodo_sql = """
        SELECT l.*, MIN(v.anio_mes) AS periodo_desde, MAX(v.anio_mes) AS periodo_hasta
        FROM lotes l
        LEFT JOIN ventas v ON v.lote_id = l.id
        {where}
        GROUP BY l.id
        ORDER BY l.id DESC
        LIMIT 15
    """
    if current_user.rol == "admin":
        lotes = conn.execute(periodo_sql.format(where="")).fetchall()
    else:
        lotes = conn.execute(
            periodo_sql.format(where="WHERE l.uploaded_by = ?"),
            (current_user.username,),
        ).fetchall()
    conn.close()
    return render_template(
        "index.html", data=data, lotes=lotes, bodega_sel=bodega_sel, vendedor_sel=vendedor_filter, mes_sel=mes_sel
    )


@app.route("/export/pdf")
@login_required
def export_pdf():
    bodega_sel = request.args.get("bodega") or None
    mes_sel = request.args.get("mes") or None
    if current_user.rol == "admin":
        vendedor_filter = request.args.get("vendedor") or None
    else:
        vendedor_filter = current_user.username
    data = build_dashboard_data(bodega_sel, vendedor_filter, current_user.username, mes_sel)
    if not data:
        flash("No hay datos para exportar todavía.", "error")
        return redirect(url_for("index"))

    buffer = build_pdf_report(data, current_user)
    filename = f"reporte-ventas-{data['mes_actual']}.pdf"
    return send_file(buffer, mimetype="application/pdf", as_attachment=True, download_name=filename)


@app.route("/pdf-viewer")
@login_required
def pdf_viewer():
    src = request.args.get("src", "")
    if not src.startswith("/export/pdf"):
        abort(400)
    volver = request.args.get("volver") or url_for("index")
    titulo = request.args.get("titulo") or "Reporte"
    return render_template("pdf_viewer.html", src=src, volver=volver, titulo=titulo)


PRODUCTOS_DESTACADOS = ["agroxico", "volta", "pyrix", "tridexim", "difroeco", "tolner"]


@app.route("/productos-destacados")
@login_required
def productos_destacados():
    bodega_sel = request.args.get("bodega") or None
    if current_user.rol == "admin":
        vendedor_filter = request.args.get("vendedor") or None
    else:
        vendedor_filter = current_user.username
    anio_sel = request.args.get("anio") or None
    comparar_anio = request.args.get("comparar") or None
    data = build_productos_destacados(bodega_sel, vendedor_filter, anio_sel, comparar_anio)
    return render_template(
        "productos_destacados.html", data=data, bodega_sel=bodega_sel, vendedor_sel=vendedor_filter
    )


@app.route("/export/pdf/productos")
@login_required
def export_pdf_productos():
    bodega_sel = request.args.get("bodega") or None
    if current_user.rol == "admin":
        vendedor_filter = request.args.get("vendedor") or None
    else:
        vendedor_filter = current_user.username
    anio_sel = request.args.get("anio") or None
    comparar_anio = request.args.get("comparar") or None
    data = build_productos_destacados(bodega_sel, vendedor_filter, anio_sel, comparar_anio)
    if not data or data.get("vacio"):
        flash("No hay datos de productos clave para exportar todavía.", "error")
        return redirect(url_for("productos_destacados"))

    buffer = build_pdf_report_productos(data, current_user)
    filename = f"reporte-productos-clave-{data['anio_sel']}.pdf"
    return send_file(buffer, mimetype="application/pdf", as_attachment=True, download_name=filename)


def build_productos_destacados(bodega_sel=None, vendedor_filter=None, anio_sel=None, comparar_anio=None):
    conn = get_conn()
    df_all = pd.read_sql_query("SELECT * FROM ventas", conn)
    conn.close()
    if df_all.empty:
        return None

    vendedores_disponibles = sorted(v for v in df_all["vendedor"].unique() if v)

    if vendedor_filter:
        df_all = df_all[df_all["vendedor"].str.strip().str.lower() == vendedor_filter.strip().lower()]
        if df_all.empty:
            return None

    bodegas_disponibles = sorted(b for b in df_all["bodega"].unique() if b)
    if bodega_sel:
        df_all = df_all[df_all["bodega"] == bodega_sel]
    if df_all.empty:
        return None

    def match_familia(producto):
        p = normalize(producto)
        for kw in PRODUCTOS_DESTACADOS:
            if kw in p:
                return kw
        return None

    df_all = df_all.copy()
    df_all["familia"] = df_all["producto"].apply(match_familia)

    # Cada año se analiza por separado (no se acumulan cantidades entre años),
    # igual que en el dashboard principal. Se puede elegir comparar con otro año.
    anios_disponibles = sorted(df_all["anio_mes"].str[:4].unique())
    if anio_sel not in anios_disponibles:
        anio_sel = anios_disponibles[-1]
    otros_anios = [a for a in anios_disponibles if a != anio_sel]
    if comparar_anio not in otros_anios:
        comparar_anio = None

    df = df_all[df_all["anio_mes"].str.startswith(anio_sel)]
    dsel = df[df["familia"].notna()]

    buscados = [p.title() for p in PRODUCTOS_DESTACADOS]
    base = {
        "productos_buscados": buscados,
        "bodegas_disponibles": bodegas_disponibles,
        "vendedores_disponibles": vendedores_disponibles,
        "anios_disponibles": anios_disponibles,
        "anio_sel": anio_sel,
        "otros_anios": otros_anios,
        "comparar_anio": comparar_anio,
    }
    if dsel.empty:
        base["vacio"] = True
        return base

    total = dsel["monto"].sum()
    resumen_producto = (
        dsel.groupby("familia")
        .agg(monto=("monto", "sum"), litros=("cantidad_litros", "sum"), cantidad=("cantidad", "sum"))
        .reset_index()
        .sort_values("monto", ascending=False)
    )
    resumen_producto["pct"] = (resumen_producto["monto"] / total * 100).round(1) if total else 0
    resumen_producto["precio_promedio"] = (resumen_producto["monto"] / resumen_producto["litros"]).round(2)
    resumen_producto["precio_promedio"] = resumen_producto["precio_promedio"].astype(object).where(
        resumen_producto["litros"] > 0, None
    )
    resumen_producto["familia"] = resumen_producto["familia"].str.title()

    if comparar_anio:
        # Si el año elegido esta incompleto (ej. solo hay datos hasta julio), el
        # año a comparar se acota a esos mismos meses -- no contra su año completo.
        meses_cargados = set(dsel["anio_mes"].str[5:7])
        df_cmp = df_all[
            df_all["anio_mes"].str.startswith(comparar_anio) & df_all["anio_mes"].str[5:7].isin(meses_cargados)
        ]
        dsel_cmp = df_cmp[df_cmp["familia"].notna()]
        monto_cmp_map = dsel_cmp.groupby("familia")["monto"].sum().to_dict()
        litros_cmp_map = dsel_cmp.groupby("familia")["cantidad_litros"].sum().to_dict()
        total_comparacion = dsel_cmp["monto"].sum()
        total_litros_comparacion = dsel_cmp["cantidad_litros"].sum()
    else:
        monto_cmp_map = {}
        litros_cmp_map = {}
        total_comparacion = 0
        total_litros_comparacion = 0

    resumen_producto["monto_comparacion"] = resumen_producto["familia"].str.lower().map(monto_cmp_map)
    resumen_producto["litros_comparacion"] = resumen_producto["familia"].str.lower().map(litros_cmp_map)
    resumen_producto["litros_comparacion"] = resumen_producto["litros_comparacion"].astype(object).where(
        resumen_producto["litros_comparacion"].notna(), None
    )
    resumen_producto["variacion"] = None
    con_comparacion = resumen_producto["monto_comparacion"].notna() & (resumen_producto["monto_comparacion"] != 0)
    resumen_producto.loc[con_comparacion, "variacion"] = (
        (resumen_producto.loc[con_comparacion, "monto"] - resumen_producto.loc[con_comparacion, "monto_comparacion"])
        / resumen_producto.loc[con_comparacion, "monto_comparacion"] * 100
    ).round(1)
    resumen_producto["monto_comparacion"] = resumen_producto["monto_comparacion"].astype(object).where(
        resumen_producto["monto_comparacion"].notna(), None
    )
    resumen_producto["variacion"] = resumen_producto["variacion"].astype(object).where(
        resumen_producto["variacion"].notna(), None
    )
    variacion_total = round((total - total_comparacion) / total_comparacion * 100, 1) if total_comparacion else None
    total_litros_actual = dsel["cantidad_litros"].sum()
    variacion_litros_total = (
        round((total_litros_actual - total_litros_comparacion) / total_litros_comparacion * 100, 1)
        if total_litros_comparacion else None
    )

    mensual = (
        dsel.groupby("anio_mes")
        .agg(monto=("monto", "sum"), litros=("cantidad_litros", "sum"))
        .reset_index()
        .sort_values("anio_mes")
    )
    mensual["mes_nombre"] = mensual["anio_mes"].apply(nombre_mes)

    top_clientes = (
        dsel.groupby("cliente")["monto"].sum().sort_values(ascending=False).head(5).reset_index()
    )

    encontrados = set(resumen_producto["familia"].str.lower())
    no_encontrados = [p for p in buscados if p.lower() not in encontrados]

    # Cuanto representan estos productos clave sobre el total de ventas del
    # año (todos los productos, no solo los buscados), para dimensionar su peso.
    total_general_anio = df["monto"].sum()
    pct_del_total_anio = round(total / total_general_anio * 100, 1) if total_general_anio else None

    base.update({
        "vacio": False,
        "no_encontrados": no_encontrados,
        "resumen_producto": resumen_producto.round(2).to_dict("records"),
        "mensual": mensual.round(2).to_dict("records"),
        "top_clientes": top_clientes.round(2).to_dict("records"),
        "total_monto": round(total, 2),
        "total_general_anio": round(total_general_anio, 2),
        "pct_del_total_anio": pct_del_total_anio,
        "total_litros": round(total_litros_actual, 1),
        "total_comparacion": round(total_comparacion, 2) if comparar_anio else None,
        "total_litros_comparacion": round(total_litros_comparacion, 1) if comparar_anio else None,
        "variacion_total": variacion_total,
        "variacion_litros_total": variacion_litros_total,
    })
    return base


@app.route("/80-20")
@login_required
def ochenta_veinte():
    bodega_sel = request.args.get("bodega") or None
    if current_user.rol == "admin":
        vendedor_filter = request.args.get("vendedor") or None
    else:
        vendedor_filter = current_user.username
    anio_sel = request.args.get("anio") or None
    data = build_80_20(bodega_sel, vendedor_filter, anio_sel)
    return render_template("ochenta_veinte.html", data=data, bodega_sel=bodega_sel, vendedor_sel=vendedor_filter)


@app.route("/export/pdf/80-20")
@login_required
def export_pdf_80_20():
    bodega_sel = request.args.get("bodega") or None
    if current_user.rol == "admin":
        vendedor_filter = request.args.get("vendedor") or None
    else:
        vendedor_filter = current_user.username
    anio_sel = request.args.get("anio") or None
    data = build_80_20(bodega_sel, vendedor_filter, anio_sel)
    if not data or data.get("vacio"):
        flash("No hay datos para exportar todavía.", "error")
        return redirect(url_for("ochenta_veinte"))

    buffer = build_pdf_report_80_20(data, current_user)
    filename = f"reporte-80-20-{data['anio_sel']}.pdf"
    return send_file(buffer, mimetype="application/pdf", as_attachment=True, download_name=filename)


def build_80_20(bodega_sel=None, vendedor_filter=None, anio_sel=None):
    conn = get_conn()
    df_all = pd.read_sql_query("SELECT * FROM ventas", conn)
    conn.close()
    if df_all.empty:
        return None

    vendedores_disponibles = sorted(v for v in df_all["vendedor"].unique() if v)
    if vendedor_filter:
        df_all = df_all[df_all["vendedor"].str.strip().str.lower() == vendedor_filter.strip().lower()]
        if df_all.empty:
            return None

    bodegas_disponibles = sorted(b for b in df_all["bodega"].unique() if b)
    if bodega_sel:
        df_all = df_all[df_all["bodega"] == bodega_sel]
    if df_all.empty:
        return None

    anios_disponibles = sorted(df_all["anio_mes"].str[:4].unique())
    if anio_sel not in anios_disponibles:
        anio_sel = anios_disponibles[-1]

    base = {
        "bodegas_disponibles": bodegas_disponibles,
        "vendedores_disponibles": vendedores_disponibles,
        "anios_disponibles": anios_disponibles,
        "anio_sel": anio_sel,
    }

    df = df_all[df_all["anio_mes"].str.startswith(anio_sel)]
    if df.empty:
        base["vacio"] = True
        return base

    total = df["monto"].sum()
    hay_numfact = bool(df["numfact"].astype(bool).any()) if "numfact" in df.columns else False
    compras_col = ("numfact", "nunique") if hay_numfact else ("fecha", "count")

    resumen = (
        df.groupby("cliente")
        .agg(monto=("monto", "sum"), compras=compras_col)
        .reset_index()
        .sort_values("monto", ascending=False)
        .reset_index(drop=True)
    )
    resumen["pct"] = (resumen["monto"] / total * 100).round(2) if total else 0
    resumen["pct_acumulado"] = resumen["pct"].cumsum().round(2)

    total_clientes = len(resumen)
    idx_80 = resumen.index[resumen["pct_acumulado"] >= 80]
    n_clientes_80 = int(idx_80[0] + 1) if len(idx_80) else total_clientes
    pct_clientes_80 = round(n_clientes_80 / total_clientes * 100, 1) if total_clientes else 0
    monto_acumulado_80 = resumen.iloc[:n_clientes_80]["monto"].sum()
    pct_monto_80 = round(monto_acumulado_80 / total * 100, 1) if total else 0

    resumen["es_clave"] = resumen.index < n_clientes_80
    clientes = resumen.round(2).to_dict("records")
    for i, c in enumerate(clientes, start=1):
        c["rank"] = i

    base.update({
        "vacio": False,
        "total_clientes": total_clientes,
        "n_clientes_80": n_clientes_80,
        "pct_clientes_80": pct_clientes_80,
        "monto_acumulado_80": round(monto_acumulado_80, 2),
        "pct_monto_80": pct_monto_80,
        "total_monto": round(total, 2),
        "clientes": clientes,
    })
    return base


@app.route("/ciclos-fumigacion")
@login_required
def ciclos_fumigacion():
    if current_user.rol == "admin":
        vendedor_filter = request.args.get("vendedor") or None
    else:
        vendedor_filter = current_user.username
    cliente_sel = request.args.get("cliente") or None
    anio_sel = request.args.get("anio") or None
    finca_sel = request.args.get("finca") or None
    data = build_ciclos_fumigacion(vendedor_filter, cliente_sel, anio_sel, finca_sel)
    return render_template(
        "ciclos_fumigacion.html", data=data, vendedor_sel=vendedor_filter, cliente_sel=cliente_sel
    )


TAMANO_PRODUCTO_RE = re.compile(
    r"\s*\d+([.,]\d+)?\s*(litros?|lt\.?|l\.?|kilos?|kg\.?|gramos?|gr\.?|ml|cc)\.?\s*$",
    re.IGNORECASE,
)


def limpiar_nombre_producto(nombre):
    """Quita el tamaño/presentación al final del nombre (ej. "Agroxico 4 Litros"
    -> "Agroxico") para que la misma marca en distintas presentaciones no
    aparezca repetida como si fueran productos distintos."""
    limpio = TAMANO_PRODUCTO_RE.sub("", str(nombre)).strip()
    return limpio or str(nombre).strip()


def build_ciclos_fumigacion(vendedor_filter=None, cliente_sel=None, anio_sel=None, finca_sel=None):
    """Agrupa las compras de fungicidas de un cliente por factura (NumFact):
    cada factura con fungicidas es un "ciclo" de fumigacion, ordenados por
    fecha. Se necesita la columna NumFact y que Categoria/NomGrupo identifique
    el grupo de fungicidas para poder armar esta lista. Se ve un año a la vez
    (sin acumular entre años) y, si el cliente tiene mas de una finca/hacienda
    (columna Finca/Hacienda), se puede elegir cual ver."""
    conn = get_conn()
    df_all = pd.read_sql_query("SELECT * FROM ventas", conn)
    conn.close()
    if df_all.empty:
        return None

    vendedores_disponibles = sorted(v for v in df_all["vendedor"].unique() if v)
    if vendedor_filter:
        df_all = df_all[df_all["vendedor"].str.strip().str.lower() == vendedor_filter.strip().lower()]
        if df_all.empty:
            return None

    clientes_disponibles = sorted(c for c in df_all["cliente"].unique() if c)

    resultado = {
        "clientes_disponibles": clientes_disponibles,
        "vendedores_disponibles": vendedores_disponibles,
        "ciclos": None,
        "sin_fungicidas": False,
        "sin_numfact": False,
        "anios_disponibles": [],
        "anio_sel": anio_sel,
        "fincas_disponibles": [],
        "finca_sel": finca_sel,
    }
    if not cliente_sel or cliente_sel not in clientes_disponibles:
        return resultado

    df = df_all[df_all["cliente"] == cliente_sel].copy()
    df_fungicidas = df[df["categoria"].apply(lambda c: "fungicida" in normalize(c))]
    if df_fungicidas.empty:
        resultado["sin_fungicidas"] = True
        return resultado

    df_fungicidas = df_fungicidas[df_fungicidas["numfact"].astype(bool)]
    if df_fungicidas.empty:
        resultado["sin_numfact"] = True
        return resultado

    # Si el cliente tiene mas de una finca/hacienda, se puede elegir cual ver;
    # si solo tiene una, no tiene sentido mostrar ese filtro.
    fincas_cliente = sorted(f for f in df_fungicidas["finca"].unique() if f)
    resultado["fincas_disponibles"] = fincas_cliente
    if finca_sel and finca_sel in fincas_cliente:
        df_fungicidas = df_fungicidas[df_fungicidas["finca"] == finca_sel]
    else:
        resultado["finca_sel"] = None

    # Cada año se ve por separado, no se acumulan ciclos de distintos años.
    anios_cliente = sorted(df_fungicidas["anio_mes"].str[:4].unique())
    if not anios_cliente:
        resultado["sin_fungicidas"] = True
        return resultado
    if anio_sel not in anios_cliente:
        anio_sel = anios_cliente[-1]
    resultado["anio_sel"] = anio_sel
    resultado["anios_disponibles"] = anios_cliente
    df_fungicidas = df_fungicidas[df_fungicidas["anio_mes"].str.startswith(anio_sel)]
    if df_fungicidas.empty:
        resultado["sin_fungicidas"] = True
        return resultado

    df_fungicidas = df_fungicidas.copy()
    df_fungicidas["fecha_dt"] = pd.to_datetime(df_fungicidas["fecha"])
    df_fungicidas["producto_limpio"] = df_fungicidas["producto"].apply(limpiar_nombre_producto)
    grupos = []
    for numfact, g in df_fungicidas.groupby("numfact"):
        fecha_min = g["fecha_dt"].min()
        productos = sorted(g["producto_limpio"].unique())
        grupos.append({"numfact": numfact, "fecha": fecha_min, "productos": productos})
    grupos.sort(key=lambda x: (x["fecha"], x["numfact"]))
    for i, g in enumerate(grupos, start=1):
        g["ciclo"] = i
        g["mes_nombre"] = f"{nombre_mes_abrev(g['fecha'].month)}-{str(g['fecha'].year)[-2:]}"
        del g["fecha"]
    resultado["ciclos"] = grupos
    resultado["max_productos"] = max(len(g["productos"]) for g in grupos)
    return resultado


@app.route("/propuesta-valor")
@login_required
def propuesta_valor():
    if current_user.rol == "admin":
        vendedor_filter = request.args.get("vendedor") or None
    else:
        vendedor_filter = current_user.username
    cliente_sel = request.args.get("cliente") or None
    data = build_propuesta_valor(vendedor_filter, cliente_sel)
    return render_template(
        "propuesta_valor.html", data=data, vendedor_sel=vendedor_filter, cliente_sel=cliente_sel
    )


@app.route("/export/pdf/propuesta")
@login_required
def export_pdf_propuesta():
    if current_user.rol == "admin":
        vendedor_filter = request.args.get("vendedor") or None
    else:
        vendedor_filter = current_user.username
    cliente_sel = request.args.get("cliente") or None
    data = build_propuesta_valor(vendedor_filter, cliente_sel)
    if not data or not data.get("productos_cliente"):
        flash("Selecciona un cliente con productos para exportar la propuesta.", "error")
        return redirect(url_for("propuesta_valor"))

    precios_map = {p["producto"]: p for p in data["productos_cliente"]}
    filas = []
    for i in range(1, 7):
        producto = request.args.get(f"producto{i}")
        cantidad_raw = request.args.get(f"cantidad{i}")
        if not producto or producto not in precios_map:
            continue
        try:
            cantidad = float(cantidad_raw)
        except (TypeError, ValueError):
            continue
        if cantidad <= 0:
            continue
        info = precios_map[producto]
        filas.append({
            "producto": producto,
            "precio": info["precio"],
            "unidad": info["unidad"],
            "cantidad": cantidad,
            "total": round(info["precio"] * cantidad, 2),
        })

    if not filas:
        flash("Agrega al menos un producto con cantidad para exportar la propuesta.", "error")
        return redirect(url_for("propuesta_valor", cliente=cliente_sel))

    buffer = build_pdf_report_propuesta(cliente_sel, filas, current_user)
    filename = f"propuesta-valor-{normalize(cliente_sel)}.pdf"
    return send_file(buffer, mimetype="application/pdf", as_attachment=True, download_name=filename)


def build_propuesta_valor(vendedor_filter=None, cliente_sel=None):
    """Para un cliente, el ultimo precio por litro (o por unidad, si no hay
    litros) con el que se le vendio cada producto, segun su factura mas
    reciente. Alimenta la calculadora de "Propuesta de valor"."""
    conn = get_conn()
    df_all = pd.read_sql_query("SELECT * FROM ventas", conn)
    conn.close()
    if df_all.empty:
        return None

    vendedores_disponibles = sorted(v for v in df_all["vendedor"].unique() if v)
    if vendedor_filter:
        df_all = df_all[df_all["vendedor"].str.strip().str.lower() == vendedor_filter.strip().lower()]
        if df_all.empty:
            return None

    clientes_disponibles = sorted(c for c in df_all["cliente"].unique() if c)

    resultado = {
        "clientes_disponibles": clientes_disponibles,
        "vendedores_disponibles": vendedores_disponibles,
        "productos_cliente": None,
    }
    if not cliente_sel or cliente_sel not in clientes_disponibles:
        return resultado

    df = df_all[df_all["cliente"] == cliente_sel].copy()
    if df.empty:
        resultado["productos_cliente"] = []
        return resultado

    df["fecha_dt"] = pd.to_datetime(df["fecha"])
    df = df.sort_values("fecha_dt")
    # Se agrupa por el nombre SIN el tamaño/presentación (ej. "Swing Pro 5
    # Litros" y "Swing Pro 60 Litros" son el mismo producto "Swing Pro"), y el
    # precio siempre se calcula por litro -- no por el tamaño del empaque de
    # esa venta en particular -- para que sea comparable entre presentaciones.
    df["producto_limpio"] = df["producto"].apply(limpiar_nombre_producto)

    productos = []
    for producto_limpio, g in df.groupby("producto_limpio"):
        if not producto_limpio:
            continue
        g_con_litros = g[g["cantidad_litros"] > 0]
        if not g_con_litros.empty:
            # La venta mas reciente (de cualquier presentacion) que si tenga
            # litros cargados, para un precio por litro real y actualizado.
            ultima = g_con_litros.iloc[-1]
            precio = ultima["monto"] / ultima["cantidad_litros"]
            unidad = "L"
        else:
            ultima = g.iloc[-1]
            cantidad = ultima["cantidad"]
            precio = (ultima["monto"] / cantidad) if cantidad else 0
            unidad = "u"
        productos.append({
            "producto": producto_limpio,
            "precio": round(precio, 2),
            "unidad": unidad,
            "mes_nombre": nombre_mes(ultima["anio_mes"]),
        })
    productos.sort(key=lambda p: p["producto"])
    resultado["productos_cliente"] = productos
    return resultado


def build_pdf_report_propuesta(cliente, filas, user):
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=letter,
        topMargin=1.5 * cm, bottomMargin=1.5 * cm, leftMargin=1.5 * cm, rightMargin=1.5 * cm,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("TituloReporte", parent=styles["Title"], textColor=colors.HexColor("#3348a8"))
    h2_style = ParagraphStyle("H2Reporte", parent=styles["Heading2"], textColor=colors.HexColor("#4f5bd5"), spaceBefore=14)
    normal = styles["BodyText"]
    elems = []

    scope = "Vista completa (todos los empleados)" if user.rol == "admin" else f"Ventas de {user.nombre or user.username}"
    elems.append(Paragraph("Smart-Ventas — Propuesta de valor", title_style))
    elems.append(Paragraph(f"Cliente: {cliente}", normal))
    elems.append(Paragraph(scope, normal))
    elems.append(Paragraph(f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')}", normal))
    elems.append(Spacer(1, 12))

    headers = ["Producto", "Precio", "Cantidad", "Total"]
    filas_tabla = [
        [f["producto"], f"${f['precio']:,.2f}/{f['unidad']}", f"{f['cantidad']:,.2f}", f"${f['total']:,.2f}"]
        for f in filas
    ]
    t = Table([headers] + filas_tabla, repeatRows=1, hAlign="LEFT")
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4f5bd5")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#eef0fb")]),
    ]))
    elems.append(t)
    elems.append(Spacer(1, 14))

    total_general = sum(f["total"] for f in filas)
    elems.append(Paragraph(f"<b>Total propuesta: ${total_general:,.2f}</b>", h2_style))

    doc.build(elems)
    buffer.seek(0)
    return buffer


def build_resumen_mensual_global(bodega_sel=None, vendedor_filter=None, username_presupuesto=None):
    """Resumen mes a mes de TODOS los años cargados (sin acotar a uno solo).

    build_dashboard_data() limita "Ventas mes a mes" al año seleccionado para
    que el dashboard principal no mezcle años en su grafico/tabla. Esta
    funcion es justo lo contrario: alimenta la pagina aparte "Ventas vs
    presupuesto", pensada para poder elegir y comparar años entre si.
    """
    conn = get_conn()
    df_all = pd.read_sql_query("SELECT * FROM ventas", conn)
    conn.close()
    if df_all.empty:
        return None

    vendedores_disponibles = sorted(v for v in df_all["vendedor"].unique() if v)
    if vendedor_filter:
        df_all = df_all[df_all["vendedor"].str.strip().str.lower() == vendedor_filter.strip().lower()]
        if df_all.empty:
            return None

    bodegas_disponibles = sorted(b for b in df_all["bodega"].unique() if b)
    df = df_all[df_all["bodega"] == bodega_sel] if bodega_sel else df_all
    if df.empty:
        return None

    presupuestos_mes = get_presupuestos_mensuales(username_presupuesto) if username_presupuesto else {}
    resumen = df.groupby("anio_mes")["monto"].sum().reset_index().sort_values("anio_mes")

    # Completar con los meses que ya tienen presupuesto cargado pero todavia
    # no tienen venta real (meses futuros del año): asi el presupuesto anual
    # se ve completo en la tabla, marcados como "tiene_venta_real"=False para
    # no mostrarles un 0% de cumplimiento enganoso (un mes que aun no pasa no
    # ha "incumplido" nada).
    meses_con_venta = set(resumen["anio_mes"])
    faltantes = sorted(set(presupuestos_mes.keys()) - meses_con_venta)
    if faltantes:
        resumen = pd.concat(
            [resumen, pd.DataFrame({"anio_mes": faltantes, "monto": 0.0})], ignore_index=True
        ).sort_values("anio_mes")

    resumen["tiene_venta_real"] = resumen["anio_mes"].isin(meses_con_venta)
    resumen["mes_nombre"] = resumen["anio_mes"].apply(nombre_mes)
    resumen["presupuesto"] = resumen["anio_mes"].map(presupuestos_mes)
    con_pres_y_venta = resumen["tiene_venta_real"] & resumen["presupuesto"].notna()
    resumen["cumplimiento_pct"] = None
    resumen.loc[con_pres_y_venta, "cumplimiento_pct"] = (
        resumen.loc[con_pres_y_venta, "monto"] / resumen.loc[con_pres_y_venta, "presupuesto"] * 100
    ).round(1)
    resumen["presupuesto"] = resumen["presupuesto"].astype(object).where(resumen["presupuesto"].notna(), None)
    resumen["cumplimiento_pct"] = resumen["cumplimiento_pct"].astype(object).where(resumen["cumplimiento_pct"].notna(), None)

    return {
        "resumen_mensual": resumen.round(2).to_dict("records"),
        "anios_disponibles": sorted({m[:4] for m in resumen["anio_mes"]}),
        "bodegas_disponibles": bodegas_disponibles,
        "vendedores_disponibles": vendedores_disponibles,
    }


@app.route("/ventas-vs-presupuesto")
@login_required
def ventas_vs_presupuesto():
    bodega_sel = request.args.get("bodega") or None
    if current_user.rol == "admin":
        vendedor_filter = request.args.get("vendedor") or None
    else:
        vendedor_filter = current_user.username
    ctx = calcular_ventas_vs_presupuesto(bodega_sel, vendedor_filter)
    return render_template("ventas_vs_presupuesto.html", **ctx)


@app.route("/export/pdf/presupuesto")
@login_required
def export_pdf_presupuesto():
    bodega_sel = request.args.get("bodega") or None
    if current_user.rol == "admin":
        vendedor_filter = request.args.get("vendedor") or None
    else:
        vendedor_filter = current_user.username
    ctx = calcular_ventas_vs_presupuesto(bodega_sel, vendedor_filter)
    if not ctx.get("anio_sel"):
        flash("No hay datos de ventas vs presupuesto para exportar todavía.", "error")
        return redirect(url_for("ventas_vs_presupuesto"))

    buffer = build_pdf_report_presupuesto(ctx, current_user)
    filename = f"reporte-presupuesto-{ctx['anio_sel']}.pdf"
    return send_file(buffer, mimetype="application/pdf", as_attachment=True, download_name=filename)


def calcular_ventas_vs_presupuesto(bodega_sel, vendedor_filter):
    data = build_resumen_mensual_global(bodega_sel, vendedor_filter, current_user.username)
    if not data:
        return {
            "meses_anio": None, "anio_sel": None, "anios_disponibles": [],
            "bodega_sel": bodega_sel, "vendedor_sel": vendedor_filter,
            "bodegas_disponibles": [], "vendedores_disponibles": [],
            "otros_anios": [], "comparar_anio": None, "meses_comparacion": None, "resumen_comparacion": None,
            "total_real": None, "total_presupuesto": None, "cumplimiento": None,
            "diferencia_real_presupuesto": None, "promedio_cumplimiento": None,
            "pct_anio_transcurrido": None, "mes_actual_real_nombre": None,
        }

    anios_disponibles = data["anios_disponibles"]
    anio_sel = request.args.get("anio")
    if anio_sel not in anios_disponibles:
        anio_sel = anios_disponibles[-1]

    resumen_por_anio_mes = {m["anio_mes"]: m for m in data["resumen_mensual"]}
    meses_anio = [m for m in data["resumen_mensual"] if m["anio_mes"].startswith(anio_sel)]
    # total_presupuesto suma el presupuesto de TODO el año (incluyendo meses que
    # todavia no tienen venta real cargada), para que el % se compare contra el
    # presupuesto anual completo. total_real solo cuenta lo que si se ha vendido.
    total_real = round(sum(m["monto"] for m in meses_anio), 2)
    total_presupuesto = sum(m["presupuesto"] for m in meses_anio if m.get("presupuesto"))
    total_presupuesto = round(total_presupuesto, 2) if total_presupuesto else None
    cumplimiento = round(total_real / total_presupuesto * 100, 1) if total_presupuesto else None
    diferencia_real_presupuesto = round(total_real - total_presupuesto, 2) if total_presupuesto else None

    # Promedio del % cumplido, solo de los meses que ya transcurrieron (los que
    # tienen venta real y presupuesto cargados) -- los meses futuros no cuentan.
    pcts_transcurridos = [m["cumplimiento_pct"] for m in meses_anio if m.get("cumplimiento_pct") is not None]
    promedio_cumplimiento = round(sum(pcts_transcurridos) / len(pcts_transcurridos), 1) if pcts_transcurridos else None

    # % del año ya transcurrido segun la fecha real de hoy (no segun los datos
    # cargados), para poder comparar el ritmo: "vamos en el mes X (Y% del año)".
    hoy = datetime.now()
    pct_anio_transcurrido = round(hoy.month / 12 * 100, 1) if anio_sel == str(hoy.year) else None
    mes_actual_real_nombre = f"{nombre_mes_abrev(hoy.month)}-{str(hoy.year)[-2:]}" if anio_sel == str(hoy.year) else None

    # Comparador de años: independiente del presupuesto. Si el año elegido
    # esta incompleto (ej. solo hay datos hasta septiembre), compara contra
    # ESOS MISMOS meses del año elegido para comparar, no contra su año
    # completo.
    otros_anios = [a for a in anios_disponibles if a != anio_sel]
    comparar_anio = request.args.get("comparar") or None
    if comparar_anio not in otros_anios:
        comparar_anio = None

    meses_comparacion = None
    resumen_comparacion = None
    if comparar_anio:
        # Solo los meses que ya tienen venta real cargada (no los que solo
        # tienen presupuesto pero el mes todavia no se ha cerrado/cargado).
        meses_nums = sorted(m["anio_mes"][5:] for m in meses_anio if m.get("tiene_venta_real"))
        meses_comparacion = []
        total_comparacion = 0.0
        for mnum in meses_nums:
            actual = resumen_por_anio_mes.get(f"{anio_sel}-{mnum}")
            comp = resumen_por_anio_mes.get(f"{comparar_anio}-{mnum}")
            monto_actual = actual["monto"] if actual else 0.0
            monto_comp = comp["monto"] if comp else None
            variacion = round((monto_actual - monto_comp) / monto_comp * 100, 1) if monto_comp else None
            if monto_comp:
                total_comparacion += monto_comp
            meses_comparacion.append({
                "mes_nombre": nombre_mes(f"{anio_sel}-{mnum}"),
                "monto_actual": round(monto_actual, 2),
                "monto_comparacion": round(monto_comp, 2) if monto_comp else None,
                "variacion": variacion,
            })
        resumen_comparacion = {
            "total_comparacion": round(total_comparacion, 2) if total_comparacion else None,
            "variacion_total": (
                round((total_real - total_comparacion) / total_comparacion * 100, 1) if total_comparacion else None
            ),
        }

    return {
        "meses_anio": meses_anio, "anio_sel": anio_sel, "anios_disponibles": anios_disponibles,
        "total_real": total_real, "total_presupuesto": total_presupuesto, "cumplimiento": cumplimiento,
        "diferencia_real_presupuesto": diferencia_real_presupuesto, "promedio_cumplimiento": promedio_cumplimiento,
        "bodega_sel": bodega_sel, "vendedor_sel": vendedor_filter,
        "bodegas_disponibles": data.get("bodegas_disponibles"), "vendedores_disponibles": data.get("vendedores_disponibles"),
        "otros_anios": otros_anios, "comparar_anio": comparar_anio,
        "meses_comparacion": meses_comparacion, "resumen_comparacion": resumen_comparacion,
        "pct_anio_transcurrido": pct_anio_transcurrido, "mes_actual_real_nombre": mes_actual_real_nombre,
    }


@app.route("/upload", methods=["POST"])
@login_required
def upload():
    file = request.files.get("archivo")
    if not file or file.filename == "":
        flash("No seleccionaste ningún archivo.", "error")
        return redirect(url_for("index"))

    if not file.filename.lower().endswith((".xlsx", ".xls")):
        flash("El archivo debe ser Excel (.xlsx o .xls).", "error")
        return redirect(url_for("index"))

    try:
        header_row = find_header_row(file)
        file.seek(0)
        df = pd.read_excel(file, header=header_row)
    except Exception as e:
        flash(f"No pude leer el Excel: {e}", "error")
        return redirect(url_for("index"))

    if df.empty:
        flash("El archivo está vacío.", "error")
        return redirect(url_for("index"))

    mapping = map_columns(df.columns)
    faltantes = [k for k in COLUMN_ALIASES if mapping.get(k) is None]
    if faltantes:
        detectadas = ", ".join(str(c) for c in df.columns)
        flash(
            "No pude identificar estas columnas: "
            + ", ".join(faltantes)
            + ". Columnas detectadas en tu archivo: "
            + detectadas
            + ". Revisa que existan columnas de fecha, cliente, producto, cantidad y monto.",
            "error",
        )
        return redirect(url_for("index"))

    cantidad_raw = pd.to_numeric(df[mapping["cantidad"]], errors="coerce")
    monto_raw = pd.to_numeric(df[mapping["monto"]], errors="coerce")
    work = pd.DataFrame(
        {
            "fecha": pd.to_datetime(df[mapping["fecha"]], errors="coerce"),
            "cliente": df[mapping["cliente"]].fillna("").astype(str).str.strip(),
            "producto": df[mapping["producto"]].fillna("").astype(str).str.strip(),
            "cantidad": cantidad_raw.fillna(0),
            "monto": monto_raw.fillna(0),
            "bodega": df[mapping["bodega"]].fillna("").astype(str).str.strip() if mapping.get("bodega") else "",
            "categoria": df[mapping["categoria"]].fillna("").astype(str).str.strip() if mapping.get("categoria") else "",
            "vendedor": df[mapping["vendedor"]].fillna("").astype(str).str.strip() if mapping.get("vendedor") else "",
            "numfact": (
                df[mapping["numfact"]].fillna("").astype(str).str.strip().apply(normalizar_numfact)
                if mapping.get("numfact") else ""
            ),
            "finca": df[mapping["finca"]].fillna("").astype(str).str.strip() if mapping.get("finca") else "",
            "_valor_invalido": cantidad_raw.isna() | monto_raw.isna(),
        }
    )
    if mapping.get("equivalencia"):
        equivalencia = pd.to_numeric(df[mapping["equivalencia"]], errors="coerce").fillna(0)
        work["cantidad_litros"] = work["cantidad"] * equivalencia
    else:
        work["cantidad_litros"] = 0.0

    if current_user.rol != "admin":
        # Un empleado solo puede cargar datos a su propio nombre, sin importar
        # lo que diga la columna Vendedor en su archivo.
        work["vendedor"] = current_user.username

    work = work.dropna(subset=["fecha"])
    if work.empty:
        flash("No encontré filas con fecha válida en el archivo.", "error")
        return redirect(url_for("index"))

    work["anio_mes"] = work["fecha"].dt.strftime("%Y-%m")

    conn = get_conn()

    # Evitar duplicados: si una fila idéntica (misma fecha/cliente/producto/
    # cantidad/monto/factura) ya existe, no se vuelve a contar. El "vendedor"
    # se compara de forma flexible (uno contenido en el otro, normalizado) en
    # vez de exacta, porque cuando un empleado sube su Excel se le fuerza su
    # propio usuario como vendedor, pero si luego el admin sube ESE MISMO
    # archivo usa el nombre tal cual viene en la columna "Vendedor" del Excel
    # (texto distinto al usuario del empleado). Si el vendedor nuevo no
    # coincide ni se parece a ninguno de los ya guardados para esa misma
    # fila, se asume que es una venta real de otro vendedor y no un duplicado.
    fecha_min, fecha_max = work["fecha"].min().strftime("%Y-%m-%d"), work["fecha"].max().strftime("%Y-%m-%d")
    existentes = conn.execute(
        "SELECT fecha, cliente, producto, cantidad, monto, numfact, vendedor FROM ventas "
        "WHERE fecha BETWEEN ? AND ?",
        (fecha_min, fecha_max),
    ).fetchall()
    vendedores_por_clave = {}
    for r in existentes:
        clave = (r["fecha"], r["cliente"], r["producto"], round(r["cantidad"], 2), round(r["monto"], 2), r["numfact"])
        vendedores_por_clave.setdefault(clave, []).append(normalize(r["vendedor"]) if r["vendedor"] else "")

    def es_duplicado(fila):
        clave = (
            fila["fecha"].strftime("%Y-%m-%d"), fila["cliente"], fila["producto"],
            round(fila["cantidad"], 2), round(fila["monto"], 2), fila["numfact"],
        )
        vendedores_existentes = vendedores_por_clave.get(clave)
        if vendedores_existentes is None:
            return False
        v_nuevo = normalize(fila["vendedor"]) if fila["vendedor"] else ""
        for v_exist in vendedores_existentes:
            if not v_nuevo or not v_exist or v_nuevo in v_exist or v_exist in v_nuevo:
                return True
        return False

    filas_antes = len(work)
    work = work[~work.apply(es_duplicado, axis=1)]
    duplicados = filas_antes - len(work)

    if work.empty:
        conn.close()
        flash(
            f"Las {filas_antes} filas de '{file.filename}' ya estaban cargadas antes "
            "(no se agregó nada, para evitar duplicar tus ventas).",
            "error",
        )
        return redirect(url_for("index"))

    filas_valor_invalido = int(work["_valor_invalido"].sum())
    work = work.drop(columns="_valor_invalido")

    cur = conn.cursor()
    cur.execute(
        "INSERT INTO lotes (filename, uploaded_at, rows_count, uploaded_by) VALUES (?, ?, ?, ?)",
        (file.filename, datetime.now().isoformat(timespec="seconds"), len(work), current_user.username),
    )
    lote_id = cur.lastrowid
    rows = [
        (
            lote_id,
            r.fecha.strftime("%Y-%m-%d"),
            r.anio_mes,
            r.cliente,
            r.producto,
            float(r.cantidad),
            float(r.monto),
            r.bodega,
            r.categoria,
            float(r.cantidad_litros),
            r.vendedor,
            r.numfact,
            r.finca,
        )
        for r in work.itertuples(index=False)
    ]
    cur.executemany(
        "INSERT INTO ventas (lote_id, fecha, anio_mes, cliente, producto, cantidad, monto, bodega, categoria, "
        "cantidad_litros, vendedor, numfact, finca) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        rows,
    )
    conn.commit()
    conn.close()

    msg = f"Se cargaron {len(work)} filas nuevas de '{file.filename}'."
    if duplicados:
        msg += f" ({duplicados} filas ya existían y no se contaron de nuevo.)"
    flash(msg, "ok")
    if filas_valor_invalido:
        flash(
            f"⚠️ {filas_valor_invalido} fila(s) tenían Cantidad o Monto no numérico (vacío o con texto) "
            "y se cargaron como 0. Revísalas en el Excel original.",
            "error",
        )
    return redirect(url_for("index"))


@app.route("/reset", methods=["POST"])
@admin_required
def reset():
    conn = get_conn()
    conn.execute("DELETE FROM ventas")
    conn.execute("DELETE FROM lotes")
    conn.commit()
    conn.close()
    flash("Se borraron todos los datos.", "ok")
    return redirect(url_for("index"))


@app.route("/reset-mine", methods=["POST"])
@login_required
def reset_mine():
    conn = get_conn()
    lote_ids = [
        r["id"] for r in conn.execute(
            "SELECT id FROM lotes WHERE uploaded_by = ?", (current_user.username,)
        ).fetchall()
    ]
    if lote_ids:
        placeholders = ",".join("?" * len(lote_ids))
        conn.execute(f"DELETE FROM ventas WHERE lote_id IN ({placeholders})", lote_ids)
        conn.execute("DELETE FROM lotes WHERE uploaded_by = ?", (current_user.username,))
        conn.commit()
    conn.close()
    flash("Se borraron tus datos cargados.", "ok")
    return redirect(url_for("index"))


@app.route("/lote/<int:lote_id>/delete", methods=["POST"])
@login_required
def delete_lote(lote_id):
    conn = get_conn()
    lote = conn.execute("SELECT * FROM lotes WHERE id = ?", (lote_id,)).fetchone()
    if not lote:
        conn.close()
        flash("Ese archivo ya no existe.", "error")
        return redirect(url_for("index"))
    if current_user.rol != "admin" and lote["uploaded_by"] != current_user.username:
        conn.close()
        abort(403)
    conn.execute("DELETE FROM ventas WHERE lote_id = ?", (lote_id,))
    conn.execute("DELETE FROM lotes WHERE id = ?", (lote_id,))
    conn.commit()
    conn.close()
    flash(f"Se borró el archivo '{lote['filename']}'.", "ok")
    return redirect(url_for("index"))


MESES_ES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
}
MESES_NOMBRE = [
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
]
MESES_ABREV = [
    "Ene", "Feb", "Mar", "Abr", "May", "Jun",
    "Jul", "Ago", "Sep", "Oct", "Nov", "Dic",
]


def nombre_mes(anio_mes):
    """'2025-01' -> 'Ene-25'"""
    try:
        anio, mes = anio_mes.split("-")
        return f"{MESES_ABREV[int(mes) - 1]}-{anio[-2:]}"
    except (ValueError, IndexError):
        return anio_mes


def nombre_mes_abrev(numero_mes):
    """1 -> 'Ene'"""
    return MESES_ABREV[numero_mes - 1]


def meses_de_trimestre(periodo_trimestre):
    """'2025-T4' -> (anio='2025', numero=4, meses_texto='Octubre, Noviembre, Diciembre')"""
    anio, t = periodo_trimestre.split("-T")
    t = int(t)
    primer_mes = (t - 1) * 3
    nombres = MESES_NOMBRE[primer_mes:primer_mes + 3]
    return anio, t, ", ".join(nombres)


def nombre_trimestre(periodo_trimestre):
    anio_t, numero_t, meses_texto_t = meses_de_trimestre(periodo_trimestre)
    return f"Trimestre {numero_t} de {anio_t} ({meses_texto_t})"


app.jinja_env.filters["mesnombre"] = nombre_mes
app.jinja_env.filters["trimestrenombre"] = nombre_trimestre


def static_v(filename):
    """Version de un archivo estatico basada en su fecha de modificacion, para que
    el navegador (de admin o empleados) siempre baje el CSS/JS mas reciente y no
    se quede con una version vieja en cache."""
    path = os.path.join(APP_DIR, "static", filename)
    try:
        v = int(os.path.getmtime(path))
    except OSError:
        v = 1
    return f"{url_for('static', filename=filename)}?v={v}"


app.jinja_env.globals["static_v"] = static_v


def parse_anio_mes(mes_raw, anio_raw=None, anio_defecto=None):
    """Acepta: fecha de Excel, 'Enero'+Año aparte, '2025-01', '01/2025', o solo
    'Enero' usando anio_defecto (el año sacado de un titulo tipo "Presupuesto 2026"
    cuando el archivo no trae columna Año por fila)."""
    try:
        if not pd.isna(mes_raw):
            d = pd.to_datetime(mes_raw)
            return d.strftime("%Y-%m")
    except Exception:
        pass
    s = normalize(mes_raw)
    if s in MESES_ES:
        anio_usar = anio_raw if (anio_raw is not None and pd.notna(anio_raw)) else anio_defecto
        if anio_usar is not None:
            try:
                return f"{int(float(anio_usar)):04d}-{MESES_ES[s]:02d}"
            except (ValueError, TypeError):
                return None
        return None
    m = re.match(r"(\d{4})\D+(\d{1,2})", str(mes_raw))
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
    m = re.match(r"(\d{1,2})\D+(\d{4})", str(mes_raw))
    if m:
        return f"{int(m.group(2)):04d}-{int(m.group(1)):02d}"
    return None


def guardar_presupuesto_mensual(usuario, anio_mes, monto):
    conn = get_conn()
    conn.execute(
        "INSERT INTO presupuestos_mensuales (usuario, anio_mes, monto) VALUES (?, ?, ?) "
        "ON CONFLICT(usuario, anio_mes) DO UPDATE SET monto = excluded.monto",
        (usuario, anio_mes, monto),
    )
    conn.commit()
    conn.close()


PRESUPUESTO_ALIASES = [
    "mes", "periodo", "aniomes", "fecha",
    "presupuesto", "monto", "meta", "objetivo", "valor",
    "anio", "ano",
]


def _buscar_anio_en_filas(file, n_filas):
    """Busca un numero de 4 digitos tipo año (20xx) en las primeras n_filas,
    normalmente un titulo como 'Presupuesto de Ventas 2025'."""
    if n_filas <= 0:
        return None
    file.seek(0)
    titulo_raw = pd.read_excel(file, header=None, nrows=n_filas)
    for valor in titulo_raw.values.flatten():
        if pd.notna(valor):
            m = re.search(r"\b(20\d{2})\b", str(valor))
            if m:
                return m.group(1)
    return None


def leer_presupuesto_excel(file):
    """Lee un Excel de presupuesto de forma flexible, de dos maneras:
    1) Con encabezados explicitos (columnas Mes / Presupuesto / Año).
    2) Sin ningun encabezado -- muchos vienen asi: un titulo arriba
       ("Presupuesto de Ventas 2025") y despues filas sueltas "Enero  235000",
       "Febrero  245000", etc, a veces con una fila de TOTAL al final.
       Ahi se escanea cada fila buscando un nombre de mes en la primera
       celda y el primer numero positivo del resto de la fila como monto,
       usando el año encontrado en el titulo para las 12 filas."""
    header_row = find_header_row(file, alias_list=PRESUPUESTO_ALIASES)
    file.seek(0)
    df = pd.read_excel(file, header=header_row)

    cols_norm = {normalize(c): c for c in df.columns}
    col_monto = next((cols_norm[a] for a in ["presupuesto", "monto", "meta", "objetivo", "valor"] if a in cols_norm), None)
    col_mes = next((cols_norm[a] for a in ["mes", "periodo", "aniomes", "fecha"] if a in cols_norm), None)
    col_anio = next((cols_norm[a] for a in ["anio", "ano"] if a in cols_norm), None)

    resultados = {}
    if col_mes and col_monto:
        anio_defecto = _buscar_anio_en_filas(file, header_row)
        for _, row in df.iterrows():
            anio_mes = parse_anio_mes(row[col_mes], row[col_anio] if col_anio else None, anio_defecto)
            monto = pd.to_numeric(row[col_monto], errors="coerce")
            if anio_mes and pd.notna(monto) and monto > 0:
                resultados[anio_mes] = float(monto)

    if resultados:
        return resultados

    # Sin encabezados reconocibles: escanear fila por fila buscando nombres de mes.
    file.seek(0)
    raw = pd.read_excel(file, header=None)
    anio_defecto = _buscar_anio_en_filas(file, len(raw)) or None
    for i in range(len(raw)):
        fila = raw.iloc[i].tolist()
        if not fila or pd.isna(fila[0]):
            continue
        anio_mes = parse_anio_mes(fila[0], None, anio_defecto)
        if not anio_mes:
            continue
        monto = None
        for celda in fila[1:]:
            num = pd.to_numeric(celda, errors="coerce")
            if pd.notna(num) and num > 0:
                monto = float(num)
                break
        if monto:
            resultados[anio_mes] = monto

    return resultados


@app.route("/presupuesto/upload", methods=["POST"])
@login_required
def presupuesto_upload():
    file = request.files.get("archivo_presupuesto")
    if not file or file.filename == "":
        flash("No seleccionaste ningún archivo de presupuesto.", "error")
        return redirect(url_for("index"))

    try:
        resultados = leer_presupuesto_excel(file)
    except Exception as e:
        flash(f"No pude leer el Excel de presupuesto: {e}", "error")
        return redirect(url_for("index"))

    if not resultados:
        flash(
            "No pude identificar meses y montos válidos en ese archivo. Revisa que tenga el nombre del mes "
            "(Enero, Febrero...) con su monto en la misma fila, y el año en algún título o columna.",
            "error",
        )
        return redirect(url_for("index"))

    for anio_mes, monto in resultados.items():
        guardar_presupuesto_mensual(current_user.username, anio_mes, monto)

    flash(f"Presupuesto cargado: {len(resultados)} meses guardados como línea base.", "ok")
    return redirect(url_for("index"))


def get_presupuestos_mensuales(usuario):
    conn = get_conn()
    rows = conn.execute("SELECT anio_mes, monto FROM presupuestos_mensuales WHERE usuario = ?", (usuario,)).fetchall()
    conn.close()
    return {r["anio_mes"]: r["monto"] for r in rows}


@app.route("/admin/debug-numfact")
@admin_required
def admin_debug_numfact():
    """Diagnostico temporal: muestra el NumFact crudo (con repr, para ver
    espacios/caracteres invisibles) de las ventas de un cliente, para
    investigar por que una factura se esta partiendo en varios "ciclos"."""
    cliente = request.args.get("cliente") or ""
    finca = request.args.get("finca") or ""
    mes = request.args.get("mes") or ""
    conn = get_conn()
    q = "SELECT fecha, anio_mes, producto, numfact, finca, bodega FROM ventas WHERE cliente = ?"
    params = [cliente]
    if finca:
        q += " AND finca = ?"
        params.append(finca)
    if mes:
        q += " AND anio_mes = ?"
        params.append(mes)
    q += " ORDER BY fecha"
    filas = conn.execute(q, params).fetchall()
    conn.close()
    import html as html_mod
    lineas = [
        f"{r['fecha']} | producto={r['producto']!r} | numfact={r['numfact']!r} | "
        f"finca={r['finca']!r} | bodega={r['bodega']!r}"
        for r in filas
    ]
    return "<pre>" + html_mod.escape("\n".join(lineas)) + "</pre>"


@app.route("/admin/backup-db")
@admin_required
def admin_backup_db():
    """Descarga una copia cruda del archivo .db (toda la base de datos: ventas,
    presupuestos, usuarios, lotes) para tener un respaldo manual."""
    filename = f"respaldo-smart-ventas-{datetime.now().strftime('%Y%m%d-%H%M')}.db"
    return send_file(DB_PATH, as_attachment=True, download_name=filename, mimetype="application/octet-stream")


@app.route("/admin/usuarios", methods=["GET", "POST"])
@admin_required
def admin_usuarios():
    conn = get_conn()
    if request.method == "POST":
        accion = request.form.get("accion")
        if accion == "crear":
            username = request.form.get("username", "").strip()
            nombre = request.form.get("nombre", "").strip()
            password = request.form.get("password", "").strip()
            rol = request.form.get("rol", "empleado")
            if not username or not password:
                flash("Usuario y contraseña son obligatorios.", "error")
            else:
                try:
                    conn.execute(
                        "INSERT INTO usuarios (username, password_hash, nombre, rol, activo, creado_en) "
                        "VALUES (?, ?, ?, ?, 1, ?)",
                        (
                            username,
                            generate_password_hash(password, method="pbkdf2:sha256"),
                            nombre,
                            rol if rol in ("admin", "empleado") else "empleado",
                            datetime.now().isoformat(timespec="seconds"),
                        ),
                    )
                    conn.commit()
                    flash(f"Usuario '{username}' creado correctamente.", "ok")
                except sqlite3.IntegrityError:
                    flash("Ese nombre de usuario ya existe.", "error")
        elif accion == "toggle":
            uid = request.form.get("user_id")
            if uid and str(uid) != current_user.id:
                conn.execute("UPDATE usuarios SET activo = 1 - activo WHERE id = ?", (uid,))
                conn.commit()
        elif accion == "eliminar":
            uid = request.form.get("user_id")
            if uid and str(uid) != current_user.id:
                conn.execute("DELETE FROM usuarios WHERE id = ?", (uid,))
                conn.commit()
            else:
                flash("No puedes eliminar tu propio usuario.", "error")
        conn.close()
        return redirect(url_for("admin_usuarios"))

    usuarios = conn.execute("SELECT * FROM usuarios ORDER BY id").fetchall()
    conn.close()
    return render_template("admin_usuarios.html", usuarios=usuarios)


def build_dashboard_data(bodega_sel=None, vendedor_filter=None, username_presupuesto=None, mes_sel=None):
    conn = get_conn()
    df_all = pd.read_sql_query("SELECT * FROM ventas", conn)
    conn.close()

    if df_all.empty:
        return None

    # La misma marca en distintas presentaciones (ej. "Volta 1 Litro" y
    # "Volta 5 Litros") se consolida bajo un solo nombre de producto en todo
    # el dashboard -- las cantidades/litros/montos se suman entre
    # presentaciones en vez de aparecer como productos repetidos.
    df_all["producto"] = df_all["producto"].apply(limpiar_nombre_producto)

    vendedores_disponibles = sorted(v for v in df_all["vendedor"].unique() if v)

    if vendedor_filter:
        df_all = df_all[df_all["vendedor"].str.strip().str.lower() == vendedor_filter.strip().lower()]
        if df_all.empty:
            return None

    bodegas_disponibles = sorted(b for b in df_all["bodega"].unique() if b)

    df = df_all[df_all["bodega"] == bodega_sel] if bodega_sel else df_all
    if df.empty:
        return None

    meses_ordenados = sorted(df["anio_mes"].unique())
    anios_disponibles = sorted({m[:4] for m in meses_ordenados})

    # Si el selector trae "A2025" (año completo), se activa el modo "año completo":
    # las mismas variables (df_actual/df_anterior/df_historico) representan el año
    # entero en vez de un solo mes, y el resto de la funcion no necesita cambiar.
    es_anual = False
    anio_sel = None
    if mes_sel and re.match(r"^A\d{4}$", mes_sel) and mes_sel[1:] in anios_disponibles:
        es_anual = True
        anio_sel = mes_sel[1:]
        mes_actual = max(m for m in meses_ordenados if m.startswith(anio_sel))
    else:
        mes_actual = mes_sel if mes_sel in meses_ordenados else meses_ordenados[-1]

    idx_actual = meses_ordenados.index(mes_actual)
    mes_anterior = meses_ordenados[idx_actual - 1] if idx_actual > 0 else None

    # anio_actual y trimestre_actual se derivan del mes (o del año elegido en modo anual),
    # para que el bloque de categorias/bodega por trimestre/anio coincida con lo seleccionado.
    anio_actual = mes_actual[:4]
    mes_num_actual = int(mes_actual[5:7])
    trimestre_actual = f"{anio_actual}-T{((mes_num_actual - 1) // 3) + 1}"

    if es_anual:
        anio_anterior = str(int(anio_sel) - 1)
        df_actual = df[df["anio_mes"].str.startswith(anio_sel)]
        # Si el año elegido esta incompleto (ej. solo hay datos hasta septiembre),
        # el año anterior se acota a esos mismos meses -- para no comparar un año
        # incompleto contra uno completo.
        meses_cargados_anio = set(df_actual["anio_mes"].str[5:7])
        df_anterior = df[
            df["anio_mes"].str.startswith(anio_anterior) & df["anio_mes"].str[5:7].isin(meses_cargados_anio)
        ]
        df_historico = df[~df["anio_mes"].str.startswith(anio_sel)]
        periodo_actual_label = f"Año {anio_sel}"
        comparativo_label = "mismo período del año anterior"
    else:
        df_actual = df[df["anio_mes"] == mes_actual]
        df_anterior = df[df["anio_mes"] == mes_anterior] if mes_anterior else pd.DataFrame(columns=df.columns)
        df_historico = df[df["anio_mes"] != mes_actual]
        periodo_actual_label = nombre_mes(mes_actual)
        comparativo_label = "mes anterior"

    total_mes = df_actual["monto"].sum()
    total_anterior = df_anterior["monto"].sum() if not df_anterior.empty else None
    crecimiento = None
    if total_anterior:
        crecimiento = (total_mes - total_anterior) / total_anterior * 100

    hay_litros = df_actual["cantidad_litros"].sum() > 0
    hay_numfact = bool(df["numfact"].astype(bool).any())

    top_productos = (
        df_actual.groupby("producto")
        .agg(monto=("monto", "sum"), cantidad=("cantidad", "sum"), litros=("cantidad_litros", "sum"))
        .sort_values("monto", ascending=False)
        .head(10)
        .reset_index()
    )
    top_productos["precio_promedio_litro"] = (top_productos["monto"] / top_productos["litros"]).round(2)
    top_productos["precio_promedio_litro"] = top_productos["precio_promedio_litro"].astype(object).where(
        top_productos["litros"] > 0, None
    )
    compras_col = ("numfact", "nunique") if hay_numfact else ("fecha", "count")
    top_clientes = (
        df_actual.groupby("cliente")
        .agg(monto=("monto", "sum"), compras=compras_col)
        .sort_values("monto", ascending=False)
        .head(10)
        .reset_index()
    )
    categorias_mes = build_breakdown(df_actual, "categoria")
    bodegas_mes = build_breakdown(df_actual, "bodega")

    clientes_mes_actual = set(df_actual["cliente"].unique())
    clientes_historicos = set(df_historico["cliente"].unique())
    clientes_nuevos = clientes_mes_actual - clientes_historicos

    # "Clientes que no compraron": en modo año completo se compara
    # especificamente contra el año anterior (no contra todo el historico
    # combinado); en modo mes, contra el resto del mismo año. En ambos casos
    # el monto mostrado tambien sale de ese mismo periodo de comparacion, para
    # que no se vea como un acumulado de toda la vida del cliente.
    if es_anual:
        df_comparacion_inactivos = df[df["anio_mes"].str.startswith(anio_anterior)]
    else:
        df_comparacion_inactivos = df[(df["anio_mes"].str.startswith(anio_actual)) & (df["anio_mes"] != mes_actual)]
    clientes_comparacion_inactivos = set(df_comparacion_inactivos["cliente"].unique())
    clientes_inactivos_set = clientes_comparacion_inactivos - clientes_mes_actual
    valor_hist_cliente = (
        df_comparacion_inactivos[df_comparacion_inactivos["cliente"].isin(clientes_inactivos_set)]
        .groupby("cliente")["monto"]
        .sum()
        .sort_values(ascending=False)
    )
    clientes_inactivos = [
        {"cliente": c, "monto_historico": round(v, 2)}
        for c, v in valor_hist_cliente.items()
    ][:15]

    # "Ventas mes a mes" y su narrativa se limitan al año seleccionado (anio_actual):
    # cada año se analiza por separado, sin mezclar sus meses con los de otro año
    # en el mismo grafico/tabla. Para comparar años entre si existe la pagina
    # aparte "Ventas vs presupuesto".
    df_anio_sel = df[df["anio_mes"].str.startswith(anio_actual)]
    meses_ordenados_anio_sel = [m for m in meses_ordenados if m.startswith(anio_actual)]

    transacciones_col = ("numfact", "nunique") if hay_numfact else ("fecha", "count")
    resumen_mensual = (
        df_anio_sel.groupby("anio_mes")
        .agg(
            monto=("monto", "sum"),
            litros=("cantidad_litros", "sum"),
            clientes=("cliente", "nunique"),
            productos=("producto", "nunique"),
            transacciones=transacciones_col,
        )
        .reset_index()
        .sort_values("anio_mes")
    )

    narrativa_mensual = build_narrativa_mensual(df_anio_sel, meses_ordenados_anio_sel, hay_litros, hay_numfact)

    df = df.copy()
    df["anio"] = df["anio_mes"].str[:4]
    df["mes_num"] = df["anio_mes"].str[5:7].astype(int)
    df["trimestre"] = df["anio"] + "-T" + (((df["mes_num"] - 1) // 3) + 1).astype(str)

    # "Resumen por trimestre" se limita al año seleccionado -- no debe aparecer
    # ningun trimestre de otro año, igual que "Ventas mes a mes".
    trimestres_ordenados = sorted(t for t in df["trimestre"].unique() if t.startswith(anio_actual))
    anios_ordenados = sorted(df["anio"].unique())
    resumen_trimestral = build_periodos(df, "trimestre", trimestres_ordenados, "trimestre", hay_litros, hay_numfact)
    resumen_anual = build_periodos(
        df, "anio", anios_ordenados, "año", hay_litros, hay_numfact, comparar_meses_comunes=True
    )
    for entry in resumen_trimestral:
        anio_t, numero_t, meses_texto_t = meses_de_trimestre(entry["periodo"])
        entry["anio"] = anio_t
        entry["numero"] = numero_t
        entry["meses_texto"] = meses_texto_t

    df_trimestre_actual = df[df["trimestre"] == trimestre_actual]
    df_anio_actual = df[df["anio"] == anio_actual]
    categorias_trimestre = build_breakdown(df_trimestre_actual, "categoria")
    bodegas_trimestre = build_breakdown(df_trimestre_actual, "bodega")
    categorias_anio = build_breakdown(df_anio_actual, "categoria")
    bodegas_anio = build_breakdown(df_anio_actual, "bodega")

    # Presupuesto: linea base mensual (en $) cargada por el usuario, cruzada contra ventas reales
    presupuestos_mes = get_presupuestos_mensuales(username_presupuesto) if username_presupuesto else {}
    presupuesto_por_anio = {}
    presupuesto_por_trimestre = {}
    for am, monto_pres in presupuestos_mes.items():
        presupuesto_por_anio[am[:4]] = presupuesto_por_anio.get(am[:4], 0) + monto_pres
        anio_am, mes_am = am.split("-")
        trimestre_am = f"{anio_am}-T{((int(mes_am) - 1) // 3) + 1}"
        presupuesto_por_trimestre[trimestre_am] = presupuesto_por_trimestre.get(trimestre_am, 0) + monto_pres

    resumen_mensual["mes_nombre"] = resumen_mensual["anio_mes"].apply(nombre_mes)
    resumen_mensual["presupuesto"] = resumen_mensual["anio_mes"].map(presupuestos_mes)
    resumen_mensual["cumplimiento_pct"] = (resumen_mensual["monto"] / resumen_mensual["presupuesto"] * 100).round(1)
    # Facturacion acumulada: suma corrida desde enero de cada año (se reinicia cada año nuevo)
    resumen_mensual["acumulado"] = resumen_mensual.groupby(resumen_mensual["anio_mes"].str[:4])["monto"].cumsum()
    # NaN (sin presupuesto definido ese mes) debe quedar como None, no "nan" (nan es truthy en Jinja)
    resumen_mensual["presupuesto"] = resumen_mensual["presupuesto"].astype(object).where(resumen_mensual["presupuesto"].notna(), None)
    resumen_mensual["cumplimiento_pct"] = resumen_mensual["cumplimiento_pct"].astype(object).where(resumen_mensual["cumplimiento_pct"].notna(), None)

    for n in narrativa_mensual:
        pres = presupuestos_mes.get(n["mes"])
        if pres:
            cumplimiento = round(n["monto"] / pres * 100, 1)
            n["presupuesto"] = round(pres, 2)
            n["cumplimiento_pct"] = cumplimiento
        else:
            n["presupuesto"] = None
            n["cumplimiento_pct"] = None

    for entry in resumen_anual:
        pres = presupuesto_por_anio.get(entry["periodo"])
        if pres:
            entry["presupuesto"] = round(pres, 2)
            entry["cumplimiento_pct"] = round(entry["monto"] / pres * 100, 1)
        else:
            entry["presupuesto"] = None
            entry["cumplimiento_pct"] = None

    for entry in resumen_trimestral:
        pres = presupuesto_por_trimestre.get(entry["periodo"])
        if pres:
            entry["presupuesto"] = round(pres, 2)
            entry["cumplimiento_pct"] = round(entry["monto"] / pres * 100, 1)
        else:
            entry["presupuesto"] = None
            entry["cumplimiento_pct"] = None

    # "Ventas totales {año}" y su % de presupuesto se acotan a los meses hasta
    # el que se eligio (mes_actual) -- no a todo lo cargado del año. Si se ve
    # Junio, debe reflejar Enero-Junio, no arrastrar Julio-Septiembre aunque
    # ya esten cargados (en modo "año completo" mes_actual ya es el ultimo
    # mes del año, asi que ahi sigue siendo el año completo).
    total_anio_actual = df[(df["anio"] == anio_actual) & (df["anio_mes"] <= mes_actual)]["monto"].sum()
    presupuesto_anio_actual = sum(
        monto for am, monto in presupuestos_mes.items() if am.startswith(anio_actual) and am <= mes_actual
    ) or None
    cumplimiento_anio_actual = (
        round(total_anio_actual / presupuesto_anio_actual * 100, 1) if presupuesto_anio_actual else None
    )
    diferencia_anio_actual = (
        round(total_anio_actual - presupuesto_anio_actual, 2) if presupuesto_anio_actual else None
    )
    # Ademas del % de cumplimiento acotado a los meses transcurridos (ritmo),
    # se calcula el % contra el presupuesto COMPLETO del año (los 12 meses,
    # se hayan cargado o no), para saber cuanto de la meta anual ya se alcanzo.
    presupuesto_anio_completo = sum(
        monto for am, monto in presupuestos_mes.items() if am.startswith(anio_actual)
    ) or None
    cumplimiento_anio_completo = (
        round(total_anio_actual / presupuesto_anio_completo * 100, 1) if presupuesto_anio_completo else None
    )
    diferencia_anio_completo = (
        round(total_anio_actual - presupuesto_anio_completo, 2) if presupuesto_anio_completo else None
    )
    # En modo "año completo" el presupuesto del mes no aplica (se compararia el año
    # entero contra el presupuesto de un solo mes), ya con "% presupuesto {anio}" alcanza.
    presupuesto_mes_actual = None if es_anual else presupuestos_mes.get(mes_actual)
    cumplimiento_mes_actual = (
        round(total_mes / presupuesto_mes_actual * 100, 1) if presupuesto_mes_actual else None
    )
    diferencia_mes_actual = (
        round(total_mes - presupuesto_mes_actual, 2) if presupuesto_mes_actual else None
    )

    total_general = df["monto"].sum()
    top3_productos_monto = top_productos["monto"].head(3).sum() if not top_productos.empty else 0
    concentracion_productos = (top3_productos_monto / total_mes * 100) if total_mes else 0

    top5_clientes_monto = top_clientes["monto"].head(5).sum() if not top_clientes.empty else 0
    concentracion_clientes = (top5_clientes_monto / total_mes * 100) if total_mes else 0

    tendencia_productos = []
    if not df_anterior.empty:
        piv = pd.concat(
            [
                df_actual.groupby("producto")["monto"].sum().rename("actual"),
                df_anterior.groupby("producto")["monto"].sum().rename("anterior"),
            ],
            axis=1,
        ).fillna(0)
        piv["delta"] = piv["actual"] - piv["anterior"]
        en_declive = piv[piv["delta"] < 0].sort_values("delta").head(5)
        en_alza = piv[piv["delta"] > 0].sort_values("delta", ascending=False).head(5)
        tendencia_productos = {
            "declive": [
                {"producto": idx, "delta": round(row["delta"], 2)}
                for idx, row in en_declive.iterrows()
            ],
            "alza": [
                {"producto": idx, "delta": round(row["delta"], 2)}
                for idx, row in en_alza.iterrows()
            ],
        }

    insights = build_insights(
        periodo_nombre=periodo_actual_label,
        comparativo_label=comparativo_label,
        es_anual=es_anual,
        total_mes=total_mes,
        crecimiento=crecimiento,
        concentracion_productos=concentracion_productos,
        concentracion_clientes=concentracion_clientes,
        top_productos=top_productos,
        top_clientes=top_clientes,
        clientes_inactivos=clientes_inactivos,
        clientes_nuevos=clientes_nuevos,
        tendencia_productos=tendencia_productos,
        resumen_mensual=resumen_mensual,
    )

    return {
        "mes_actual": mes_actual,
        "es_anual": es_anual,
        "anio_sel": anio_sel,
        "periodo_actual_label": periodo_actual_label,
        "comparativo_label": comparativo_label,
        "anios_disponibles": anios_disponibles,
        "total_mes": round(total_mes, 2),
        "total_general": round(total_general, 2),
        "hay_litros": bool(hay_litros),
        "hay_numfact": hay_numfact,
        "anio_actual": anio_actual,
        "total_anio_actual": round(total_anio_actual, 2),
        "presupuesto_anio_actual": round(presupuesto_anio_actual, 2) if presupuesto_anio_actual else None,
        "cumplimiento_anio_actual": cumplimiento_anio_actual,
        "diferencia_anio_actual": diferencia_anio_actual,
        "presupuesto_anio_completo": round(presupuesto_anio_completo, 2) if presupuesto_anio_completo else None,
        "cumplimiento_anio_completo": cumplimiento_anio_completo,
        "diferencia_anio_completo": diferencia_anio_completo,
        "presupuesto_mes_actual": round(presupuesto_mes_actual, 2) if presupuesto_mes_actual else None,
        "cumplimiento_mes_actual": cumplimiento_mes_actual,
        "diferencia_mes_actual": diferencia_mes_actual,
        "total_litros_mes": round(df_actual["cantidad_litros"].sum(), 1),
        "crecimiento": round(crecimiento, 1) if crecimiento is not None else None,
        "top_productos": top_productos.round(2).to_dict("records"),
        "top_clientes": top_clientes.round(2).to_dict("records"),
        "categorias_mes": categorias_mes,
        "bodegas_mes": bodegas_mes,
        "categorias_trimestre": categorias_trimestre,
        "bodegas_trimestre": bodegas_trimestre,
        "categorias_anio": categorias_anio,
        "bodegas_anio": bodegas_anio,
        "trimestre_actual": trimestre_actual,
        "clientes_inactivos": clientes_inactivos,
        "clientes_nuevos": sorted(clientes_nuevos),
        "resumen_mensual": resumen_mensual.round(2).to_dict("records"),
        "concentracion_productos": round(concentracion_productos, 1),
        "concentracion_clientes": round(concentracion_clientes, 1),
        "tendencia_productos": tendencia_productos,
        "insights": insights,
        "narrativa_mensual": narrativa_mensual,
        "resumen_trimestral": resumen_trimestral,
        "resumen_anual": resumen_anual,
        "n_clientes_mes": len(clientes_mes_actual),
        "n_productos_mes": df_actual["producto"].nunique(),
        "bodegas_disponibles": bodegas_disponibles,
        "vendedores_disponibles": vendedores_disponibles,
        "meses_disponibles": [{"valor": m, "nombre": nombre_mes(m)} for m in reversed(meses_ordenados)],
    }


def build_breakdown(scope_df, dim_col):
    """Desglose en $ y % de un periodo por una dimension (categoria o bodega)."""
    if dim_col not in scope_df or not scope_df[dim_col].astype(bool).any():
        return []
    total = scope_df["monto"].sum()
    g = (
        scope_df[scope_df[dim_col] != ""]
        .groupby(dim_col)
        .agg(monto=("monto", "sum"), cantidad=("cantidad", "sum"))
        .sort_values("monto", ascending=False)
    )
    return [
        {
            "label": label,
            "monto": round(row["monto"], 2),
            "cantidad": round(row["cantidad"], 2),
            "pct": round(row["monto"] / total * 100, 1) if total else 0,
        }
        for label, row in g.iterrows()
    ]


def summarize_period(d, hay_litros, hay_numfact):
    total = d["monto"].sum()
    n_clientes = d["cliente"].nunique()
    n_productos = d["producto"].nunique()
    top_productos_3 = []
    top_clientes_3 = []
    concentracion_top3 = 0
    concentracion_clientes_top3 = 0
    mejor_mes = peor_mes = None
    if not d.empty:
        por_producto = d.groupby("producto")["monto"].sum().sort_values(ascending=False)
        if not por_producto.empty:
            top_productos_3 = list(por_producto.head(3).index)
            concentracion_top3 = (por_producto.head(3).sum() / total * 100) if total else 0
        por_cliente = d.groupby("cliente")["monto"].sum().sort_values(ascending=False)
        if not por_cliente.empty:
            top_clientes_3 = list(por_cliente.head(3).index)
            concentracion_clientes_top3 = (por_cliente.head(3).sum() / total * 100) if total else 0
        por_mes = d.groupby("anio_mes")["monto"].sum()
        if len(por_mes) > 1:
            mejor_mes = (por_mes.idxmax(), por_mes.max())
            peor_mes = (por_mes.idxmin(), por_mes.min())
    n_transacciones = d["numfact"].nunique() if hay_numfact else len(d)
    litros = d["cantidad_litros"].sum() if hay_litros else 0
    return {
        "total": total,
        "n_clientes": n_clientes,
        "n_productos": n_productos,
        "top_productos_3": top_productos_3,
        "top_clientes_3": top_clientes_3,
        "n_transacciones": n_transacciones,
        "litros": litros,
        "concentracion_top3": concentracion_top3,
        "concentracion_clientes_top3": concentracion_clientes_top3,
        "mejor_mes": mejor_mes,
        "peor_mes": peor_mes,
    }


def build_periodos(df, key_col, keys_ordenadas, label_singular, hay_litros, hay_numfact, comparar_meses_comunes=False):
    """Arma un resumen narrado por periodo (trimestre o año), mas reciente primero.

    comparar_meses_comunes=True (se usa para "año"): si el periodo mas reciente
    esta incompleto (p.ej. 2026 solo tiene datos hasta septiembre), el % vs el
    periodo anterior se calcula usando SOLO esos mismos meses del periodo
    anterior (enero-septiembre 2025), no su año completo -- para no comparar
    un año incompleto contra uno completo.
    """
    etiqueta_transacciones = "facturas" if hay_numfact else "ventas"
    out = []
    for i, key in enumerate(keys_ordenadas):
        d = df[df[key_col] == key]
        s = summarize_period(d, hay_litros, hay_numfact)

        crecimiento = None
        if i > 0:
            prev_key = keys_ordenadas[i - 1]
            if comparar_meses_comunes:
                meses_del_actual = set(d["anio_mes"].str[5:7])
                prev_df = df[df[key_col] == prev_key]
                prev_total = prev_df[prev_df["anio_mes"].str[5:7].isin(meses_del_actual)]["monto"].sum()
            else:
                prev_total = df[df[key_col] == prev_key]["monto"].sum()
            if prev_total:
                crecimiento = (s["total"] - prev_total) / prev_total * 100

        texto = f"${s['total']:,.0f} en ventas"
        if crecimiento is not None:
            comparativo_txt = (
                f"los mismos meses del {label_singular} anterior" if comparar_meses_comunes else f"el {label_singular} anterior"
            )
            texto += f", {'un alza' if crecimiento >= 0 else 'una baja'} de {abs(crecimiento):.1f}% vs {comparativo_txt}"
        texto += f". {s['n_clientes']} clientes y {s['n_transacciones']} {etiqueta_transacciones} en {s['n_productos']} productos distintos."
        if s["top_productos_3"]:
            texto += f" Productos líderes: {', '.join(s['top_productos_3'])}."
        if s["top_clientes_3"]:
            texto += f" Clientes líderes: {', '.join(s['top_clientes_3'])}."
        if hay_litros and s["litros"]:
            texto += f" {s['litros']:,.0f} litros vendidos."
        if s["concentracion_top3"] >= 50:
            texto += f" El {s['concentracion_top3']:.0f}% de las ventas vino de solo 3 productos."
        if s["concentracion_clientes_top3"] >= 50:
            texto += f" El {s['concentracion_clientes_top3']:.0f}% de las ventas vino de solo 3 clientes — conviene cuidarlos de cerca."
        if label_singular == "año" and s["mejor_mes"] and s["peor_mes"]:
            mejor_nombre, mejor_monto = s["mejor_mes"]
            peor_nombre, peor_monto = s["peor_mes"]
            texto += (
                f" El mejor mes fue {nombre_mes(mejor_nombre)} (${mejor_monto:,.0f}) "
                f"y el más flojo {nombre_mes(peor_nombre)} (${peor_monto:,.0f})."
            )

        out.append({
            "periodo": key,
            "monto": round(s["total"], 2),
            "crecimiento": round(crecimiento, 1) if crecimiento is not None else None,
            "texto": texto,
        })
    return list(reversed(out))


def build_narrativa_mensual(df, meses_ordenados, hay_litros, hay_numfact):
    """Genera un parrafo corto por cada mes del historico, mas reciente primero."""
    narrativas = []
    for idx, mes in enumerate(meses_ordenados):
        d = df[df["anio_mes"] == mes]
        total = d["monto"].sum()

        crecimiento_mes = None
        if idx > 0:
            prev_total = df[df["anio_mes"] == meses_ordenados[idx - 1]]["monto"].sum()
            if prev_total:
                crecimiento_mes = (total - prev_total) / prev_total * 100

        top_prod = top_cli = None
        if not d.empty:
            por_producto = d.groupby("producto")["monto"].sum()
            if not por_producto.empty:
                top_prod = por_producto.idxmax()
            por_cliente = d.groupby("cliente")["monto"].sum()
            if not por_cliente.empty:
                top_cli = por_cliente.idxmax()

        # Linea corta tipo tarjeta: solo lo que la tabla de arriba no muestra ya
        # (crecimiento %, producto/cliente lider). Nada de monto/litros/clientes/
        # facturas, eso ya esta en "Ventas mes a mes".
        partes = []
        if crecimiento_mes is not None:
            signo = "+" if crecimiento_mes >= 0 else ""
            partes.append(f"{signo}{crecimiento_mes:.1f}% vs mes anterior")
        if top_prod:
            partes.append(f"Producto líder: {top_prod}")
        if top_cli:
            partes.append(f"Cliente líder: {top_cli}")
        texto = " · ".join(partes) if partes else "Primer mes con datos."

        narrativas.append({
            "mes": mes,
            "mes_nombre": nombre_mes(mes),
            "monto": round(total, 2),
            "crecimiento": round(crecimiento_mes, 1) if crecimiento_mes is not None else None,
            "texto": texto,
        })
    return list(reversed(narrativas))


def build_insights(**k):
    insights = []

    periodo = k["periodo_nombre"]
    comparativo = k["comparativo_label"]
    palabra_periodo = "año" if k["es_anual"] else "mes"

    if k["crecimiento"] is not None:
        if k["crecimiento"] >= 0:
            insights.append(
                f"Las ventas de {periodo} subieron {k['crecimiento']:.1f}% respecto al {comparativo}."
            )
        else:
            insights.append(
                f"Las ventas de {periodo} cayeron {abs(k['crecimiento']):.1f}% respecto al {comparativo}. "
                f"Vale la pena revisar qué pasó este {palabra_periodo}."
            )

    if k["concentracion_productos"] >= 60 and not k["top_productos"].empty:
        nombres = ", ".join(k["top_productos"]["producto"].head(3).tolist())
        insights.append(
            f"Alta concentración: el {k['concentracion_productos']:.0f}% de las ventas del {palabra_periodo} depende de solo "
            f"3 productos ({nombres}). Si alguno falla o se agota, el impacto en ventas sería grande."
        )

    if k["concentracion_clientes"] >= 50 and not k["top_clientes"].empty:
        nombres = ", ".join(k["top_clientes"]["cliente"].head(3).tolist())
        insights.append(
            f"Dependencia de pocos clientes: el {k['concentracion_clientes']:.0f}% de las ventas del {palabra_periodo} viene de "
            f"tus 5 clientes principales (encabezados por {nombres}). Conviene cuidarlos y a la vez diversificar la cartera."
        )

    if k["clientes_inactivos"]:
        top_perdidos = ", ".join(c["cliente"] for c in k["clientes_inactivos"][:3])
        insights.append(
            f"{len(k['clientes_inactivos'])} clientes que compraban antes no compraron este {palabra_periodo}, entre ellos "
            f"{top_perdidos}. Un recordatorio o seguimiento comercial podría recuperarlos."
        )

    if k["clientes_nuevos"]:
        nombres_nuevos = sorted(k["clientes_nuevos"])
        listado = ", ".join(nombres_nuevos[:8])
        if len(nombres_nuevos) > 8:
            listado += f" y {len(nombres_nuevos) - 8} más"
        insights.append(
            f"Este {palabra_periodo} llegaron {len(k['clientes_nuevos'])} clientes nuevos: {listado}. "
            "Vale la pena identificar cómo te encontraron para repetir ese canal."
        )

    tp = k["tendencia_productos"]
    if tp:
        if tp.get("declive"):
            nombres = ", ".join(p["producto"] for p in tp["declive"][:3])
            insights.append(f"Productos que más bajaron vs el {comparativo}: {nombres}.")
        if tp.get("alza"):
            nombres = ", ".join(p["producto"] for p in tp["alza"][:3])
            insights.append(f"Productos que más subieron vs el {comparativo}: {nombres}.")

    resumen = k["resumen_mensual"]
    if len(resumen) >= 3:
        mejor = resumen.loc[resumen["monto"].idxmax()]
        peor = resumen.loc[resumen["monto"].idxmin()]
        insights.append(
            f"En lo que va del histórico cargado, el mejor mes fue {nombre_mes(mejor['anio_mes'])} (${mejor['monto']:,.0f}) "
            f"y el más flojo {nombre_mes(peor['anio_mes'])} (${peor['monto']:,.0f})."
        )

    if not insights:
        insights.append("Sube al menos dos meses de datos para empezar a ver tendencias y comparativas más ricas.")

    return insights


def build_pdf_report(data, user):
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=letter,
        topMargin=1.5 * cm, bottomMargin=1.5 * cm, leftMargin=1.5 * cm, rightMargin=1.5 * cm,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("TituloReporte", parent=styles["Title"], textColor=colors.HexColor("#3348a8"))
    h2_style = ParagraphStyle("H2Reporte", parent=styles["Heading2"], textColor=colors.HexColor("#4f5bd5"), spaceBefore=14)
    normal = styles["BodyText"]

    def tabla(titulo, headers, filas):
        elems.append(Paragraph(titulo, h2_style))
        if not filas:
            elems.append(Paragraph("Sin datos.", normal))
            elems.append(Spacer(1, 8))
            return
        t = Table([headers] + filas, repeatRows=1, hAlign="LEFT")
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4f5bd5")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#eef0fb")]),
        ]))
        elems.append(t)
        elems.append(Spacer(1, 10))

    elems = []
    scope = "Vista completa (todos los empleados)" if user.rol == "admin" else f"Ventas de {user.nombre or user.username}"
    elems.append(Paragraph("Smart-Ventas — Reporte de Ventas", title_style))
    elems.append(Paragraph(scope, normal))
    elems.append(Paragraph(f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')}", normal))
    elems.append(Spacer(1, 12))

    etiqueta_ventas = "Ventas del año" if data["es_anual"] else "Ventas del mes"
    elems.append(Paragraph(f"Resumen de {data['periodo_actual_label']}", h2_style))
    elems.append(Paragraph(f"{etiqueta_ventas}: ${data['total_mes']:,.0f}", normal))
    if data["crecimiento"] is not None:
        elems.append(Paragraph(f"Vs. {data['comparativo_label']}: {data['crecimiento']:+.1f}%", normal))
    elems.append(Paragraph(f"Clientes activos: {data['n_clientes_mes']}", normal))
    if data["hay_litros"]:
        elems.append(Paragraph(f"Litros vendidos: {data['total_litros_mes']:,.0f} L", normal))
    elems.append(Paragraph(f"Ventas totales {data['anio_actual']}: ${data['total_anio_actual']:,.0f}", normal))
    if data.get("presupuesto_mes_actual"):
        elems.append(Paragraph(
            f"Presupuesto del mes: ${data['presupuesto_mes_actual']:,.0f} "
            f"({data['cumplimiento_mes_actual']:.0f}% cumplido)", normal
        ))
    if data.get("presupuesto_anio_actual"):
        elems.append(Paragraph(
            f"Presupuesto {data['anio_actual']} (meses cargados): ${data['presupuesto_anio_actual']:,.0f} "
            f"({data['cumplimiento_anio_actual']:.0f}% cumplido)", normal
        ))
    if data.get("presupuesto_anio_completo"):
        elems.append(Paragraph(
            f"Presupuesto anual total {data['anio_actual']}: ${data['presupuesto_anio_completo']:,.0f} "
            f"({data['cumplimiento_anio_completo']:.0f}% cumplido)", normal
        ))
    elems.append(Spacer(1, 10))

    elems.append(Paragraph("Lectura del analista", h2_style))
    for i in data["insights"]:
        elems.append(Paragraph(f"• {i}", normal))
    elems.append(Spacer(1, 10))

    encabezados_mes = ["Mes", "Presupuesto", "Monto", "Acumulado año"]
    if data["hay_litros"]:
        encabezados_mes.append("Litros")
    encabezados_mes.append("Clientes")
    encabezados_mes.append("% Presupuesto")
    filas_mes = []
    for m in data["resumen_mensual"]:
        fila = [
            m["mes_nombre"],
            f"${m['presupuesto']:,.0f}" if m.get("presupuesto") else "—",
            f"${m['monto']:,.0f}",
            f"${m['acumulado']:,.0f}",
        ]
        if data["hay_litros"]:
            fila.append(f"{m['litros']:,.0f}")
        fila.append(m["clientes"])
        fila.append(f"{m['cumplimiento_pct']:.0f}%" if m.get("cumplimiento_pct") else "—")
        filas_mes.append(fila)
    tabla("Ventas mes a mes", encabezados_mes, filas_mes)

    tabla(
        f"Top productos de {data['periodo_actual_label']}",
        ["Producto", "Cantidad", "Monto"],
        [[p["producto"], f"{p['cantidad']:,.0f}", f"${p['monto']:,.0f}"] for p in data["top_productos"]],
    )
    if data.get("categorias_mes"):
        tabla(
            f"% Facturación por categoría ({data['periodo_actual_label']})",
            ["Categoría", "%", "Monto"],
            [[c["label"], f"{c['pct']:.1f}%", f"${c['monto']:,.0f}"] for c in data["categorias_mes"]],
        )
    if data.get("bodegas_mes"):
        tabla(
            f"Resumen por bodega ({data['periodo_actual_label']})",
            ["Bodega", "%", "Monto"],
            [[b["label"], f"{b['pct']:.1f}%", f"${b['monto']:,.0f}"] for b in data["bodegas_mes"]],
        )
    tabla(
        f"Top clientes de {data['periodo_actual_label']}",
        ["Cliente", "Facturas", "Monto"],
        [[c["cliente"], c["compras"], f"${c['monto']:,.0f}"] for c in data["top_clientes"]],
    )
    if data["clientes_inactivos"]:
        tabla(
            f"Clientes que no compraron en {data['periodo_actual_label']}",
            ["Cliente", "Histórico"],
            [[c["cliente"], f"${c['monto_historico']:,.0f}"] for c in data["clientes_inactivos"]],
        )

    if data.get("resumen_trimestral") and len(data["resumen_trimestral"]) > 1:
        elems.append(Paragraph("Resumen por trimestre", h2_style))
        for t in data["resumen_trimestral"]:
            elems.append(Paragraph(f"<b>Trimestre {t['numero']} de {t['anio']}</b> ({t['meses_texto']}): {t['texto']}", normal))
        elems.append(Spacer(1, 10))

    if data.get("resumen_anual"):
        elems.append(Paragraph("Conclusión anual", h2_style))
        for a in data["resumen_anual"]:
            texto = f"<b>{a['periodo']}</b>: {a['texto']}"
            if a.get("presupuesto"):
                texto += f" Presupuesto: ${a['presupuesto']:,.0f} — {a['cumplimiento_pct']:.0f}% cumplido."
            elems.append(Paragraph(texto, normal))
        elems.append(Spacer(1, 10))

    doc.build(elems)
    buffer.seek(0)
    return buffer


def build_pdf_report_productos(data, user):
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=letter,
        topMargin=1.5 * cm, bottomMargin=1.5 * cm, leftMargin=1.5 * cm, rightMargin=1.5 * cm,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("TituloReporte", parent=styles["Title"], textColor=colors.HexColor("#3348a8"))
    h2_style = ParagraphStyle("H2Reporte", parent=styles["Heading2"], textColor=colors.HexColor("#4f5bd5"), spaceBefore=14)
    normal = styles["BodyText"]
    elems = []

    def tabla(titulo, headers, filas):
        elems.append(Paragraph(titulo, h2_style))
        if not filas:
            elems.append(Paragraph("Sin datos.", normal))
            elems.append(Spacer(1, 8))
            return
        t = Table([headers] + filas, repeatRows=1, hAlign="LEFT")
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4f5bd5")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#eef0fb")]),
        ]))
        elems.append(t)
        elems.append(Spacer(1, 10))

    scope = "Vista completa (todos los empleados)" if user.rol == "admin" else f"Ventas de {user.nombre or user.username}"
    elems.append(Paragraph("Smart-Ventas — Productos clave", title_style))
    elems.append(Paragraph(scope, normal))
    elems.append(Paragraph(f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')}", normal))
    elems.append(Spacer(1, 12))

    elems.append(Paragraph(f"Resumen general — {data['anio_sel']}", h2_style))
    elems.append(Paragraph(f"Ventas totales: ${data['total_monto']:,.0f}", normal))
    if data.get("pct_del_total_anio") is not None:
        elems.append(Paragraph(
            f"({data['pct_del_total_anio']:.1f}% de las ventas totales de {data['anio_sel']}: "
            f"${data['total_general_anio']:,.0f})", normal
        ))
    elems.append(Paragraph(f"Litros totales: {data['total_litros']:,.0f} L", normal))
    if data.get("comparar_anio"):
        if data.get("total_comparacion"):
            elems.append(Paragraph(
                f"Vs. {data['comparar_anio']}: {data['variacion_total']:+.1f}% (${data['total_comparacion']:,.0f})",
                normal,
            ))
        else:
            elems.append(Paragraph(f"{data['comparar_anio']} no tiene ventas de estos productos.", normal))
    elems.append(Spacer(1, 10))

    headers_prod = ["Producto", "%", "Litros", "Monto", "Precio promedio"]
    if data.get("comparar_anio"):
        headers_prod += [f"Litros {data['comparar_anio']}", f"Monto {data['comparar_anio']}", "Variación"]
    filas_prod = []
    for p in data["resumen_producto"]:
        fila = [
            p["familia"], f"{p['pct']:.1f}%", f"{p['litros']:,.0f}", f"${p['monto']:,.0f}",
            f"${p['precio_promedio']:,.2f}" if p.get("precio_promedio") is not None else "—",
        ]
        if data.get("comparar_anio"):
            fila.append(f"{p['litros_comparacion']:,.0f}" if p.get("litros_comparacion") is not None else "—")
            fila.append(f"${p['monto_comparacion']:,.0f}" if p.get("monto_comparacion") is not None else "—")
            fila.append(f"{p['variacion']:+.1f}%" if p.get("variacion") is not None else "—")
        filas_prod.append(fila)
    tabla(f"Resumen por producto — {data['anio_sel']}", headers_prod, filas_prod)

    tabla(
        f"Ventas mensuales — {data['anio_sel']}",
        ["Mes", "Monto", "Litros"],
        [[m["mes_nombre"], f"${m['monto']:,.0f}", f"{m['litros']:,.0f}"] for m in data["mensual"]],
    )
    tabla(
        f"Top 5 clientes — {data['anio_sel']}",
        ["Cliente", "Monto"],
        [[c["cliente"], f"${c['monto']:,.0f}"] for c in data["top_clientes"]],
    )

    doc.build(elems)
    buffer.seek(0)
    return buffer


def build_pdf_report_80_20(data, user):
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=letter,
        topMargin=1.5 * cm, bottomMargin=1.5 * cm, leftMargin=1.5 * cm, rightMargin=1.5 * cm,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("TituloReporte", parent=styles["Title"], textColor=colors.HexColor("#3348a8"))
    h2_style = ParagraphStyle("H2Reporte", parent=styles["Heading2"], textColor=colors.HexColor("#4f5bd5"), spaceBefore=14)
    normal = styles["BodyText"]
    elems = []

    def tabla(titulo, headers, filas):
        elems.append(Paragraph(titulo, h2_style))
        if not filas:
            elems.append(Paragraph("Sin datos.", normal))
            elems.append(Spacer(1, 8))
            return
        t = Table([headers] + filas, repeatRows=1, hAlign="LEFT")
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4f5bd5")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#eef0fb")]),
        ]))
        elems.append(t)
        elems.append(Spacer(1, 10))

    scope = "Vista completa (todos los empleados)" if user.rol == "admin" else f"Ventas de {user.nombre or user.username}"
    elems.append(Paragraph("Smart-Ventas — 80/20 de clientes", title_style))
    elems.append(Paragraph(scope, normal))
    elems.append(Paragraph(f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')}", normal))
    elems.append(Spacer(1, 12))

    elems.append(Paragraph(f"Resumen — {data['anio_sel']}", h2_style))
    elems.append(Paragraph(
        f"{data['n_clientes_80']} de {data['total_clientes']} clientes ({data['pct_clientes_80']:.0f}%) "
        f"generan ${data['monto_acumulado_80']:,.0f} ({data['pct_monto_80']:.0f}% de ${data['total_monto']:,.0f}).",
        normal,
    ))
    elems.append(Spacer(1, 10))

    filas = []
    for c in data["clientes"]:
        filas.append([
            c["rank"], c["cliente"], f"${c['monto']:,.0f}", f"{c['pct']:.1f}%",
            f"{c['pct_acumulado']:.1f}%", "Sí" if c["es_clave"] else "",
        ])
    tabla(
        f"Clientes ordenados por venta — {data['anio_sel']}",
        ["#", "Cliente", "Monto", "%", "% acumulado", "Clave (80%)"],
        filas,
    )

    doc.build(elems)
    buffer.seek(0)
    return buffer


def build_pdf_report_presupuesto(ctx, user):
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=letter,
        topMargin=1.5 * cm, bottomMargin=1.5 * cm, leftMargin=1.5 * cm, rightMargin=1.5 * cm,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("TituloReporte", parent=styles["Title"], textColor=colors.HexColor("#3348a8"))
    h2_style = ParagraphStyle("H2Reporte", parent=styles["Heading2"], textColor=colors.HexColor("#4f5bd5"), spaceBefore=14)
    normal = styles["BodyText"]
    elems = []

    def tabla(titulo, headers, filas):
        elems.append(Paragraph(titulo, h2_style))
        if not filas:
            elems.append(Paragraph("Sin datos.", normal))
            elems.append(Spacer(1, 8))
            return
        t = Table([headers] + filas, repeatRows=1, hAlign="LEFT")
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4f5bd5")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#eef0fb")]),
        ]))
        elems.append(t)
        elems.append(Spacer(1, 10))

    scope = "Vista completa (todos los empleados)" if user.rol == "admin" else f"Ventas de {user.nombre or user.username}"
    elems.append(Paragraph("Smart-Ventas — Ventas vs presupuesto", title_style))
    elems.append(Paragraph(scope, normal))
    elems.append(Paragraph(f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')}", normal))
    elems.append(Spacer(1, 12))

    elems.append(Paragraph(f"Ventas reales {ctx['anio_sel']}", h2_style))
    elems.append(Paragraph(f"Total: ${ctx['total_real']:,.0f}", normal))
    if ctx.get("total_presupuesto"):
        elems.append(Paragraph(
            f"{ctx['cumplimiento']:.0f}% del presupuesto anual (${ctx['total_presupuesto']:,.0f})", normal
        ))
    if ctx.get("pct_anio_transcurrido"):
        elems.append(Paragraph(
            f"Vamos en {ctx['mes_actual_real_nombre']} ({ctx['pct_anio_transcurrido']}% del año transcurrido)", normal
        ))
    elems.append(Spacer(1, 10))

    tabla(
        f"Mes a mes — {ctx['anio_sel']}",
        ["Mes", "Venta real", "Presupuesto", "% cumplido"],
        [
            [
                m["mes_nombre"],
                f"${m['monto']:,.0f}" if m.get("tiene_venta_real") else "—",
                f"${m['presupuesto']:,.0f}" if m.get("presupuesto") else "—",
                f"{m['cumplimiento_pct']:.0f}%" if m.get("cumplimiento_pct") else "—",
            ]
            for m in ctx["meses_anio"]
        ],
    )

    if ctx.get("comparar_anio") and ctx.get("meses_comparacion"):
        if ctx["resumen_comparacion"].get("total_comparacion"):
            elems.append(Paragraph(
                f"{ctx['anio_sel']} vs {ctx['comparar_anio']}: "
                f"{ctx['resumen_comparacion']['variacion_total']:+.1f}% "
                f"(vs ${ctx['resumen_comparacion']['total_comparacion']:,.0f})",
                normal,
            ))
            elems.append(Spacer(1, 6))
        tabla(
            f"Mes a mes — {ctx['anio_sel']} vs {ctx['comparar_anio']}",
            ["Mes", ctx["anio_sel"], ctx["comparar_anio"], "Variación"],
            [
                [
                    m["mes_nombre"],
                    f"${m['monto_actual']:,.0f}",
                    f"${m['monto_comparacion']:,.0f}" if m.get("monto_comparacion") is not None else "—",
                    f"{m['variacion']:+.1f}%" if m.get("variacion") is not None else "—",
                ]
                for m in ctx["meses_comparacion"]
            ],
        )

    doc.build(elems)
    buffer.seek(0)
    return buffer


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5050))
    app.run(host="0.0.0.0", port=port, debug=True)
