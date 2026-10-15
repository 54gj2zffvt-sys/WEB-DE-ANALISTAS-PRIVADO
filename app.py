import os
import sqlite3
import unicodedata
from datetime import datetime
from functools import wraps

import pandas as pd
from flask import Flask, request, render_template, redirect, url_for, flash, abort
from flask_login import (
    LoginManager, UserMixin, login_user, logout_user,
    login_required, current_user,
)
from werkzeug.security import generate_password_hash, check_password_hash

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get("DATA_DIR", APP_DIR)
DB_PATH = os.path.join(DATA_DIR, "data.db")

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "cambia-esta-clave")
app.config["MAX_CONTENT_LENGTH"] = 15 * 1024 * 1024  # 15 MB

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
}


def normalize(s):
    s = str(s).strip().lower()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")
    s = s.replace("_", " ").replace("-", " ")
    s = "".join(s.split())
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


def find_header_row(file, max_scan_rows=15):
    """Muchos exports de ERP traen filas de título (empresa, fecha del reporte)
    antes de la fila real de encabezados. Buscamos la fila con más coincidencias
    con nuestros alias conocidos (fecha, cliente, producto, etc.)."""
    raw = pd.read_excel(file, header=None, nrows=max_scan_rows)
    best_row, best_score = 0, 0
    for i in range(len(raw)):
        celdas = [normalize(v) for v in raw.iloc[i].tolist() if pd.notna(v)]
        score = sum(1 for c in celdas if any(alias == c or (len(alias) > 3 and alias in c) for alias in ALL_ALIASES))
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
            numfact TEXT
        )"""
    )
    for col in ("bodega", "categoria", "cantidad_litros", "vendedor", "numfact"):
        try:
            conn.execute(f"ALTER TABLE ventas ADD COLUMN {col} TEXT")
        except sqlite3.OperationalError:
            pass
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
    vendedor_filter = current_user.username if current_user.rol != "admin" else None
    data = build_dashboard_data(bodega_sel, vendedor_filter)
    conn = get_conn()
    if current_user.rol == "admin":
        lotes = conn.execute("SELECT * FROM lotes ORDER BY id DESC LIMIT 15").fetchall()
    else:
        lotes = conn.execute(
            "SELECT * FROM lotes WHERE uploaded_by = ? ORDER BY id DESC LIMIT 15",
            (current_user.username,),
        ).fetchall()
    conn.close()
    return render_template("index.html", data=data, lotes=lotes, bodega_sel=bodega_sel)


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

    work = pd.DataFrame(
        {
            "fecha": pd.to_datetime(df[mapping["fecha"]], errors="coerce"),
            "cliente": df[mapping["cliente"]].astype(str).str.strip(),
            "producto": df[mapping["producto"]].astype(str).str.strip(),
            "cantidad": pd.to_numeric(df[mapping["cantidad"]], errors="coerce").fillna(0),
            "monto": pd.to_numeric(df[mapping["monto"]], errors="coerce").fillna(0),
            "bodega": df[mapping["bodega"]].astype(str).str.strip() if mapping.get("bodega") else "",
            "categoria": df[mapping["categoria"]].astype(str).str.strip() if mapping.get("categoria") else "",
            "vendedor": df[mapping["vendedor"]].astype(str).str.strip() if mapping.get("vendedor") else "",
            "numfact": df[mapping["numfact"]].astype(str).str.strip() if mapping.get("numfact") else "",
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
        )
        for r in work.itertuples(index=False)
    ]
    cur.executemany(
        "INSERT INTO ventas (lote_id, fecha, anio_mes, cliente, producto, cantidad, monto, bodega, categoria, "
        "cantidad_litros, vendedor, numfact) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        rows,
    )
    conn.commit()
    conn.close()

    flash(f"Se cargaron {len(work)} filas de '{file.filename}' correctamente.", "ok")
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
    conn.execute("DELETE FROM ventas WHERE vendedor = ?", (current_user.username,))
    conn.execute("DELETE FROM lotes WHERE uploaded_by = ?", (current_user.username,))
    conn.commit()
    conn.close()
    flash("Se borraron tus datos cargados.", "ok")
    return redirect(url_for("index"))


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


def build_dashboard_data(bodega_sel=None, vendedor_filter=None):
    conn = get_conn()
    df_all = pd.read_sql_query("SELECT * FROM ventas", conn)
    conn.close()

    if df_all.empty:
        return None

    if vendedor_filter:
        df_all = df_all[df_all["vendedor"].str.strip().str.lower() == vendedor_filter.strip().lower()]
        if df_all.empty:
            return None

    bodegas_disponibles = sorted(b for b in df_all["bodega"].unique() if b)

    df = df_all[df_all["bodega"] == bodega_sel] if bodega_sel else df_all
    if df.empty:
        return None

    meses_ordenados = sorted(df["anio_mes"].unique())
    mes_actual = meses_ordenados[-1]
    mes_anterior = meses_ordenados[-2] if len(meses_ordenados) > 1 else None

    df_actual = df[df["anio_mes"] == mes_actual]
    df_anterior = df[df["anio_mes"] == mes_anterior] if mes_anterior else pd.DataFrame(columns=df.columns)
    df_historico = df[df["anio_mes"] != mes_actual]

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
    compras_col = ("numfact", "nunique") if hay_numfact else ("fecha", "count")
    top_clientes = (
        df_actual.groupby("cliente")
        .agg(monto=("monto", "sum"), compras=compras_col)
        .sort_values("monto", ascending=False)
        .head(10)
        .reset_index()
    )
    top_categorias = pd.DataFrame()
    if df_actual["categoria"].astype(bool).any():
        top_categorias = (
            df_actual[df_actual["categoria"] != ""]
            .groupby("categoria")
            .agg(monto=("monto", "sum"), cantidad=("cantidad", "sum"))
            .sort_values("monto", ascending=False)
            .head(10)
            .reset_index()
        )

    clientes_mes_actual = set(df_actual["cliente"].unique())
    clientes_historicos = set(df_historico["cliente"].unique())
    clientes_nuevos = clientes_mes_actual - clientes_historicos

    clientes_inactivos_set = clientes_historicos - clientes_mes_actual
    valor_hist_cliente = (
        df_historico[df_historico["cliente"].isin(clientes_inactivos_set)]
        .groupby("cliente")["monto"]
        .sum()
        .sort_values(ascending=False)
    )
    clientes_inactivos = [
        {"cliente": c, "monto_historico": round(v, 2)}
        for c, v in valor_hist_cliente.items()
    ][:15]

    transacciones_col = ("numfact", "nunique") if hay_numfact else ("fecha", "count")
    resumen_mensual = (
        df.groupby("anio_mes")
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

    total_general = df["monto"].sum()
    top3_productos_monto = top_productos["monto"].head(3).sum() if not top_productos.empty else 0
    concentracion_productos = (top3_productos_monto / total_mes * 100) if total_mes else 0

    top5_clientes_monto = top_clientes["monto"].head(5).sum() if not top_clientes.empty else 0
    concentracion_clientes = (top5_clientes_monto / total_mes * 100) if total_mes else 0

    tendencia_productos = []
    if mes_anterior:
        piv = (
            df[df["anio_mes"].isin([mes_anterior, mes_actual])]
            .groupby(["producto", "anio_mes"])["monto"]
            .sum()
            .unstack(fill_value=0)
        )
        if mes_actual in piv.columns and mes_anterior in piv.columns:
            piv["delta"] = piv[mes_actual] - piv[mes_anterior]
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
        mes_actual=mes_actual,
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
        "total_mes": round(total_mes, 2),
        "total_general": round(total_general, 2),
        "hay_litros": bool(hay_litros),
        "hay_numfact": hay_numfact,
        "total_litros_mes": round(df_actual["cantidad_litros"].sum(), 1),
        "crecimiento": round(crecimiento, 1) if crecimiento is not None else None,
        "top_productos": top_productos.round(2).to_dict("records"),
        "top_clientes": top_clientes.round(2).to_dict("records"),
        "top_categorias": top_categorias.round(2).to_dict("records") if not top_categorias.empty else [],
        "clientes_inactivos": clientes_inactivos,
        "clientes_nuevos": sorted(clientes_nuevos),
        "resumen_mensual": resumen_mensual.round(2).to_dict("records"),
        "concentracion_productos": round(concentracion_productos, 1),
        "concentracion_clientes": round(concentracion_clientes, 1),
        "tendencia_productos": tendencia_productos,
        "insights": insights,
        "n_clientes_mes": len(clientes_mes_actual),
        "n_productos_mes": df_actual["producto"].nunique(),
        "bodegas_disponibles": bodegas_disponibles,
    }


def build_insights(**k):
    insights = []

    if k["crecimiento"] is not None:
        if k["crecimiento"] >= 0:
            insights.append(
                f"Las ventas de {k['mes_actual']} subieron {k['crecimiento']:.1f}% respecto al mes anterior."
            )
        else:
            insights.append(
                f"Las ventas de {k['mes_actual']} cayeron {abs(k['crecimiento']):.1f}% respecto al mes anterior. "
                "Vale la pena revisar qué pasó este mes."
            )

    if k["concentracion_productos"] >= 60 and not k["top_productos"].empty:
        nombres = ", ".join(k["top_productos"]["producto"].head(3).tolist())
        insights.append(
            f"Alta concentración: el {k['concentracion_productos']:.0f}% de las ventas del mes depende de solo "
            f"3 productos ({nombres}). Si alguno falla o se agota, el impacto en ventas sería grande."
        )

    if k["concentracion_clientes"] >= 50 and not k["top_clientes"].empty:
        nombres = ", ".join(k["top_clientes"]["cliente"].head(3).tolist())
        insights.append(
            f"Dependencia de pocos clientes: el {k['concentracion_clientes']:.0f}% de las ventas del mes viene de "
            f"tus 5 clientes principales (encabezados por {nombres}). Conviene cuidarlos y a la vez diversificar la cartera."
        )

    if k["clientes_inactivos"]:
        top_perdidos = ", ".join(c["cliente"] for c in k["clientes_inactivos"][:3])
        insights.append(
            f"{len(k['clientes_inactivos'])} clientes que compraban antes no compraron este mes, entre ellos "
            f"{top_perdidos}. Un recordatorio o seguimiento comercial podría recuperarlos."
        )

    if k["clientes_nuevos"]:
        insights.append(
            f"Este mes llegaron {len(k['clientes_nuevos'])} clientes nuevos. Vale la pena identificar cómo te encontraron "
            "para repetir ese canal."
        )

    tp = k["tendencia_productos"]
    if tp:
        if tp.get("declive"):
            nombres = ", ".join(p["producto"] for p in tp["declive"][:3])
            insights.append(f"Productos que más bajaron vs el mes anterior: {nombres}.")
        if tp.get("alza"):
            nombres = ", ".join(p["producto"] for p in tp["alza"][:3])
            insights.append(f"Productos que más subieron vs el mes anterior: {nombres}.")

    resumen = k["resumen_mensual"]
    if len(resumen) >= 3:
        mejor = resumen.loc[resumen["monto"].idxmax()]
        peor = resumen.loc[resumen["monto"].idxmin()]
        insights.append(
            f"En lo que va del histórico cargado, el mejor mes fue {mejor['anio_mes']} (${mejor['monto']:,.0f}) "
            f"y el más flojo {peor['anio_mes']} (${peor['monto']:,.0f})."
        )

    if not insights:
        insights.append("Sube al menos dos meses de datos para empezar a ver tendencias y comparativas más ricas.")

    return insights


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5050))
    app.run(host="0.0.0.0", port=port, debug=True)
