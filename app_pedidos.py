# app.py
# -*- coding: utf-8 -*-
"""
App de Pedidos e Inventario (Python + Streamlit)

Incluye:
- Códigos automáticos (Cliente, Categoría, Producto, Pedido)
- Precios de productos con IGV (18%) y cálculo automático de precio sin IGV
- Pedidos con desglose: Subtotal (sin IGV), IGV 18%, Delivery y Total
- Formas de pago: Efectivo, Yape, Plin, Transferencia, POS
- Control de stock (ajustes manuales + descuento por pedidos)
- Edición y eliminación de Clientes, Categorías y Productos
- Reportes a Excel y PDF (reportlab)
- Botón para imprimir PDF por pedido
- Botón de Backup de la base de datos (.db)
- Logo en sidebar si existe `logo.png`
- Colores personalizados (CSS simple)

Requisitos e instalación:
    pip install streamlit pandas reportlab pillow openpyxl xlsxwriter
    streamlit run app.py

La app crea automáticamente la base de datos 'datos.db' y la carpeta 'uploads'.
"""

import os
import io
import shutil
import sqlite3
from datetime import datetime, date
from typing import List, Tuple, Optional

import streamlit as st
import pandas as pd
from PIL import Image

# --- PDF (opcional) ---
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.pdfgen import canvas
    from reportlab.platypus import (
        Table, TableStyle, SimpleDocTemplate, Paragraph, Spacer
    )
    from reportlab.lib.styles import getSampleStyleSheet
    REPORTLAB_OK = True
except Exception:
    REPORTLAB_OK = False

DB_PATH = "datos.db"
UPLOAD_DIR = "uploads"
os.makedirs(UPLOAD_DIR, exist_ok=True)

# ------------------------- DB -------------------------

def get_conn():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn

conn = get_conn()

SCHEMA_SQL = r"""
CREATE TABLE IF NOT EXISTS categorias (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    codigo TEXT UNIQUE,
    nombre TEXT UNIQUE NOT NULL,
    descripcion TEXT
);

CREATE TABLE IF NOT EXISTS productos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    codigo TEXT UNIQUE,
    nombre TEXT NOT NULL,
    categoria_id INTEGER,
    precio_con_igv REAL NOT NULL DEFAULT 0,
    precio_sin_igv REAL NOT NULL DEFAULT 0,
    inventario INTEGER NOT NULL DEFAULT 0,
    observaciones TEXT,
    foto_path TEXT,
    FOREIGN KEY(categoria_id) REFERENCES categorias(id)
);

CREATE TABLE IF NOT EXISTS clientes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    codigo TEXT UNIQUE,
    nombre TEXT NOT NULL,
    telefono TEXT,
    email TEXT,
    direccion TEXT,
    dni TEXT,
    ruc TEXT,
    razon_social TEXT
);

CREATE TABLE IF NOT EXISTS pedidos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    codigo TEXT UNIQUE,
    cliente_id INTEGER NOT NULL,
    fecha TEXT NOT NULL,
    delivery REAL NOT NULL DEFAULT 0,
    forma_pago TEXT,
    subtotal REAL NOT NULL DEFAULT 0, -- sin IGV
    igv REAL NOT NULL DEFAULT 0,
    total REAL NOT NULL DEFAULT 0,
    observaciones TEXT,
    FOREIGN KEY(cliente_id) REFERENCES clientes(id)
);

CREATE TABLE IF NOT EXISTS pedido_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    pedido_id INTEGER NOT NULL,
    producto_id INTEGER NOT NULL,
    cantidad INTEGER NOT NULL,
    precio_unitario_con_igv REAL NOT NULL,
    precio_unitario_sin_igv REAL NOT NULL,
    subtotal_con_igv REAL NOT NULL,
    subtotal_sin_igv REAL NOT NULL,
    FOREIGN KEY(pedido_id) REFERENCES pedidos(id) ON DELETE CASCADE,
    FOREIGN KEY(producto_id) REFERENCES productos(id)
);

CREATE TABLE IF NOT EXISTS stock_movimientos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    producto_id INTEGER NOT NULL,
    fecha TEXT NOT NULL,
    tipo TEXT NOT NULL,            -- 'entrada' o 'salida'
    cantidad INTEGER NOT NULL,
    referencia TEXT,
    FOREIGN KEY(producto_id) REFERENCES productos(id)
);
"""

with conn:
    conn.executescript(SCHEMA_SQL)

# Añadir columnas que puedan faltar en bases existentes (sin UNIQUE para evitar errores)

def ensure_column(table: str, col: str, ddl_type: str):
    cur = conn.execute(f"PRAGMA table_info({table})")
    cols = [r[1] for r in cur.fetchall()]
    if col not in cols:
        with conn:
            conn.execute(f"ALTER TABLE {table} ADD COLUMN {col} {ddl_type}")

ensure_column("categorias", "codigo", "TEXT")
ensure_column("productos", "precio_con_igv", "REAL NOT NULL DEFAULT 0")
ensure_column("productos", "precio_sin_igv", "REAL NOT NULL DEFAULT 0")

# ------------------------- UTIL -------------------------

def moneda(v: float) -> str:
    try:
        return f"S/ {v:,.2f}"
    except Exception:
        return f"S/ {v}"

IGV_RATE = 0.18

def generar_codigo(tabla: str, prefijo: str) -> str:
    # Genera código secuencial simple por tabla
    cur = conn.execute(f"SELECT COUNT(*) FROM {tabla}")
    n = (cur.fetchone() or [0])[0] + 1
    # Para pedidos añadimos fecha
    if tabla == "pedidos":
        return f"{prefijo}{datetime.now().strftime('%Y%m%d')}-{n:04d}"
    return f"{prefijo}{n:05d}"

def guardar_imagen(file) -> Optional[str]:
    if not file:
        return None
    fname = f"{datetime.now().strftime('%Y%m%d%H%M%S')}_{file.name}"
    fpath = os.path.join(UPLOAD_DIR, fname)
    with open(fpath, "wb") as f:
        f.write(file.read())
    return fpath

def backup_db() -> str:
    os.makedirs("backups", exist_ok=True)
    dst = os.path.join("backups", f"datos_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db")
    shutil.copy(DB_PATH, dst)
    return dst

# ------------------------- QUERIES DE NEGOCIO -------------------------
# CATEGORÍAS

def crear_categoria(nombre: str, descripcion: str = ""):
    codigo = generar_codigo("categorias", "CAT")
    with conn:
        conn.execute(
            "INSERT OR IGNORE INTO categorias(codigo, nombre, descripcion) VALUES (?,?,?)",
            (codigo, nombre.strip(), descripcion.strip()),
        )


def actualizar_categoria(cid: int, nombre: str, descripcion: str):
    with conn:
        conn.execute(
            "UPDATE categorias SET nombre=?, descripcion=? WHERE id=?",
            (nombre.strip(), descripcion.strip(), cid),
        )


def eliminar_categoria(cid: int):
    with conn:
        conn.execute("DELETE FROM categorias WHERE id=?", (cid,))


def listar_categorias_df() -> pd.DataFrame:
    return pd.read_sql_query(
        "SELECT id, codigo, nombre, descripcion FROM categorias ORDER BY nombre",
        conn,
    )

# PRODUCTOS

def crear_producto(nombre: str, categoria_id: Optional[int], precio_con_igv: float,
                   inventario: int, observaciones: str, foto_path: Optional[str]):
    codigo = generar_codigo("productos", "PROD")
    precio_sin_igv = round(precio_con_igv / (1 + IGV_RATE), 2)
    with conn:
        conn.execute(
            """
            INSERT INTO productos(codigo,nombre,categoria_id,precio_con_igv,precio_sin_igv,inventario,observaciones,foto_path)
            VALUES (?,?,?,?,?,?,?,?)
            """,
            (
                codigo,
                nombre.strip(),
                categoria_id,
                float(precio_con_igv),
                float(precio_sin_igv),
                int(inventario),
                observaciones.strip(),
                foto_path,
            ),
        )


def actualizar_producto(pid: int, **kwargs):
    campos, valores = [], []
    for k, v in kwargs.items():
        campos.append(f"{k}=?")
        valores.append(v)
    valores.append(pid)
    with conn:
        conn.execute(f"UPDATE productos SET {', '.join(campos)} WHERE id = ?", valores)


def eliminar_producto(pid: int):
    with conn:
        conn.execute("DELETE FROM productos WHERE id=?", (pid,))


def listar_productos_df() -> pd.DataFrame:
    q = (
        "SELECT p.id, p.codigo, p.nombre, c.nombre AS categoria, p.precio_con_igv, p.precio_sin_igv, "
        "p.inventario, p.observaciones, p.foto_path, p.categoria_id "
        "FROM productos p LEFT JOIN categorias c ON p.categoria_id = c.id ORDER BY p.nombre"
    )
    return pd.read_sql_query(q, conn)


def ajustar_stock(producto_id: int, cantidad: int, tipo: str, referencia: str = ""):
    with conn:
        cur = conn.execute("SELECT inventario FROM productos WHERE id=?", (producto_id,))
        row = cur.fetchone()
        if not row:
            raise ValueError("Producto no encontrado")
        inv = int(row[0])
        nuevo = inv + (cantidad if tipo == "entrada" else -cantidad)
        if nuevo < 0:
            raise ValueError("Inventario insuficiente")
        conn.execute("UPDATE productos SET inventario=? WHERE id=?", (nuevo, producto_id))
        conn.execute(
            "INSERT INTO stock_movimientos(producto_id, fecha, tipo, cantidad, referencia) VALUES (?,?,?,?,?)",
            (producto_id, datetime.now().isoformat(timespec="seconds"), tipo, int(cantidad), referencia),
        )

# CLIENTES

def crear_cliente(nombre: str, telefono: str, email: str, direccion: str, dni: str, ruc: str, razon_social: str):
    codigo = generar_codigo("clientes", "CLI")
    with conn:
        conn.execute(
            """
            INSERT INTO clientes(codigo, nombre, telefono, email, direccion, dni, ruc, razon_social)
            VALUES (?,?,?,?,?,?,?,?)
            """,
            (
                codigo,
                nombre.strip(),
                telefono.strip(),
                email.strip(),
                direccion.strip(),
                dni.strip(),
                ruc.strip(),
                razon_social.strip(),
            ),
        )


def actualizar_cliente(cid: int, **kwargs):
    campos, valores = [], []
    for k, v in kwargs.items():
        campos.append(f"{k}=?")
        valores.append(v)
    valores.append(cid)
    with conn:
        conn.execute(f"UPDATE clientes SET {', '.join(campos)} WHERE id = ?", valores)


def eliminar_cliente(cid: int):
    with conn:
        conn.execute("DELETE FROM clientes WHERE id=?", (cid,))


def listar_clientes_df() -> pd.DataFrame:
    return pd.read_sql_query(
        "SELECT id, codigo, nombre, telefono, email, direccion, dni, ruc, razon_social FROM clientes ORDER BY nombre",
        conn,
    )

# PEDIDOS

def crear_pedido(cliente_id: int, items: List[Tuple[int, int]], delivery: float, forma_pago: str, observaciones: str = "") -> int:
    """
    items: lista de (producto_id, cantidad)
    """
    with conn:
        subtotal = 0.0
        cache = {}
        for pid, cant in items:
            cur = conn.execute(
                "SELECT precio_con_igv, precio_sin_igv, inventario, nombre FROM productos WHERE id=?",
                (pid,),
            )
            row = cur.fetchone()
            if not row:
                raise ValueError("Producto no encontrado")
            p_con_igv, p_sin_igv, inv, nombre = row
            if inv < cant:
                raise ValueError(f"Stock insuficiente para {nombre} (disp {inv}, sol {cant})")
            cache[pid] = (float(p_con_igv), float(p_sin_igv))
            subtotal += float(p_sin_igv) * int(cant)

        igv = round(subtotal * IGV_RATE, 2)
        total = round(subtotal + igv + float(delivery), 2)

        codigo = generar_codigo("pedidos", "PED")
        cur = conn.execute(
            """
            INSERT INTO pedidos(codigo, cliente_id, fecha, delivery, forma_pago, subtotal, igv, total, observaciones)
            VALUES (?,?,?,?,?,?,?,?,?)
            """,
            (
                codigo,
                cliente_id,
                datetime.now().isoformat(timespec="seconds"),
                float(delivery),
                forma_pago,
                float(subtotal),
                float(igv),
                float(total),
                observaciones.strip(),
            ),
        )
        pedido_id = cur.lastrowid

        for pid, cant in items:
            pc_igv, ps_igv = cache[pid]
            sub_con = pc_igv * int(cant)
            sub_sin = ps_igv * int(cant)
            conn.execute(
                """
                INSERT INTO pedido_items(pedido_id, producto_id, cantidad, precio_unitario_con_igv, precio_unitario_sin_igv, subtotal_con_igv, subtotal_sin_igv)
                VALUES (?,?,?,?,?,?,?)
                """,
                (
                    pedido_id,
                    pid,
                    int(cant),
                    float(pc_igv),
                    float(ps_igv),
                    float(sub_con),
                    float(sub_sin),
                ),
            )
            ajustar_stock(pid, int(cant), tipo="salida", referencia=f"Pedido {codigo}")

        return pedido_id


def listar_pedidos_df(fecha_desde: Optional[date] = None, fecha_hasta: Optional[date] = None) -> pd.DataFrame:
    q = (
        "SELECT pe.id, pe.codigo, pe.fecha, cl.nombre AS cliente, cl.codigo AS codigo_cliente, pe.subtotal, pe.igv, pe.delivery, pe.total, pe.forma_pago, pe.observaciones "
        "FROM pedidos pe JOIN clientes cl ON pe.cliente_id = cl.id"
    )
    params = []
    if fecha_desde and fecha_hasta:
        q += " WHERE date(pe.fecha) BETWEEN ? AND ?"
        params += [str(fecha_desde), str(fecha_hasta)]
    q += " ORDER BY pe.fecha DESC"
    return pd.read_sql_query(q, conn, params=params)


def items_de_pedido_df(pedido_id: int) -> pd.DataFrame:
    q = (
        "SELECT it.id, pr.codigo, pr.nombre, it.cantidad, it.precio_unitario_sin_igv, it.precio_unitario_con_igv, it.subtotal_sin_igv, it.subtotal_con_igv "
        "FROM pedido_items it JOIN productos pr ON it.producto_id = pr.id WHERE it.pedido_id = ?"
    )
    return pd.read_sql_query(q, conn, params=(pedido_id,))

# ------------------------- UI -------------------------

st.set_page_config(page_title="Sistema de pedidos Dulce Mordida", page_icon="📦", layout="wide")

# Estilos y logo
st.markdown(
    """
<style>
.stApp {background-color:#f6f8fb}
h1,h2,h3 {color:#1e3a8a}
.stButton>button {background:#2563eb;color:white;border-radius:8px}
[data-testid="stSidebar"] h1, [data-testid="stSidebar"] h2 {color:#1e3a8a}
</style>
""",
    unsafe_allow_html=True,
)

if os.path.exists("logo.png"):
    st.sidebar.image("logo.png", use_container_width=True)

menu = st.sidebar.radio(
    "Navegación",
    [
        "Dashboard",
        "Pedidos",
        "Clientes",
        "Productos",
        "Categorías",
        "Reportes",
        "Configuración",
    ],
)

st.title("📦 Sistema de pedidos Dulce Mordida")
st.caption("Versión 1.3 con reportes.")

# --------- DASHBOARD ---------
if menu == "Dashboard":
    st.subheader("Resumen del día")
    hoy = date.today()
    df_hoy = listar_pedidos_df(hoy, hoy)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Pedidos hoy", len(df_hoy))
    c2.metric("Subtotal hoy", moneda(df_hoy["subtotal"].sum() if not df_hoy.empty else 0))
    c3.metric("IGV hoy", moneda(df_hoy["igv"].sum() if not df_hoy.empty else 0))
    c4.metric("Total hoy", moneda(df_hoy["total"].sum() if not df_hoy.empty else 0))

    st.markdown("### Pedidos recientes")
    st.dataframe(df_hoy)

    st.markdown("### Top 10 productos (histórico)")
    q = (
        "SELECT pr.nombre AS producto, SUM(it.cantidad) AS unidades "
        "FROM pedido_items it JOIN productos pr ON it.producto_id = pr.id "
        "GROUP BY pr.id ORDER BY unidades DESC LIMIT 10"
    )
    df_top = pd.read_sql_query(q, conn)
    if df_top.empty:
        st.info("Aún no hay ventas registradas.")
    else:
        st.dataframe(df_top)
        st.bar_chart(df_top.set_index("producto"))

# --------- CATEGORÍAS ---------
elif menu == "Categorías":
    st.subheader("Categorías (Familias)")
    tabs = st.tabs(["➕ Nueva", "📋 Listado / Editar / Eliminar"])

    with tabs[0]:
        with st.form("form_cat"):
            c1, c2 = st.columns([2, 3])
            nombre = c1.text_input("Nombre de la categoría")
            descripcion = c2.text_input("Descripción")
            if st.form_submit_button("Guardar categoría"):
                if not nombre.strip():
                    st.warning("Ingrese un nombre")
                else:
                    crear_categoria(nombre, descripcion)
                    st.success("Categoría creada (o ya existía por nombre).")

    with tabs[1]:
        dfc = listar_categorias_df()
        if dfc.empty:
            st.info("No hay categorías.")
        else:
            st.dataframe(dfc)
            sel = st.selectbox("Selecciona para editar/eliminar", dfc.apply(lambda r: f"{r['nombre']} (#{r['codigo']})", axis=1))
            row = dfc[dfc.apply(lambda r: f"{r['nombre']} (#{r['codigo']})" == sel, axis=1)].iloc[0]
            nn = st.text_input("Nombre", value=row["nombre"])
            dd = st.text_input("Descripción", value=row["descripcion"] or "")
            c1, c2 = st.columns(2)
            if c1.button("💾 Actualizar", key="upd_cat"):
                try:
                    actualizar_categoria(int(row["id"]), nn, dd)
                    st.success("Actualizado")
                except Exception as e:
                    st.error(str(e))
            if c2.button("🗑️ Eliminar", key="del_cat"):
                try:
                    eliminar_categoria(int(row["id"]))
                    st.success("Eliminado")
                except Exception as e:
                    st.error(str(e))

# --------- PRODUCTOS ---------
elif menu == "Productos":
    st.subheader("Productos")
    tabs = st.tabs(["➕ Nuevo", "📋 Listado / Editar / Eliminar", "⚖️ Ajuste de stock"])

    # Nuevo
    with tabs[0]:
        cats = listar_categorias_df()
        with st.form("form_prod"):
            c1, c2, c3 = st.columns([2, 2, 2])
            nombre = c1.text_input("Nombre")
            categoria = c2.selectbox("Categoría", ["—"] + cats["nombre"].tolist())
            precio_con_igv = c3.number_input("Precio con IGV (S/)", min_value=0.0, step=0.1, format="%.2f")
            inventario = st.number_input("Inventario inicial", min_value=0, step=1)
            observ = st.text_area("Observaciones", height=80)
            foto = st.file_uploader("Foto del producto", type=["png", "jpg", "jpeg", "webp"])
            if st.form_submit_button("Guardar producto"):
                cat_id = None
                if categoria != "—":
                    row = cats[cats["nombre"] == categoria]
                    if not row.empty:
                        cat_id = int(row.iloc[0]["id"])
                foto_path = guardar_imagen(foto) if foto else None
                try:
                    crear_producto(nombre, cat_id, precio_con_igv, inventario, observ, foto_path)
                    st.success("Producto creado")
                except Exception as e:
                    st.error(str(e))

    # Listado / Editar / Eliminar
    with tabs[1]:
        dfp = listar_productos_df()
        if dfp.empty:
            st.info("No hay productos.")
        else:
            busc = st.text_input("Buscar por código o nombre")
            cat_filter = st.selectbox(
                "Filtrar por categoría", ["Todas"] + sorted(dfp["categoria"].dropna().unique().tolist())
            )
            if busc.strip():
                dfp = dfp[
                    dfp["codigo"].str.contains(busc, case=False)
                    | dfp["nombre"].str.contains(busc, case=False)
                ]
            if cat_filter != "Todas":
                dfp = dfp[dfp["categoria"] == cat_filter]
            st.dataframe(dfp.drop(columns=["categoria_id"]))

            sel = st.selectbox(
                "Selecciona para editar/eliminar",
                dfp.apply(lambda r: f"{r['nombre']} (#{r['codigo']})", axis=1).tolist(),
            )
            prow = dfp[dfp.apply(lambda r: f"{r['nombre']} (#{r['codigo']})" == sel, axis=1)].iloc[0]
            c1, c2, c3 = st.columns(3)
            nname = c1.text_input("Nombre", value=prow["nombre"]) 
            ncat = c2.selectbox(
                "Categoría",
                ["—"] + cats["nombre"].tolist(),
                index=(1 + cats["nombre"].tolist().index(prow["categoria"]) if pd.notna(prow["categoria"]) else 0),
            )
            nprice = c3.number_input("Precio con IGV (S/)", min_value=0.0, step=0.1, value=float(prow["precio_con_igv"]))
            ninv = st.number_input("Inventario", min_value=0, step=1, value=int(prow["inventario"]))
            nobsv = st.text_area("Observaciones", value=prow["observaciones"] or "")
            nfoto = st.file_uploader("Actualizar foto (opcional)", type=["png","jpg","jpeg","webp"], key="foto_upd")

            cA, cB = st.columns(2)
            if cA.button("💾 Actualizar producto"):
                setvals = {
                    "nombre": nname.strip(),
                    "categoria_id": None,
                    "precio_con_igv": float(nprice),
                    "precio_sin_igv": round(float(nprice) / (1 + IGV_RATE), 2),
                    "inventario": int(ninv),
                    "observaciones": nobsv.strip(),
                }
                if ncat != "—":
                    row = cats[cats["nombre"] == ncat]
                    if not row.empty:
                        setvals["categoria_id"] = int(row.iloc[0]["id"])
                if nfoto:
                    setvals["foto_path"] = guardar_imagen(nfoto)
                try:
                    actualizar_producto(int(prow["id"]), **setvals)
                    st.success("Actualizado")
                except Exception as e:
                    st.error(str(e))

            if cB.button("🗑️ Eliminar producto"):
                try:
                    eliminar_producto(int(prow["id"]))
                    st.success("Eliminado")
                except Exception as e:
                    st.error(str(e))

    # Ajuste de stock
    with tabs[2]:
        dfp = listar_productos_df()
        if dfp.empty:
            st.info("No hay productos.")
        else:
            pnames = dfp.apply(lambda r: f"{r['nombre']} (#{r['codigo']})", axis=1).tolist()
            sel = st.selectbox("Producto", pnames)
            prow = dfp[dfp.apply(lambda r: f"{r['nombre']} (#{r['codigo']})" == sel, axis=1)].iloc[0]
            st.write(f"Inventario actual: **{int(prow['inventario'])}**")
            tipo = st.radio("Tipo de movimiento", ["entrada", "salida"], horizontal=True)
            cant = st.number_input("Cantidad", min_value=1, step=1)
            ref = st.text_input("Referencia")
            if st.button("Aplicar"):
                try:
                    ajustar_stock(int(prow["id"]), int(cant), tipo=tipo, referencia=ref)
                    st.success("Movimiento registrado")
                except Exception as e:
                    st.error(str(e))

# --------- CLIENTES ---------
elif menu == "Clientes":
    st.subheader("Clientes")
    tabs = st.tabs(["➕ Nuevo", "📋 Listado / Editar / Eliminar"])

    with tabs[0]:
        with st.form("form_cliente"):
            c1, c2 = st.columns([2, 2])
            nombre = c1.text_input("Nombre completo / Razón social")
            telefono = c2.text_input("Teléfono")
            email = st.text_input("Email")
            direccion = st.text_input("Dirección")
            c3, c4, c5 = st.columns(3)
            dni = c3.text_input("DNI (persona natural)")
            ruc = c4.text_input("RUC (empresa)")
            razon_social = c5.text_input("Razón social (si aplica)")
            if st.form_submit_button("Guardar cliente"):
                if not nombre.strip():
                    st.warning("El nombre es obligatorio")
                else:
                    try:
                        crear_cliente(nombre, telefono, email, direccion, dni, ruc, razon_social)
                        st.success("Cliente creado")
                    except Exception as e:
                        st.error(str(e))

    with tabs[1]:
        dfc = listar_clientes_df()
        if dfc.empty:
            st.info("No hay clientes.")
        else:
            busc = st.text_input("Buscar por código, nombre o RUC/DNI")
            if busc.strip():
                dfc = dfc[
                    dfc["codigo"].str.contains(busc, case=False)
                    | dfc["nombre"].str.contains(busc, case=False)
                    | dfc["dni"].fillna("").str.contains(busc, case=False)
                    | dfc["ruc"].fillna("").str.contains(busc, case=False)
                ]
            st.dataframe(dfc)

            sel = st.selectbox(
                "Selecciona para editar/eliminar",
                dfc.apply(lambda r: f"{r['nombre']} (#{r['codigo']})", axis=1).tolist(),
            )
            crow = dfc[dfc.apply(lambda r: f"{r['nombre']} (#{r['codigo']})" == sel, axis=1)].iloc[0]
            nnom = st.text_input("Nombre", value=crow["nombre"]) 
            ntel, nmail = st.columns(2)
            tel = ntel.text_input("Teléfono", value=crow["telefono"] or "")
            mail = nmail.text_input("Email", value=crow["email"] or "")
            dirr = st.text_input("Dirección", value=crow["direccion"] or "")
            c3, c4, c5 = st.columns(3)
            ndni = c3.text_input("DNI", value=crow["dni"] or "")
            nruc = c4.text_input("RUC", value=crow["ruc"] or "")
            nraz = c5.text_input("Razón social", value=crow["razon_social"] or "")
            cA, cB = st.columns(2)
            if cA.button("💾 Actualizar cliente"):
                try:
                    actualizar_cliente(
                        int(crow["id"]),
                        nombre=nnom.strip(),
                        telefono=tel.strip(),
                        email=mail.strip(),
                        direccion=dirr.strip(),
                        dni=ndni.strip(),
                        ruc=nruc.strip(),
                        razon_social=nraz.strip(),
                    )
                    st.success("Actualizado")
                except Exception as e:
                    st.error(str(e))
            if cB.button("🗑️ Eliminar cliente"):
                try:
                    eliminar_cliente(int(crow["id"]))
                    st.success("Eliminado")
                except Exception as e:
                    st.error(str(e))

# --------- PEDIDOS ---------
elif menu == "Pedidos":
    st.subheader("Registrar pedido")
    dfc = listar_clientes_df()
    dfp = listar_productos_df()
    if dfc.empty:
        st.info("Primero registre clientes.")
    elif dfp.empty:
        st.info("Primero registre productos.")
    else:
        cliente_sel = st.selectbox(
            "Cliente",
            dfc.apply(lambda r: f"{r['nombre']} (#{r['codigo']})", axis=1).tolist(),
        )
        cli_row = dfc[dfc.apply(lambda r: f"{r['nombre']} (#{r['codigo']})" == cliente_sel, axis=1)].iloc[0]
        forma_pago = st.selectbox("Forma de pago", ["Efectivo", "Yape", "Plin", "Transferencia", "POS"])
        delivery = st.number_input("Costo delivery (S/)", min_value=0.0, step=0.5, format="%.2f")
        obs = st.text_area("Observaciones")

        st.markdown("#### Productos del pedido")
        prod_options = dfp.apply(lambda r: f"{r['nombre']} (#{r['codigo']})", axis=1).tolist()
        if "pedido_rows" not in st.session_state:
            st.session_state.pedido_rows = [
                {"Producto": prod_options[0] if prod_options else "", "Cantidad": 1},
            ]
        to_remove = []
        for i, row in enumerate(st.session_state.pedido_rows):
            colp, colc, colrm = st.columns([4, 1, 0.7])
            row["Producto"] = colp.selectbox(
                f"Producto {i+1}",
                prod_options,
                index=prod_options.index(row["Producto"]) if row["Producto"] in prod_options else 0,
                key=f"prod_{i}",
            )
            row["Cantidad"] = int(colc.number_input(
                f"Cant. {i+1}", min_value=1, value=int(row["Cantidad"]), step=1, key=f"cant_{i}"
            ))
            if colrm.button("🗑️", key=f"rm_{i}"):
                to_remove.append(i)
        for idx in sorted(to_remove, reverse=True):
            st.session_state.pedido_rows.pop(idx)
        if st.button("➕ Agregar producto"):
            st.session_state.pedido_rows.append({"Producto": prod_options[0] if prod_options else "", "Cantidad": 1})

        # Calcular totales
        items: List[Tuple[int, int]] = []
        subtotal = 0.0
        detalle_rows = []
        for r in st.session_state.pedido_rows:
            pname = r["Producto"]
            cant = int(r["Cantidad"])
            idx = prod_options.index(pname)
            prod = dfp.iloc[idx]
            subtotal_item = float(prod["precio_sin_igv"]) * cant
            subtotal += subtotal_item
            items.append((int(prod["id"]), cant))
            detalle_rows.append(
                {
                    "Producto": prod["nombre"],
                    "Cantidad": cant,
                    "P. Unit. sin IGV": prod["precio_sin_igv"],
                    "P. Unit. con IGV": prod["precio_con_igv"],
                    "Subtotal sin IGV": subtotal_item,
                    "Subtotal con IGV": float(prod["precio_con_igv"]) * cant,
                }
            )

        igv = round(subtotal * IGV_RATE, 2)
        total = round(subtotal + igv + float(delivery), 2)

        colx, coly, colz = st.columns(3)
        colx.metric("Subtotal (sin IGV)", moneda(subtotal))
        coly.metric("IGV 18%", moneda(igv))
        colz.metric("Total", moneda(total))

        if st.button("💾 Guardar pedido"):
            try:
                pid = crear_pedido(int(cli_row["id"]), items, delivery=delivery, forma_pago=forma_pago, observaciones=obs)
                st.success(f"Pedido #{pid} creado correctamente – Total {moneda(total)}")
                st.session_state.pedido_rows = []
            except Exception as e:
                st.error(str(e))

        st.markdown("#### Detalle provisional")
        if detalle_rows:
            df_det = pd.DataFrame(detalle_rows)
            st.dataframe(df_det)

    st.markdown("---")
    st.subheader("Pedidos registrados")
    dfped = listar_pedidos_df()
    if dfped.empty:
        st.info("Sin pedidos aún.")
    else:
        st.dataframe(dfped)
        selp = st.selectbox("Selecciona pedido para PDF", dfped.apply(lambda r: f"{r['codigo']} – {r['cliente']} – {r['fecha']}", axis=1))
        prow = dfped[dfped.apply(lambda r: f"{r['codigo']} – {r['cliente']} – {r['fecha']}" == selp, axis=1)].iloc[0]
        if REPORTLAB_OK and st.button("📄 Descargar PDF del pedido"):
            # Generar PDF del pedido seleccionado
            buffer = io.BytesIO()
            doc = SimpleDocTemplate(buffer, pagesize=A4)
            styles = getSampleStyleSheet()
            elems = []
            elems.append(Paragraph(f"Pedido {prow['codigo']}", styles['Title']))
            elems.append(Paragraph(f"Cliente: {prow['cliente']} (#{prow['codigo_cliente']})", styles['Normal']))
            elems.append(Paragraph(f"Fecha: {prow['fecha']}", styles['Normal']))
            elems.append(Paragraph(f"Forma de pago: {prow['forma_pago']}", styles['Normal']))
            elems.append(Spacer(1, 8))
            det = items_de_pedido_df(int(prow['id']))
            if not det.empty:
                # Redondeos y formatos
                disp = det.copy()
                for c in ["precio_unitario_sin_igv", "precio_unitario_con_igv", "subtotal_sin_igv", "subtotal_con_igv"]:
                    disp[c] = disp[c].apply(lambda x: f"S/ {x:,.2f}")
                data = [[
                    "Código", "Producto", "Cant.", "P.U. s/IGV", "P.U. c/IGV", "Sub s/IGV", "Sub c/IGV"
                ]] + disp.values.tolist()
                t = Table(data, repeatRows=1)
                t.setStyle(TableStyle([
                    ('BACKGROUND', (0,0), (-1,0), colors.lightgrey),
                    ('GRID', (0,0), (-1,-1), 0.25, colors.black),
                    ('ALIGN', (2,1), (-1,-1), 'RIGHT'),
                    ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
                ]))
                elems.append(t)
            elems.append(Spacer(1, 10))
            elems.append(Paragraph(f"Subtotal: <b>{moneda(prow['subtotal'])}</b>", styles['Normal']))
            elems.append(Paragraph(f"IGV (18%): <b>{moneda(prow['igv'])}</b>", styles['Normal']))
            elems.append(Paragraph(f"Delivery: <b>{moneda(prow['delivery'])}</b>", styles['Normal']))
            elems.append(Paragraph(f"Total: <b>{moneda(prow['total'])}</b>", styles['Heading3']))
            doc.build(elems)
            pdf_bytes = buffer.getvalue()
            st.download_button(
                "⬇️ Descargar PDF", data=pdf_bytes, file_name=f"{prow['codigo']}.pdf", mime="application/pdf"
            )
        elif not REPORTLAB_OK:
            st.info("Para PDF por pedido instale reportlab: `pip install reportlab`")

# --------- REPORTES ---------
elif menu == "Reportes":
    st.subheader("Reportes y exportaciones")
    c1, c2 = st.columns(2)
    fecha_desde = c1.date_input("Desde", value=date.today().replace(day=1))
    fecha_hasta = c2.date_input("Hasta", value=date.today())
    dfped = listar_pedidos_df(fecha_desde, fecha_hasta)

    st.markdown("### Pedidos en rango")
    st.dataframe(dfped)

    # Excel
    def export_excel_bytes(df: pd.DataFrame) -> bytes:
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
            df.to_excel(writer, index=False, sheet_name="Pedidos")
            q = (
                "SELECT pr.nombre AS Producto, SUM(it.cantidad) AS Unidades, SUM(it.subtotal_con_igv) AS Ventas "
                "FROM pedido_items it JOIN pedidos pe ON it.pedido_id = pe.id "
                "JOIN productos pr ON it.producto_id = pr.id "
                "WHERE date(pe.fecha) BETWEEN ? AND ? "
                "GROUP BY pr.id ORDER BY Unidades DESC"
            )
            df_top = pd.read_sql_query(q, conn, params=(str(fecha_desde), str(fecha_hasta)))
            df_top.to_excel(writer, index=False, sheet_name="Top productos")
        return output.getvalue()

    excel_bytes = export_excel_bytes(dfped)
    st.download_button(
        "⬇️ Descargar Excel",
        data=excel_bytes,
        file_name=f"reportes_{fecha_desde}_{fecha_hasta}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    # PDF resumen
    st.markdown("### Exportar PDF (rango)")
    if not REPORTLAB_OK:
        st.info("Para exportar a PDF instale reportlab: `pip install reportlab`")
    else:
        def export_pdf_bytes(df: pd.DataFrame) -> bytes:
            buffer = io.BytesIO()
            doc = SimpleDocTemplate(buffer, pagesize=A4)
            styles = getSampleStyleSheet()
            elems = []
            title = Paragraph(f"Reporte de pedidos {fecha_desde} a {fecha_hasta}", styles['Title'])
            elems.append(title)
            elems.append(Spacer(1, 12))
            if df.empty:
                elems.append(Paragraph("No hay pedidos en el rango.", styles['Normal']))
            else:
                data = [df.columns.tolist()] + df.values.tolist()
                # formateo de montos
                idxs = {k: i for i, k in enumerate(df.columns)}
                for i in range(1, len(data)):
                    for col in ["subtotal", "igv", "delivery", "total"]:
                        try:
                            j = idxs[col]
                            data[i][j] = moneda(float(data[i][j]))
                        except Exception:
                            pass
                t = Table(data, repeatRows=1)
                t.setStyle(TableStyle([
                    ('BACKGROUND', (0,0), (-1,0), colors.lightgrey),
                    ('GRID', (0,0), (-1,-1), 0.25, colors.black),
                    ('ALIGN', (-4,0), (-1,-1), 'RIGHT'),
                    ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
                ]))
                elems.append(t)
                elems.append(Spacer(1, 12))
                total_general = moneda(df["total"].sum()) if not df.empty else moneda(0)
                elems.append(Paragraph(f"Total vendido: <b>{total_general}</b>", styles['Heading3']))
            doc.build(elems)
            return buffer.getvalue()

        pdf_bytes = export_pdf_bytes(dfped)
        st.download_button(
            "⬇️ Descargar PDF (rango)",
            data=pdf_bytes,
            file_name=f"reportes_{fecha_desde}_{fecha_hasta}.pdf",
            mime="application/pdf",
        )

    st.markdown("### Productos más populares (rango)")
    q = (
        "SELECT pr.codigo AS Código, pr.nombre AS Producto, SUM(it.cantidad) AS Unidades, SUM(it.subtotal_con_igv) AS Ventas "
        "FROM pedido_items it JOIN pedidos pe ON it.pedido_id = pe.id "
        "JOIN productos pr ON it.producto_id = pr.id "
        "WHERE date(pe.fecha) BETWEEN ? AND ? "
        "GROUP BY pr.id ORDER BY Unidades DESC"
    )
    df_pop = pd.read_sql_query(q, conn, params=(str(fecha_desde), str(fecha_hasta)))
    if not df_pop.empty:
        df_pop_disp = df_pop.copy()
        df_pop_disp["Ventas"] = df_pop_disp["Ventas"].apply(moneda)
        st.dataframe(df_pop_disp)
        st.bar_chart(df_pop.set_index("Producto")["Unidades"])
    else:
        st.info("Sin ventas en el rango seleccionado.")

# --------- CONFIGURACIÓN ---------
elif menu == "Configuración":
    st.subheader("Herramientas de mantenimiento")
    if st.button("💾 Generar Backup de la base de datos"):
        try:
            path = backup_db()
            st.success(f"Backup creado: {path}")
        except Exception as e:
            st.error(str(e))

# ------------------------- FOOTER -------------------------
st.write("")
st.caption("App de pedidos Dulce Mordida®.")
