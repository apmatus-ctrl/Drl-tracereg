# app.py
# -*- coding: utf-8 -*-
"""
App Streamlit: CRUD + Filtros por columna + Nueva fila + Editor + Exportar a Excel
Base: SQLite (archivo local data.db)
"""

import streamlit as st
import sqlite3
import pandas as pd
from io import BytesIO
from datetime import date, datetime

# ----------------- CONFIG -----------------
st.set_page_config(page_title="DB CRUD + Filtros + Export", layout="wide")
DB_PATH = "data.db"            # Cambia si quieres otro archivo
DEFAULT_TABLE = "personas"     # Tabla por defecto si no existe ninguna

# ----------------- DB UTILS -----------------
@st.cache_resource
def get_conn(path: str):
    conn = sqlite3.connect(path, check_same_thread=False)
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn

def list_tables(conn):
    q = "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name;"
    return [r[0] for r in conn.execute(q).fetchall()]

def ensure_demo_table(conn):
    if not list_tables(conn):
        conn.execute(f"""
            CREATE TABLE {DEFAULT_TABLE} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT NOT NULL,
                edad INTEGER,
                email TEXT,
                fecha_alta DATE,
                activo INTEGER DEFAULT 1
            );
        """)
        conn.commit()

def get_schema(conn, table):
    rows = conn.execute(f"PRAGMA table_info({table});").fetchall()
    # cid, name, type, notnull, dflt_value, pk
    schema = []
    for cid, name, ctype, notnull, dflt_value, pk in rows:
        schema.append({
            "name": name,
            "type": (ctype or "").upper(),
            "notnull": bool(notnull),
            "default": dflt_value,
            "pk": bool(pk),
        })
    return schema

def read_table(conn, table, where="", params=()):
    q = f"SELECT * FROM {table} {where}"
    return pd.read_sql_query(q, conn, params=params)

def to_sql_value(v):
    if isinstance(v, (datetime, date)):
        return v.isoformat()
    if isinstance(v, bool):
        return 1 if v else 0
    return v

def guess_widget(col):
    t = col["type"]
    name = col["name"].lower()
    if "DATE" in t or name.endswith(("_fecha", "_date")):
        return "date"
    if "INT" in t and not col["pk"]:
        return "int"
    if "REAL" in t or "FLOA" in t or "DOUB" in t or "NUMERIC" in t:
        return "float"
    if "BOOL" in t or name.startswith(("is_","es_")) or name in ("activo","enabled"):
        return "bool"
    if "TEXT" in t and any(k in name for k in ("desc","detalle","nota","observ")):
        return "textarea"
    return "text"

# ----------------- APP -----------------
st.title("Base de datos: filtros, alta, edición y exportación")

conn = get_conn(DB_PATH)
ensure_demo_table(conn)

# Selector de tabla
tables = list_tables(conn)
tabla = st.sidebar.selectbox("Tabla", options=tables, index=0 if tables else None)

if not tabla:
    st.info("No hay tablas. Se creó una tabla de ejemplo automáticamente.")
    st.stop()

schema = get_schema(conn, tabla)
pk_cols = [c["name"] for c in schema if c["pk"]]
if not pk_cols:
    st.warning("La tabla no tiene PRIMARY KEY. La edición necesita una PK para guardar cambios.")
pk = pk_cols[0] if pk_cols else None

# ----------------- FILTROS -----------------
st.subheader("🔎 Consultar / Filtrar")
with st.expander("Filtros por columna", expanded=True):
    cols_ui = st.columns(5)
    # Botón limpiar filtros
    if cols_ui[0].button("🧹 Limpiar filtros"):
        # limpia todas las claves de filtro en session_state
        for c in schema:
            k1 = f"f_enable_{c['name']}"
            k2 = f"f_op_{c['name']}"
            k3 = f"f_val_{c['name']}"
            for k in (k1,k2,k3):
                if k in st.session_state:
                    del st.session_state[k]
        st.rerun()

    filters = []
    params = []
    # Construye filtros dinámicos
    for col in schema:
        name = col["name"]
        ctype = col["type"]

        enable = st.checkbox(f"Filtrar {name}", key=f"f_enable_{name}")
        if not enable:
            continue
        # Operador y valor por tipo
        if any(t in ctype for t in ["INT","REAL","NUMERIC","DOUB","FLOA"]):
            op = st.selectbox(f"Operador ({name})", ["=", "!=", ">", ">=", "<", "<="], key=f"f_op_{name}")
            val = st.number_input(f"Valor ({name})", key=f"f_val_{name}")
            filters.append(f"{name} {op} ?")
            params.append(val)
        elif "DATE" in ctype or name.endswith(("_fecha","_date")):
            op = st.selectbox(f"Operador ({name})", ["=", ">=", "<="], key=f"f_op_{name}")
            val = st.date_input(f"Fecha ({name})", key=f"f_val_{name}")
            filters.append(f"{name} {op} ?")
            params.append(val.isoformat())
        elif "BOOL" in ctype or name in ("activo","enabled") or name.startswith(("is_","es_")):
            val = st.selectbox(f"Valor ({name})", [None, True, False], key=f"f_val_{name}")
            if val is not None:
                filters.append(f"{name} = ?")
                params.append(1 if val else 0)
        else:
            op = st.selectbox(f"Operador ({name})", ["contiene", "=", "!="], key=f"f_op_{name}")
            val = st.text_input(f"Valor ({name})", key=f"f_val_{name}")
            if op == "contiene":
                filters.append(f"{name} LIKE ?")
                params.append(f"%{val}%")
            else:
                filters.append(f"{name} {op} ?")
                params.append(val)

where = f"WHERE {' AND '.join(filters)}" if filters else ""
df = read_table(conn, tabla, where, tuple(params))

c1, c2 = st.columns([3,1])
with c1:
    st.caption(f"Registros encontrados: {len(df)}")
with c2:
    # Exportar a Excel
    excel_buf = BytesIO()
    with pd.ExcelWriter(excel_buf, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="datos")
    st.download_button(
        "⬇️ Exportar a Excel",
        data=excel_buf.getvalue(),
        file_name=f"{tabla}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

st.dataframe(df, use_container_width=True, height=380)

st.divider()

# ----------------- NUEVA LÍNEA -----------------
st.subheader("➕ Agregar nueva fila")
with st.form("form_insert", clear_on_submit=True):
    new_values = {}
    for col in schema:
        # Saltar PK autoincrement
        if col["pk"] and "INT" in col["type"]:
            continue
        widget = guess_widget(col)
        label = f"{col['name']} ({col['type']})"
        if widget == "int":
            new_values[col["name"]] = st.number_input(label, step=1, format="%d")
        elif widget == "float":
            new_values[col["name"]] = st.number_input(label)
        elif widget == "date":
            new_values[col["name"]] = st.date_input(label)
        elif widget == "bool":
            new_values[col["name"]] = st.checkbox(label, value=False)
        elif widget == "textarea":
            new_values[col["name"]] = st.text_area(label)
        else:
            new_values[col["name"]] = st.text_input(label)
    btn_add = st.form_submit_button("Guardar nueva fila", use_container_width=True)

if btn_add:
    fields = []
    vals = []
    ph = []
    for k, v in new_values.items():
        fields.append(k)
        vals.append(to_sql_value(v))
        ph.append("?")
    sql = f"INSERT INTO {tabla} ({', '.join(fields)}) VALUES ({', '.join(ph)})"
    try:
        conn.execute(sql, tuple(vals))
        conn.commit()
        st.success("✅ Fila insertada correctamente")
        st.rerun()
    except Exception as e:
        st.error("Error al insertar")
        st.exception(e)

st.divider()

# ----------------- EDITOR DE LÍNEAS -----------------
st.subheader("✏️ Editor de líneas (sobrescribe en DB)")

if df.empty:
    st.info("No hay datos para editar.")
else:
    st.caption("Edita las celdas y presiona **Guardar cambios**. Las filas se identifican por la columna PK.")
    editable_cols = [c["name"] for c in schema]
    edited_df = st.data_editor(
        df[editable_cols],
        num_rows="fixed",    # edición de celdas, no agregar/eliminar filas aquí
        use_container_width=True,
        key="editor"
    )

    def diff_rows(original: pd.DataFrame, edited: pd.DataFrame, pk_col: str):
        changed = []
        for _, row in edited.iterrows():
            rid = row[pk_col] if pk_col in edited.columns else None
            if rid is None:
                continue
            orig_row = original.loc[original[pk_col] == rid]
            if orig_row.empty:
                continue
            orig_series = orig_row.iloc[0]
            updates = {}
            for col in edited.columns:
                v_new = row[col]
                v_old = orig_series[col]
                # Normaliza NaN
                if pd.isna(v_new) and pd.isna(v_old):
                    continue
                if str(v_new) != str(v_old):
                    updates[col] = v_new
            if updates:
                changed.append((rid, updates))
        return changed

    if pk is None:
        st.error("No se puede guardar cambios sin PRIMARY KEY.")
    else:
        changes = diff_rows(df, edited_df, pk)
        if changes:
            st.warning(f"Se detectaron {len(changes)} fila(s) con cambios pendientes.")
        save = st.button("💾 Guardar cambios en la base", use_container_width=True)
        if save:
            try:
                for rid, updates in changes:
                    # No permitir cambiar PK
                    if pk in updates:
                        updates.pop(pk, None)
                    if not updates:
                        continue
                    set_clause = ", ".join([f"{c}=?" for c in updates.keys()])
                    values = [to_sql_value(v) for v in updates.values()]
                    values.append(rid)
                    conn.execute(f"UPDATE {tabla} SET {set_clause} WHERE {pk} = ?", tuple(values))
                conn.commit()
                st.success("✅ Cambios guardados correctamente.")
                st.rerun()
            except Exception as e:
                st.error("Error al actualizar.")
                st.exception(e)

# Pie
st.caption("SQLite + Streamlit. Ajusta tipos/PK según tu tabla. El botón 'Limpiar filtros' borra el estado de filtros.")
