
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from io import BytesIO
from datetime import date, timedelta

st.set_page_config(page_title="Dashboard SUCAMEC", layout="wide")

# -------------- Utilidades --------------

def load_data():
    # Permitir que el usuario suba un archivo o cargar por defecto si existe
    st.sidebar.header("📁 Datos")
    uploaded = st.sidebar.file_uploader("Sube tu Excel (XLSX)", type=["xlsx", "xls"])
    if uploaded is None:
        try:
            df = pd.read_excel('prueba 1.xlsx')
            st.sidebar.info("Usando archivo local: prueba 1.xlsx")
        except Exception:
            st.stop()
    else:
        df = pd.read_excel(uploaded)
    return df


def clean_columns(df: pd.DataFrame) -> pd.DataFrame:
    # Estandariza nombres (quita espacios extremos, normaliza saltos de línea)
    new_cols = []
    for c in df.columns:
        c2 = str(c).replace('
', ' ').strip()
        new_cols.append(c2)
    df.columns = new_cols
    return df


def find_col(cols, hint):
    # Devuelve la primera columna que contiene el texto 'hint'
    hint_low = hint.lower()
    for c in cols:
        if hint_low in c.lower():
            return c
    return None


def build_dates(df):
    # Crear columna de vencimiento SUCAMEC a partir de columnas existentes
    col_venc = find_col(df.columns, 'F.VENCIMIENTO CARNÉ SUCAMEC') or find_col(df.columns, 'F.VENCIMIENTO')
    if col_venc and not pd.api.types.is_datetime64_any_dtype(df[col_venc]):
        df[col_venc] = pd.to_datetime(df[col_venc], errors='coerce')

    # Alternativa: combinando año/mes a vencer
    if col_venc is None:
        if 'AÑO A VENCER' in df.columns and 'MES A VENCER' in df.columns:
            months_map = {'enero':1,'febrero':2,'marzo':3,'abril':4,'mayo':5,'junio':6,'julio':7,'agosto':8,
                          'setiembre':9,'septiembre':9,'octubre':10,'noviembre':11,'diciembre':12}
            a = pd.to_numeric(df['AÑO A VENCER'], errors='coerce')
            m = df['MES A VENCER'].astype(str).str.lower().map(months_map)
            df['FECHA_VENC_SUCA'] = pd.to_datetime(dict(year=a.fillna(1).astype(int), month=m.fillna(1).astype(int), day=1), errors='coerce')
            col_venc = 'FECHA_VENC_SUCA'
    return col_venc


def descargar_df(df, filename="datos_filtrados.xlsx"):
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Datos")
    st.download_button(
        "📥 Descargar datos filtrados (Excel)",
        data=out.getvalue(),
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

# -------------- Carga --------------

df = load_data()
df = clean_columns(df)

st.title("📊 Dashboard de personal y credenciales (SUCAMEC)")

# Columnas clave (resiliente a cambios de nombre)
col_estado_colab = 'ESTADO' if 'ESTADO' in df.columns else find_col(df.columns, 'ESTADO')
col_estado_carne = 'ESTADO CARNÉ SUCAMEC' if 'ESTADO CARNÉ SUCAMEC' in df.columns else find_col(df.columns, 'ESTADO CARNÉ')
col_departamento = 'DEPARTAMENTO' if 'DEPARTAMENTO' in df.columns else find_col(df.columns, 'DEPARTAMENTO')
col_zona = 'ZONA' if 'ZONA' in df.columns else find_col(df.columns, 'ZONA')
col_cliente = 'CLIENTE' if 'CLIENTE' in df.columns else find_col(df.columns, 'CLIENTE')
col_macro = 'MACROZONA' if 'MACROZONA' in df.columns else find_col(df.columns, 'MACROZONA')
col_modalidad = 'MODALIDAD' if 'MODALIDAD' in df.columns else find_col(df.columns, 'MODALIDAD')
col_tipo_serv = 'TIPO DE SERVCIO' if 'TIPO DE SERVCIO' in df.columns else find_col(df.columns, 'SERV')
col_tipo_unidad = 'TIPO DE UNIDAD' if 'TIPO DE UNIDAD' in df.columns else find_col(df.columns, 'UNIDAD')
col_licencia = 'LICENCIA DE ARMA' if 'LICENCIA DE ARMA' in df.columns else find_col(df.columns, 'LICENCIA')
col_venc = build_dates(df)

# -------------- Filtros --------------
st.sidebar.header("🔎 Filtros")

def multisel(col_name, label, max_show=300):
    if col_name is None or col_name not in df.columns:
        return None, None
    vals = sorted([v for v in df[col_name].dropna().unique()])[:max_show]
    sel = st.sidebar.multiselect(label, options=vals, default=[])
    return col_name, sel

f_cols = []
for (c, label) in [
    (col_estado_colab, 'Estado colaborador'),
    (col_estado_carne, 'Estado carné SUCAMEC'),
    (col_departamento, 'Departamento'),
    (col_zona, 'Zona'),
    (col_macro, 'Macrozona'),
    (col_cliente, 'Cliente'),
    (col_modalidad, 'Modalidad'),
    (col_tipo_serv, 'Tipo de servicio'),
    (col_tipo_unidad, 'Tipo de unidad'),
    (col_licencia, 'Licencia de arma'),
]:
    f_cols.append(multisel(c, label))

# Rango de fechas de vencimiento
rango_fecha = None
if col_venc is not None and col_venc in df.columns:
    fe = pd.to_datetime(df[col_venc], errors='coerce')
    min_d = fe.min()
    max_d = fe.max()
    if pd.notna(min_d) and pd.notna(max_d):
        start, end = st.sidebar.date_input('Rango vencimiento carné', value=(min_d.date(), max_d.date()))
        if isinstance(start, date) and isinstance(end, date):
            rango_fecha = (pd.Timestamp(start), pd.Timestamp(end))

# Aplicar filtros
mask = pd.Series(True, index=df.index)
for cname, selection in f_cols:
    if cname and selection:
        mask &= df[cname].isin(selection)

if rango_fecha and col_venc in df.columns:
    v = pd.to_datetime(df[col_venc], errors='coerce')
    mask &= v.between(rango_fecha[0], rango_fecha[1])

dff = df[mask].copy()

# -------------- KPIs --------------
col1, col2, col3, col4, col5 = st.columns(5)
col1.metric("Registros", f"{len(dff):,}".replace(',', '.'))
if col_estado_colab:
    activos = (dff[col_estado_colab].astype(str).str.upper()=="ACTIVO").sum()
    col2.metric("Activos", f"{activos:,}".replace(',', '.'))
if col_estado_carne:
    vig = dff[col_estado_carne].astype(str).str.contains('VIGENTE', case=False, na=False).sum()
    por_vencer = 0
    if col_venc in dff.columns:
        hoy = pd.Timestamp.today().normalize()
        en_90 = hoy + pd.Timedelta(days=90)
        por_vencer = pd.to_datetime(dff[col_venc], errors='coerce').between(hoy, en_90).sum()
    col3.metric("Carné vigente", f"{vig:,}".replace(',', '.'))
    col4.metric("Por vencer ≤ 90 días", f"{por_vencer:,}".replace(',', '.'))
if col_licencia:
    con_lic = dff[col_licencia].astype(str).str.contains('Con Licencia', case=False, na=False).sum()
    col5.metric("Con licencia", f"{con_lic:,}".replace(',', '.'))

st.markdown("---")

# -------------- Gráficos --------------
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📆 Vencimientos", "📍 Por ubicación", "🧩 Clientes / Servicio", "🪪 Estado carné / Licencia", "🧾 Tabla"
])

with tab1:
    if col_venc and col_venc in dff.columns:
        dff['_venc'] = pd.to_datetime(dff[col_venc], errors='coerce')
        serie = dff.dropna(subset=['_venc']).copy()
        if not serie.empty:
            serie['Año-Mes'] = serie['_venc'].dt.to_period('M').dt.to_timestamp()
            g = serie.groupby('Año-Mes').size().reset_index(name='Vencimientos')
            fig = px.bar(g, x='Año-Mes', y='Vencimientos', title='Vencimientos de carné por mes')
            fig.update_layout(hovermode='x unified')
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("No hay datos de vencimiento para graficar.")
    else:
        st.info("No se encontró columna de vencimiento de carné.")

with tab2:
    if col_departamento and col_departamento in dff.columns:
        topn = st.slider('Top N departamentos', 5, 30, 15)
        g = (
            dff.groupby(col_departamento).size().reset_index(name='Cantidad')
            .sort_values('Cantidad', ascending=False).head(topn)
        )
        fig = px.bar(g, x=col_departamento, y='Cantidad', title='Dotación por departamento')
        st.plotly_chart(fig, use_container_width=True)
    if col_zona and col_zona in dff.columns:
        g2 = dff.groupby(col_zona).size().reset_index(name='Cantidad')
        fig2 = px.treemap(g2, path=[col_zona], values='Cantidad', title='Dotación por zona')
        st.plotly_chart(fig2, use_container_width=True)

with tab3:
    # Clientes y tipo de servicio
    if col_cliente and col_cliente in dff.columns:
        topn = st.slider('Top N clientes', 5, 40, 15)
        g = (
            dff.groupby(col_cliente).size().reset_index(name='Dotación')
            .sort_values('Dotación', ascending=False).head(topn)
        )
        fig = px.bar(g, x=col_cliente, y='Dotación', title='Top clientes por dotación')
        st.plotly_chart(fig, use_container_width=True)
    if col_tipo_serv and col_tipo_serv in dff.columns:
        g2 = dff.groupby(col_tipo_serv).size().reset_index(name='Dotación')
        fig2 = px.bar(g2, x=col_tipo_serv, y='Dotación', title='Dotación por tipo de servicio')
        st.plotly_chart(fig2, use_container_width=True)

with tab4:
    # Estado de carné y licencia
    cols_row = st.columns(2)
    if col_estado_carne and col_estado_carne in dff.columns:
        g = dff[col_estado_carne].value_counts(dropna=False).reset_index()
        g.columns = ['Estado carné', 'Cantidad']
        fig = px.pie(g, names='Estado carné', values='Cantidad', title='Estado del carné SUCAMEC')
        cols_row[0].plotly_chart(fig, use_container_width=True)
    if col_licencia and col_licencia in dff.columns:
        g2 = dff[col_licencia].value_counts(dropna=False).reset_index()
        g2.columns = ['Licencia de arma', 'Cantidad']
        fig2 = px.pie(g2, names='Licencia de arma', values='Cantidad', title='Condición de licencia de arma')
        cols_row[1].plotly_chart(fig2, use_container_width=True)

with tab5:
    st.dataframe(dff, use_container_width=True)
    descargar_df(dff)

st.caption("Hecho con ❤️ en Streamlit. Suba otro archivo para actualizar el panel.")
