import streamlit as st
import pandas as pd
import plotly.express as px
import openpyxl
import gspread
import numpy as np

# --- Variables de Conexión y Caching ---
# Asegúrate de que esta URL y el filename sean correctos
SHEET_URL = "https://docs.google.com/spreadsheets/d/1p89_dAUuHi0jopj5o-5DReL6nIYT87-1uCA50UyREV8/edit?gid=0#gid=0"
TABLA_MANUAL = "Hoja 1"

# --- Funciones de Persistencia ---
@st.cache_data(ttl=3600)
def cargar_datos_persistentes():
    try:

        gc = gspread.service_account_from_dict(st.secrets["gcp_service_account"])
        sh = gc.open_by_url(SHEET_URL)
        worksheet = sh.worksheet(TABLA_MANUAL)
        df = pd.DataFrame(worksheet.get_all_records())

        # Intentamos convertir a numérico solo en esta función
        for col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='ignore')

        return df
    except Exception as e:
        st.error(f"Error al cargar datos persistentes: {e}")
        return pd.DataFrame(columns=["Nombre", "Edad"])

def guardar_datos_persistentes(df):
    try:

        gc = gspread.service_account_from_dict(st.secrets["gcp_service_account"])
        sh = gc.open_by_url(SHEET_URL)
        worksheet = sh.worksheet(TABLA_MANUAL)
        worksheet.clear()
        worksheet.update([df.columns.values.tolist()] + df.values.tolist())
        st.cache_data.clear()
        return True
    except Exception as e:
        st.error(f"Error al guardar datos: {e}")
        return False

# --- Función de Agrupación (sin cambios) ---
def agrupar_en_otros(df, names_col, values_col, threshold_pct=5):
    try:
        total_sum = df[values_col].sum()
        if total_sum == 0: return df
        df['porcentaje'] = (df[values_col] / total_sum) * 100
        df_pequenos = df[df['porcentaje'] < threshold_pct].copy()

        if not df_pequenos.empty:
            otros_sum = df_pequenos[values_col].sum()
            otros_name = f"Otros (<{threshold_pct}%){' Total: ' + str(round(otros_sum)) if otros_sum > 0 else ''}"
            df_otros = pd.DataFrame([{
                names_col: otros_name,
                values_col: otros_sum,
                'porcentaje': (otros_sum / total_sum) * 100
            }])
            df_grandes = df[df['porcentaje'] >= threshold_pct].copy()
            df_final = pd.concat([df_grandes.drop(columns=['porcentaje']), df_otros], ignore_index=True)
            return df_final
        else:
            return df.drop(columns=['porcentaje'])
    except Exception:
        return df

# --- Configuración de Página ---
st.set_page_config(
    page_title="Dashboard Amigable 📊",
    page_icon="📈",
    layout="wide"
)

st.title("Dashboard Interactivo 📊")
st.write("Usa la barra lateral para elegir tu fuente de datos.")

# --- BARRA LATERAL ---
st.sidebar.header("Configuración")

fuente_datos = st.sidebar.radio(
    "Elige tu fuente de datos:",
    ("Subir Excel", "Ingresar datos manualmente"),
    key="fuente"
)

df_original = None

# --- OPCIÓN 1: SUBIR EXCEL (Prioritario) ---
if fuente_datos == "Subir Excel":
    uploaded_file = st.sidebar.file_uploader(
        "Sube tu archivo (.xlsx o .csv)",
        type=["xlsx", "csv"]
    )
    if uploaded_file is not None:
        try:
            if uploaded_file.name.endswith('.csv'):
                df_original = pd.read_csv(uploaded_file)
            else:
                df_original = pd.read_excel(uploaded_file, engine='openpyxl')

            df_original.columns = df_original.columns.str.strip()
            st.success(f"✅ Archivo '{uploaded_file.name}' cargado correctamente!")
        except Exception as e:
            st.error(f"Error al leer el archivo: {e}")
            st.stop()

# --- OPCIÓN 2: ENTRADA MANUAL (Con persistencia) ---
else:
    st.sidebar.subheader("Editor de Datos Manual")

    if 'df_manual' not in st.session_state:
        st.session_state.df_manual = cargar_datos_persistentes()

    st.sidebar.write("Agrega columnas y edita la tabla de abajo.")

    nuevo_col_nombre = st.sidebar.text_input("Nombre de la nueva columna:")
    if st.sidebar.button("Agregar Columna"):
        if nuevo_col_nombre and nuevo_col_nombre not in st.session_state.df_manual.columns:
            st.session_state.df_manual[nuevo_col_nombre] = None
            st.rerun()

    st.info("Editando datos manualmente. Usa la tabla de abajo para agregar o cambiar valores.")

    df_editado = st.data_editor(
        st.session_state.df_manual,
        num_rows="dynamic",
        key="tabla_editable"
    )

    st.session_state.df_manual = df_editado
    df_original = st.session_state.df_manual.copy()

    if st.button("Guardar Datos Permanentemente en Google Sheets 💾"):
        df_to_save = st.session_state.df_manual.fillna('')
        if guardar_datos_persistentes(df_to_save):
            st.success("¡Datos guardados exitosamente en Google Sheets!")
            st.cache_data.clear()

# --- VALIDACIÓN Y PREPROCESAMIENTO (LA CORRECCIÓN) ---
if df_original is None or df_original.empty:
    st.info("👋 ¡Bienvenido! Por favor, sube un archivo o ingresa datos manualmente para comenzar.")
    st.stop()

# -------------------------------------------------------------
# COERCIÓN Y LIMPIEZA DE NaNs (LA SEPARACIÓN DE TIPOS)
# -------------------------------------------------------------

# 1. Identificar columnas numéricas y de texto que cargó Pandas
current_numeric_cols = df_original.select_dtypes(include=[np.number]).columns
current_categorical_cols = df_original.select_dtypes(include=['object', 'category']).columns

# 2. Manejo de columnas NUMÉRICAS
if len(current_numeric_cols) > 0:
    # Intentamos convertir a numérico por si Excel lo leyó mal, los errores (texto) se vuelven NaN
    for col in current_numeric_cols:
        df_original[col] = pd.to_numeric(df_original[col], errors='coerce')

    # Rellenar todos los NaN de estas columnas con 0
    df_original[current_numeric_cols] = df_original[current_numeric_cols].fillna(0)

# 3. Manejo de columnas CATEGÓRICAS (Texto)
if len(current_categorical_cols) > 0:
    # Rellenar todos los NaN de estas columnas con una cadena vacía y asegurar que sean strings
    for col in current_categorical_cols:
        df_original[col] = df_original[col].fillna('').astype(str)


# ===========================================
# DASHBOARD PRINCIPAL (SE EJECUTA SOLO SI HAY DATOS)
# ===========================================

st.markdown("---")

# --- BUSCADOR Y FILTROS ---
st.sidebar.header("🔍 Buscador y Filtros")

search_query = st.sidebar.text_input("Buscar en la tabla (cualquier palabra):")
df_filtered = df_original.copy()

if search_query:
    mask = df_filtered.apply(lambda row: row.astype(str).str.contains(search_query, case=False).any(), axis=1)
    df_filtered = df_filtered[mask]

# Obtención de columnas finales después del filtrado (ya limpiadas en el paso anterior)
try:
    numeric_cols = df_filtered.select_dtypes(include=[np.number]).columns.tolist()
    categorical_cols = df_filtered.select_dtypes(include=['object']).columns.tolist()
except Exception:
    numeric_cols = []
    categorical_cols = []

all_cols = df_filtered.columns.tolist()


# Aplicamos filtros categóricos solo si hay columnas
for col in categorical_cols:
    if df_filtered[col].nunique() < 50 and df_filtered[col].nunique() > 1:
        # Filtramos como strings para consistencia con la limpieza de NaNs
        options = df_filtered[col].astype(str).unique().tolist()
        selected = st.sidebar.multiselect(f"Filtrar por {col}:", options, default=options)
        df_filtered = df_filtered[df_filtered[col].astype(str).isin(selected)]


# --- KPIs ---
st.header("Resumen Rápido (KPIs)")
st.write("Estos números cambian según tus filtros.")

col_kpi1, col_kpi2, col_kpi3 = st.columns(3)
col_kpi1.metric("Filas Encontradas", f"{len(df_filtered)}")
col_kpi2.metric("Columnas Totales", f"{len(df_filtered.columns)}")

if numeric_cols:
    col_to_sum = st.selectbox("Elige una columna para sumar:", numeric_cols)
    if col_to_sum:
        try:
            suma_total = df_filtered[col_to_sum].sum()
            col_kpi3.metric(f"Suma de '{col_to_sum}'", f"{suma_total:,.2f}")
        except:
            col_kpi3.warning(f"La columna '{col_to_sum}' contiene texto, no se puede sumar.")
else:
    col_kpi3.info("No se encontraron columnas numéricas para sumar.")

st.markdown("---")

# --- GRÁFICOS ---
st.header("Gráficos Interactivos")
st.write("Estos gráficos también se actualizan con tus filtros.")

# Validación de la longitud de la lista para evitar el ValueError
if len(numeric_cols) == 0 or len(categorical_cols) == 0:
    st.warning("Necesitas al menos una columna de texto (categórica) y una columna numérica para mostrar los gráficos.")
else:
    col_graf1, col_graf2 = st.columns(2)

    with col_graf1:
        st.subheader("Gráfico de Barras")
        x_bar = st.selectbox("Eje X (Categoría):", categorical_cols, key='bar_x')
        y_bar = st.selectbox("Eje Y (Valor):", numeric_cols, key='bar_y')
        try:
            df_grouped = df_filtered.groupby(x_bar)[y_bar].sum().reset_index()
            fig_bar = px.bar(df_grouped, x=x_bar, y=y_bar, title=f"{y_bar} por {x_bar}")
            st.plotly_chart(fig_bar, use_container_width=True)
        except Exception as e:
            st.error(f"No se pudo crear el gráfico de barras: {e}")

    with col_graf2:
        st.subheader("Gráfico de Torta (Pie) 🥧")
        col_pie_names = st.selectbox("Elige la columna para las Rebanadas (Nombres):", all_cols, key='pie_names')
        col_pie_values = st.selectbox("Elige la columna para el Tamaño (Valor):", numeric_cols, key='pie_values')
        umbral_otros = st.slider("Umbral (%) para agrupar en 'Otros':", min_value=0, max_value=100, value=5, key='pie_threshold')

        try:
            df_pie_grouped = df_filtered.groupby(df_filtered[col_pie_names].astype(str))[col_pie_values].sum().reset_index()
            df_pie_final = agrupar_en_otros(df_pie_grouped, col_pie_names, col_pie_values, threshold_pct=umbral_otros)
            fig_pie = px.pie(df_pie_final, names=col_pie_names, values=col_pie_values,
                           title=f"Distribución de {col_pie_values} por {col_pie_names}")
            fig_pie.update_layout(height=600)
            st.plotly_chart(fig_pie, use_container_width=True)
        except Exception as e:
            st.error(f"No se pudo crear el gráfico de torta. Error: {e}")

st.markdown("---")

# --- TABLA DE DATOS ---
st.header("Tu Información (Filtrada)")
st.write(f"Mostrando {len(df_filtered)} filas de las {len(df_original)} originales.")
st.dataframe(df_filtered)