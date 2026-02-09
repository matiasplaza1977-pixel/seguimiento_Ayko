import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import datetime
import io


# --- 1. FUNCIÓN DE FORMATO ---
def formato_numero(valor):
    return "{:,.0f}".format(valor).replace(",", ".")


# --- 2. FUNCIÓN PARA EXPORTAR A EXCEL ---
def to_excel(df):
    output = io.BytesIO()
    writer = pd.ExcelWriter(output, engine='xlsxwriter')

    columnas_exportar = [
        "Sigest", "Poligono", "Zona", "Anillo",
        "F.inicio", "F.Fin", "materiales", "Postacion",
        "Progreso", "Estado", "Sobrestante"
    ]

    for col in columnas_exportar:
        if col not in df.columns:
            df[col] = ""

    df_export = df[columnas_exportar]
    df_export.to_excel(writer, index=False, sheet_name='Proyectos')

    workbook = writer.book
    worksheet = writer.sheets['Proyectos']
    worksheet.set_column('A:A', 15)
    worksheet.set_column('B:B', 10)
    worksheet.set_column('C:C', 15)
    worksheet.set_column('D:D', 15)
    worksheet.set_column('E:F', 12)
    worksheet.set_column('G:G', 20)
    worksheet.set_column('H:H', 15)
    worksheet.set_column('I:K', 15)

    writer.close()
    processed_data = output.getvalue()
    return processed_data


# --- 3. CONFIGURACIÓN DE LA PÁGINA ---
st.set_page_config(
    page_title="Seguimiento Ayko",
    page_icon="🌐",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- 4. CSS "NOCHE ETERNA" + TÍTULOS VERDES ---
st.markdown("""
<style>
    .stApp { background-color: #0B1121; color: #E2E8F0; }
    [data-testid="stSidebar"] { background-color: #050911; border-right: 1px solid #1F2937; }
    #MainMenu {visibility: hidden;} footer {visibility: hidden;}

    div[data-testid="stMetricValue"] {
        color: #00FF41; text-shadow: 0 0 10px #00FF41; 
        font-family: 'Courier New', monospace; font-size: 32px; font-weight: bold;
    }
    div[data-testid="stMetricLabel"] {
        color: #64748B; font-size: 14px; font-family: 'Segoe UI', sans-serif; text-transform: uppercase; letter-spacing: 1px;
    }
    h1, h2, h3 {
        color: #00FF41 !important;
        font-weight: 700 !important;
        letter-spacing: 2px !important;
        border-bottom: 2px solid #00FF41 !important;
        padding-bottom: 10px !important;
        margin-top: 20px !important;
        text-shadow: 0 0 10px #00FF41 !important;
        font-family: 'Courier New', monospace !important;
        background-color: transparent;
    }
    .stDataEditor td, .stDataEditor th {
        background-color: #111827 !important;
        color: #E2E8F0 !important;
        border-color: #1F2937 !important;
        font-family: 'Courier New', monospace; 
    }
    .stDataEditor th { color: #00FF41 !important; font-weight: bold; text-transform: uppercase; }
</style>
""", unsafe_allow_html=True)

# --- 5. INICIALIZACIÓN DE DATOS (VACÍA) ---
columnas_requeridas = [
    "Sigest", "Poligono", "Zona", "Anillo",
    "F.inicio", "F.Fin", "materiales", "Postacion",
    "Progreso", "Estado", "Sobrestante"
]

if 'df_proyectos' not in st.session_state:
    st.session_state.df_proyectos = pd.DataFrame(columns=columnas_requeridas)

# --- 6. SIDEBAR ---
with st.sidebar:
    st.title("⚡ Ayko")
    st.markdown("---")

    st.subheader("📂 Cargar Datos")
    # Agregamos 'key' para controlar mejor el estado del widget
    archivo_carga = st.file_uploader("Sube tu Excel", type=["xlsx"], key="file_uploader")

    if archivo_carga is not None:
        with st.spinner("Procesando archivo..."):
            try:
                df_temp = pd.read_excel(archivo_carga)
                
                # Limpieza de columna Progreso
                if 'Progreso' in df_temp.columns:
                    df_temp['Progreso'] = pd.to_numeric(df_temp['Progreso'], errors='coerce').fillna(0)

                # --- NUEVO: Asegurar que todas las columnas requeridas existan ---
                # Si el Excel no trae "Postacion" u otra columna, la agregamos vacía para evitar errores
                for col in columnas_requeridas:
                    if col not in df_temp.columns:
                        df_temp[col] = ""

                # Validación básica
                if all(col in df_temp.columns for col in ["Sigest", "Estado", "Progreso"]):
                    st.session_state.df_proyectos = df_temp
                    st.success("¡Datos cargados correctamente!")
                    # ELIMINADO st.rerun() para evitar el bucle infinito/congelamiento
                else:
                    st.error(
                        "El archivo no parece tener el formato correcto (Faltan columnas clave: Sigest, Estado, Progreso).")
            except Exception as e:
                st.error(f"Error al leer el archivo: {e}")

    st.markdown("---")

    st.subheader("➕ Nuevo Registro")
    with st.form("form_agregar", clear_on_submit=True):
        sigest = st.text_input("Sigest (ID)", value="")
        poligono = st.text_input("Poligono", value="")
        zona = st.text_input("Zona", value="")
        anillo = st.text_input("Anillo", value="")

        col_f1, col_f2 = st.columns(2)
        with col_f1:
            f_inicio = st.date_input("F. Inicio", datetime.now())
        with col_f2:
            f_fin = st.date_input("F. Fin", datetime.now())

        materiales = st.text_input("Materiales", value="")
        postacion = st.text_input("Postacion", value="")

        progreso = st.slider("Progreso (%)", 0, 100, 0)
        estado = st.selectbox("Estado", ["Iniciado", "En Progreso", "Detenido", "Terminado"])
        sobrestante = st.text_input("Sobrestante", value="")

        submitted = st.form_submit_button("Agregar Proyecto")
        if submitted:
            prog_final = 100 if estado == "Terminado" else progreso

            nuevo_registro = pd.DataFrame([{
                "Sigest": sigest,
                "Poligono": poligono,
                "Zona": zona,
                "Anillo": anillo,
                "F.inicio": pd.to_datetime(f_inicio),
                "F.Fin": pd.to_datetime(f_fin),
                "materiales": materiales,
                "Postacion": postacion,
                "Progreso": prog_final,
                "Estado": estado,
                "Sobrestante": sobrestante
            }])
            st.session_state.df_proyectos = pd.concat([st.session_state.df_proyectos, nuevo_registro],
                                                      ignore_index=True)
            st.rerun()

    st.markdown("---")
    st.subheader("🗑️ Eliminar")
    if not st.session_state.df_proyectos.empty:
        ids_list = st.session_state.df_proyectos['Sigest'].tolist()
        id_borrar = st.selectbox("Selecciona Sigest:", ids_list)
        if st.button("Eliminar"):
            st.session_state.df_proyectos = st.session_state.df_proyectos[
                st.session_state.df_proyectos['Sigest'] != id_borrar]
            st.rerun()

# --- 7. LÓGICA DE CÁLCULO ---
df = st.session_state.df_proyectos.copy()

if 'Progreso' in df.columns:
    df['Progreso'] = pd.to_numeric(df['Progreso'], errors='coerce').fillna(0)
if 'Sigest' in df.columns:
    df['Sigest'] = df['Sigest'].astype(str)

total_proyectos = len(df)
proyectos_terminados = len(df[df['Estado'] == 'Terminado'])
progreso_promedio = df['Progreso'].mean() if not df.empty else 0
en_curso = len(df[df['Estado'] == 'En Progreso'])

# --- 8. DASHBOARD PRINCIPAL ---
st.markdown("<h1>DASHBOARD DE PROYECTOS</h1>", unsafe_allow_html=True)

c1, c2, c3, c4 = st.columns(4)

with c1:
    st.metric("Total Proyectos", total_proyectos)
with c2:
    st.metric("En Curso", en_curso)
with c3:
    st.metric("Terminados", proyectos_terminados)
with c4:
    st.metric("Progreso Promedio", f"{progreso_promedio:.1f}%")

st.markdown("<br>", unsafe_allow_html=True)

col_left, col_right = st.columns([6, 1])

with col_left:
    st.markdown("### Editor de Avances")
    if df.empty:
        st.info("No hay datos. Carga un Excel o agrega un proyecto nuevo.")
    else:
        st.caption("💡 Tip: Si cambias el Estado a 'Terminado', el progreso se ajustará al 100% automáticamente.")

with col_right:
    st.markdown("<br>", unsafe_allow_html=True)
    if not df.empty:
        df_xlsx = to_excel(df)
        st.download_button(
            label='📥 Exportar Excel',
            data=df_xlsx,
            file_name='Seguimiento_Obras_Ayko.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

columnas_mostrar = [
    "Sigest", "Poligono", "Zona", "Anillo",
    "F.inicio", "F.Fin", "materiales", "Postacion",
    "Progreso", "Estado", "Sobrestante"
]

column_config = {
    "Sigest": st.column_config.TextColumn("Sigest", disabled=True, width="small"),
    "Poligono": st.column_config.TextColumn("Poligono", width="small"),
    "Zona": st.column_config.TextColumn("Zona", width="medium"),
    "Anillo": st.column_config.TextColumn("Anillo", width="small"),
    "F.inicio": st.column_config.DateColumn("F. Inicio", width="small"),
    "F.Fin": st.column_config.DateColumn("F. Fin", width="small"),
    "materiales": st.column_config.TextColumn("Materiales", width="large"),
    "Postacion": st.column_config.TextColumn("Postacion", width="medium"),
    "Progreso": st.column_config.ProgressColumn("Progreso", width="medium", min_value=0, max_value=100, format="%d%%"),
    "Estado": st.column_config.SelectboxColumn("Estado", options=["Iniciado", "En Progreso", "Detenido", "Terminado"],
                                               width="small"),
    "Sobrestante": st.column_config.TextColumn("Sobrestante", width="medium")
}

edited_df = st.data_editor(
    df,
    column_config=column_config,
    use_container_width=True,
    num_rows="dynamic",
    key="editor_proyectos",
    hide_index=True
)

needs_update = False
if not edited_df.empty:
    mask_update = (edited_df['Estado'] == 'Terminado') & (edited_df['Progreso'] != 100)
    if mask_update.any():
        edited_df.loc[mask_update, 'Progreso'] = 100
        needs_update = True

if needs_update:
    st.session_state.df_proyectos = edited_df
    st.rerun()
else:
    st.session_state.df_proyectos = edited_df

# --- 9. GRÁFICOS ---
col_g1, col_g2 = st.columns([1, 1])

df_viz = df.copy()

if not df_viz.empty:
    # --- ELIMINAR DUPLICADOS PARA EVITAR VARIAS BARRAS POR SIGEST ---
    df_plot = df_viz.drop_duplicates(subset=['Sigest'], keep='last')


    # Preparamos los datos para el gráfico 1 con lógica de colores personalizada
    def get_grupo_color(row):
        if row['Progreso'] >= 100:
            return "Terminado (100%)"
        elif row['Estado'] == "Detenido":
            return "Detenido"
        elif row['Estado'] == "En Progreso":  
            return "En Progreso"
        else:
            return "Iniciado"


    df_plot['Grupo_Color'] = df_plot.apply(get_grupo_color, axis=1)

    with col_g1:
        st.markdown("### Avance por Proyecto")
        df_sorted = df_plot.sort_values('Progreso', ascending=True)

        fig_avance = px.bar(
            df_sorted,
            x='Progreso',
            y='Sigest',
            orientation='h',
            color='Grupo_Color',
            text='Progreso',
            template="plotly_dark",
            title="% Avance Actual",
            color_discrete_map={
                "Terminado (100%)": "#00FF41",
                "Detenido": "#FF0033",
                "En Progreso": "#FFFF00",
                "Iniciado": "#00CCFF"
            }
        )

        # AJUSTES FINALES DE VISUALIZACIÓN
        fig_avance.update_layout(
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)',
            margin=dict(l=30, r=10, t=40, b=10),
            xaxis_title="",
            yaxis_title="",
            showlegend=False, 
            xaxis=dict(showgrid=False),
            yaxis=dict(showgrid=False)
        )

        # Texto DENTRO de la barra
        fig_avance.update_traces(
            textposition='inside',
            textfont=dict(color='white', size=11),
            insidetextanchor='end' 
        )

        st.plotly_chart(fig_avance, use_container_width=True)

    with col_g2:
        st.markdown("### Distribución por Estado")
        estado_counts = df_viz['Estado'].value_counts().reset_index()
        estado_counts.columns = ['Estado', 'Cantidad']

        fig_dist = px.bar(
            estado_counts,
            x='Estado',
            y='Cantidad',
            color='Estado',
            text='Cantidad',
            template="plotly_dark",
            title="Cantidad de Proyectos",
            color_discrete_map={
                "Terminado": "#00FF41",
                "En Progreso": "#FFFF00",
                "Iniciado": "#00CCFF",
                "Detenido": "#FF0033"
            }
        )
        fig_dist.update_layout(
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)',
            margin=dict(l=10, r=10, t=40, b=10),
            showlegend=False,
            xaxis_title="",
            yaxis_title="",
            xaxis=dict(showgrid=False),
            yaxis=dict(showgrid=False)
        )
        fig_dist.update_traces(textfont_size=12, textangle=0, textposition="outside")
        st.plotly_chart(fig_dist, use_container_width=True)
