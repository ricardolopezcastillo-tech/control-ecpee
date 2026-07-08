import streamlit as st
import pandas as pd
import numpy as np
import io
from openpyxl import load_workbook
import plotly.express as px

ARCHIVO_HISTORICO = "Historico_ECPEE.xlsx"

ANIO_EDITABLE = 2026

st.set_page_config(page_title="Control Indicadores ECPEE", page_icon="📊", layout="wide")

st.title("📊 EJECUCION Y CUMPLIMIENTO DEL PROGRAMA DE ENTRENAMIENTO ESPECIALIZADO ECPEE")
st.write("Gestiona las Metas, Reales y Encuestas de Reacción en tiempo real.")
ARCHIVO_HISTORICO = "Historico_ECPEE.xlsx"

from datetime import datetime

ANIO_EDITABLE = datetime.now().year

lista_anios = list(range(2020, ANIO_EDITABLE + 1))

anio = st.sidebar.selectbox(
    "Seleccione Año",
    lista_anios,
    index=len(lista_anios) - 1
)
st.sidebar.markdown("---")

nuevo_anio = st.sidebar.number_input(
    "Crear Año",
    min_value=2027,
    max_value=2100,
    value=2027
)

if st.sidebar.button("🆕 Crear Año Nuevo"):

    crear_nuevo_anio(nuevo_anio)

    st.sidebar.success(
        f"Año {nuevo_anio} creado correctamente"
    )

# 1. CONFIGURACIÓN DE MESES BASE
meses = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]
def cargar_anio(anio):

    excel = pd.ExcelFile(ARCHIVO_HISTORICO)

    df_encuestas = pd.read_excel(
        excel,
        sheet_name=f"ENCUESTAS_{anio}",
        index_col=0
    )

    df_meta = pd.read_excel(
        excel,
        sheet_name=f"META_{anio}",
        index_col=0
    )

    df_real = pd.read_excel(
        excel,
        sheet_name=f"REAL_{anio}",
        index_col=0
    )

    return df_encuestas, df_meta, df_real


def guardar_anio(anio):

   def crear_nuevo_anio(anio_nuevo):

    wb = load_workbook(ARCHIVO_HISTORICO)

    hojas_base = {
        "ENCUESTAS": "ENCUESTAS_2026",
        "META": "META_2026",
        "REAL": "REAL_2026"
    }

    for prefijo, hoja_base in hojas_base.items():

        nombre_nuevo = f"{prefijo}_{anio_nuevo}"

        if nombre_nuevo not in wb.sheetnames:

            hoja_origen = wb[hoja_base]

            hoja_nueva = wb.copy_worksheet(hoja_origen)

            hoja_nueva.title = nombre_nuevo

    wb.save(ARCHIVO_HISTORICO)



def crear_nuevo_anio(anio_nuevo):

    wb = load_workbook(ARCHIVO_HISTORICO)

    hojas_base = {
        "ENCUESTAS": "ENCUESTAS_2026",
        "META": "META_2026",
        "REAL": "REAL_2026"
    }

    for prefijo, hoja_base in hojas_base.items():

        nombre_nuevo = f"{prefijo}_{anio_nuevo}"

        if nombre_nuevo not in wb.sheetnames:

            hoja_origen = wb[hoja_base]

            hoja_nueva = wb.copy_worksheet(hoja_origen)

            hoja_nueva.title = nombre_nuevo

    wb.save(ARCHIVO_HISTORICO)


# Cargar información del año seleccionado

if (
    "anio_cargado" not in st.session_state
    or st.session_state.anio_cargado != anio
):

    df_encuestas, df_meta, df_real = cargar_anio(anio)

    st.session_state["df_encuestas"] = df_encuestas
    st.session_state["df_meta"] = df_meta
    st.session_state["df_real"] = df_real

    st.session_state["anio_cargado"] = anio


ANIO_EDITABLE = 2026
editable = (anio == ANIO_EDITABLE)

if "df_encuestas" not in st.session_state:
    st.error("No se pudo cargar ENCUESTAS")
    st.stop()

if "df_meta" not in st.session_state:
    st.error("No se pudo cargar META")
    st.stop()

if "df_real" not in st.session_state:
    st.error("No se pudo cargar REAL")
    st.stop()    
   

# 2. PROCESAMIENTO MATEMÁTICO INTEGRADO (GLOBAL)
promedios_acumulados_per = []
for idx_mes, mes in enumerate(meses):
    sub_matriz = st.session_state.df_encuestas[meses[:idx_mes + 1]]
    total_valores = sub_matriz.values.flatten()
    valores_validos = total_valores[pd.notnull(total_valores)]
    promedios_acumulados_per.append(round(valores_validos.mean(), 3) if len(valores_validos) > 0 else 0.0)

m_mensuales = st.session_state.df_meta.loc["HORAS COMPROMETIDAS MENSUALES"].fillna(0).values.astype(float)
m_prog_anuales = st.session_state.df_meta.loc["HORAS PROGRAMADAS ANUALES"].fillna(1).values.astype(float)
m_meta_final = st.session_state.df_meta.loc["META FINAL"].fillna(0).values.astype(float)
m_hts = pd.Series(m_mensuales).cumsum().values

m_programada = []
for i in range(12):
    m_programada.append(round((m_hts[i] / m_prog_anuales[i]) * m_meta_final[i], 2) if m_prog_anuales[i] > 0 else 0.0)

df_meta_final = pd.DataFrame([m_mensuales, m_hts, m_prog_anuales, m_meta_final, m_programada], columns=meses, index=["HORAS COMPROMETIDAS MENSUALES", "HORAS HOMBRE TOTALES DE SESIÓN (HTS) [Auto]", "HORAS PROGRAMADAS ANUALES", "META FINAL", "META PROGRAMADA [Auto]"])

r_mensuales = st.session_state.df_real.loc["HORAS MENSUALES DE CAPACITACION"].fillna(0).values.astype(float)
r_hcs = st.session_state.df_real.loc["HCS= HORAS COMPROMETIDAS DE SESIÓN"].fillna(1).values.astype(float)
r_hca = st.session_state.df_real.loc["HCA= HORAS CANCELADAS ACUMULADAS"].fillna(0).values.astype(float)
r_has = pd.Series(r_mensuales).cumsum().values
r_per = np.array(promedios_acumulados_per)

real_ecpee = []
for i in range(12):
    denominador = r_hcs[i] - r_hca[i]
    real_ecpee.append(round(((r_has[i] / denominador) * 100 * 0.7) + (r_per[i] * 0.3), 2) if denominador > 0 else 0.0)

df_real_final = pd.DataFrame([r_mensuales, r_has, r_hcs, r_hca, r_per, [0.7]*12, [0.3]*12, real_ecpee], columns=meses, index=["HORAS MENSUALES DE CAPACITACION", "HAS= HORAS HOMBRE ACUMULADAS DE SESIÓN [Auto]", "HCS= HORAS COMPROMETIDAS DE SESIÓN", "HCA= HORAS CANCELADAS ACUMULADAS", "PER= PROMEDIO ACUMULADO DE ENCUESTAS [Auto]", "F1", "F2", "REAL ECPEE [Auto]"])

# 3. PESTAÑAS PRINCIPALES DE NAVEGACIÓN
tab_encuestas, tab_meta, tab_real, tab_ejecutivo = st.tabs(
    [
        "📝 Encuestas de Reacción",
        "🎯 Control META",
        "📈 Control REAL",
        "📊 Resumen Ejecutivo"
    ]
)

# --- PESTAÑA 1: ENCUESTAS DE REACCIÓN ---
with tab_encuestas:
    st.subheader("📋 Resultados de la Encuestas de Reacción por Operador")
    
    with st.form("formulario_encuestas"):
        st.write("✨ **Gestión de Operadores:** Agrega un nuevo integrante escribiendo su nombre o selecciona uno existente para darlo de baja.")
        
        # Columnas visuales para separar la sección de Alta y la sección de Baja
        col_alta, col_baja = st.columns(2)
        
        with col_alta:
            nuevo_op = st.text_input("Nombre del nuevo operador:")
            
        with col_baja:
            # [MEJORA] Menú dinámico que extrae en tiempo real la lista de nombres para borrar
            operador_a_borrar = st.selectbox("Selecciona un operador para dar de baja:", options=["---"] + list(st.session_state.df_encuestas.index))
        
        # Tabla interactiva estilo Excel
        df_encuestas_editado = st.data_editor(st.session_state.df_encuestas, use_container_width=True, height=350)
        
        btn_guardar_encuestas = st.form_submit_button("💾 Aplicar Cambios y Actualizar Lista", type="primary")
        
if btn_guardar_encuestas:

    if nuevo_op and nuevo_op not in df_encuestas_editado.index:
        nueva_fila = pd.DataFrame(
            [[np.nan] * 12],
            columns=meses,
            index=[nuevo_op]
        )

        df_encuestas_editado = pd.concat(
            [df_encuestas_editado, nueva_fila]
        )

    if (
        operador_a_borrar != "---"
        and operador_a_borrar in df_encuestas_editado.index
    ):
        df_encuestas_editado = df_encuestas_editado.drop(
            index=operador_a_borrar
        )

    st.session_state.df_encuestas = df_encuestas_editado

    guardar_anio(anio)

    st.rerun()

df_resumen_per = pd.DataFrame(
    [promedios_acumulados_per],
    columns=meses,
    index=["PER ACUMULADO [Auto]"]
)

st.subheader("📈 Promedio Acumulado de Encuestas")

st.dataframe(
    df_resumen_per.style
    .format("{:.2f}")
    .set_properties(
        **{
            "font-size": "28px",
            "font-weight": "bold"
        }
    ),
    use_container_width=True
)

# --- PESTAÑA 2: METAS ---
with tab_meta:
    st.subheader("🎯 Metas por año GCA")

    with st.form("formulario_metas"):

        df_meta_editado = st.data_editor(
            st.session_state.df_meta,
            use_container_width=True
        )

        btn_guardar_metas = st.form_submit_button(
            "💾 Guardar y Calcular Metas",
            type="primary"
        )

        if btn_guardar_metas:

            st.session_state.df_meta = df_meta_editado

            guardar_anio(anio)

            st.rerun()

    def color_meta(row):
        return [
            'background-color: #e8f5e9; color: #1b5e20; font-weight: bold'
            if "[Auto]" in row.name else ''
            for _ in row
        ]

    st.dataframe(
        df_meta_final.style.apply(color_meta, axis=1).format(precision=2),
        use_container_width=True
    )

# --- PESTAÑA 3: REAL ---
with tab_real:
    st.subheader("📈 Panel del Real")

    with st.form("formulario_reales"):

        df_real_editado = st.data_editor(
            st.session_state.df_real,
            use_container_width=True
        )

        btn_guardar_reales = st.form_submit_button(
            "💾 Guardar y Calcular Real",
            type="primary"
        )

        if btn_guardar_reales:

            st.session_state.df_real = df_real_editado

            guardar_anio(anio)

            st.rerun()

    def color_real(row):
        return [
            'background-color: #fff3e0; color: #e65100; font-weight: bold'
            if "[Auto]" in row.name else ''
            for _ in row
        ]

    st.dataframe(
        df_real_final.style.apply(color_real, axis=1).format(precision=2),
        use_container_width=True
    )

# --- PESTAÑA RESUMEN EJECUTIVO ---

with tab_ejecutivo:

    st.subheader("📊 Resumen Ejecutivo ECPEE")

    ultimo_real = round(real_ecpee[-1], 2)

    ultima_meta = round(m_programada[-1], 2)

    promedio_encuestas = round(
        promedios_acumulados_per[-1],
        2
    )

    col1, col2, col3 = st.columns(3)

    with col1:
        st.metric(
            "🎯 Meta Programada",
            ultima_meta
        )

    with col2:
        st.metric(
            "📈 Real ECPEE",
            ultimo_real
        )

    with col3:
        st.metric(
            "📝 Promedio Encuestas",
            f"{promedio_encuestas}%"
        )

    st.markdown("---")

    if ultimo_real >= ultima_meta:

        st.success(
            f"✅ Cumplimiento logrado: "
            f"{ultimo_real:.2f}"
        )

    else:

        st.warning(
            f"⚠️ Debajo de Meta: "
            f"{ultimo_real:.2f}"
        )

    st.markdown("---")

    st.subheader(
        "📈 Meta Programada vs Real ECPEE"
    )

df_ejecutivo = pd.DataFrame(
    {
        "MES": meses,
        "Meta Programada": m_programada,
        "Real ECPEE": real_ecpee
    }
)

fig = px.line(
    df_ejecutivo,
    x="MES",
    y=["Meta Programada", "Real ECPEE"],
    markers=True,
    color_discrete_sequence=[
        "#E53935",  # Meta = Rojo
        "#2E7D32"   # Real = Verde
    ]
)

fig.update_traces(
    line=dict(width=6),
    marker=dict(size=12)
)

fig.update_layout(
    title="📈 Meta Programada vs Real ECPEE",
    xaxis_title="Mes",
    yaxis_title="Valor",
    legend_title="Indicador",
    plot_bgcolor="white",
    paper_bgcolor="white",
    font=dict(
        size=16,
        color="black"
    ),
    title_x=0.5
)

st.plotly_chart(
    fig,
    use_container_width=True
)

# --- 4. GRÁFICA COMPARATIVA CRONOLÓGICA ---
#st.markdown("---")
#st.markdown("### 📊 Gráfica Comparativa: Meta Programada vs Real ECPEE")
#df_lineas = pd.DataFrame({"Meta Programada": m_programada, "Real ECPEE": real_ecpee}, index=[f"{str(i+1).zfill(2)}-{m}" for i, m in enumerate(meses)])
#st.line_chart(df_lineas, use_container_width=True)

# --- 5. BOTÓN DE DESCARGA A EXCEL ---
st.markdown("---")
st.markdown("### 📥 Exportar Reporte de Gestión")
output = io.BytesIO()
with pd.ExcelWriter(output, engine='openpyxl') as writer:
    st.session_state.df_encuestas.to_excel(writer, sheet_name='Encuestas de Reacción')
    df_meta_final.to_excel(writer, sheet_name='Matriz de Metas')
    df_real_final.to_excel(writer, sheet_name='Matriz de Reales')
st.download_button(label="📥 Descargar Reporte Completo en Excel (.xlsx)", data=output.getvalue(), file_name="Reporte_Indicadores_ECPEE.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
