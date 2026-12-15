"""
app.py — Generador de Cuadros de Subejercicio (DGAPSGB)
==========================================================
Streamlit app: sube el MAP, ajusta los filtros, revisa el resumen general
y descarga el Excel con un cuadro por cada UR+Pp.
"""

import datetime

import pandas as pd
import streamlit as st

import cuadros_lib as lib

st.set_page_config(page_title="Cuadros de Subejercicio", layout="wide")

BURGUNDY = "#9F2241"
CAFE = "#BC955C"
CREAM = "#F6F2EB"

st.markdown(
    f"""
    <style>
    .stApp {{ background-color: {CREAM}; }}
    h1, h2, h3 {{ color: {BURGUNDY}; }}
    .stButton>button, .stDownloadButton>button {{
        background-color: {BURGUNDY}; color: white; border: none;
    }}
    .stButton>button:hover, .stDownloadButton>button:hover {{
        background-color: {CAFE}; color: white;
    }}
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("Generador de Cuadros de Subejercicio")
st.caption("Sube el MAP (CSV o XLSX), ajusta los filtros y descarga el Excel con un cuadro por UR+Pp.")

# ── Sidebar: filtros ─────────────────────────────────────────────────────────
with st.sidebar:
    st.header("Archivo")
    archivo = st.file_uploader("MAP (CSV o XLSX)", type=["csv", "xlsx"])

    st.header("Filtros de selección")
    disp_minimo = st.number_input(
        "MDP mínimo de disponible por capítulo",
        min_value=0.0, value=1.0, step=0.1,
        help="Un capítulo se incluye solo si su disponible (Modificado − Ejercido) es mayor o igual a este monto, en millones de pesos."
    )
    capitulo_min = st.number_input(
        "Capítulo mínimo a considerar",
        min_value=1000, max_value=9000, value=1000, step=1,
        help="Los capítulos por debajo de este valor se excluyen (por default 1000, para incluir desde Servicios personales)."
    )
    capitulo_max = st.number_input(
        "Capítulo máximo a considerar",
        min_value=1000, max_value=9000, value=4999, step=1,
        help="Los capítulos por arriba de este valor se excluyen (por default 4999, para dejar fuera Inversión 5000/6000/7000, que se reporta aparte)."
    )

    st.header("Lista manual (opcional)")
    st.caption("Si la llenas, solo se generan estas combinaciones UR,Pp. Un renglón por combinación, formato UR,Pp — ej. 923,S318")
    lista_manual_txt = st.text_area("UR,Pp por renglón", value="", height=100, label_visibility="collapsed")

    st.header("Periodo")
    modo_fecha = st.radio("Fecha de corte", ["Detectar del nombre del archivo", "Especificar manualmente"], index=0)
    corte_manual = None
    if modo_fecha == "Especificar manualmente":
        corte_manual = st.date_input("Último día del periodo", value=datetime.date.today())

def _parse_lista_manual(txt):
    combos = []
    for line in txt.strip().splitlines():
        line = line.strip()
        if not line:
            continue
        parts = [p.strip() for p in line.split(",")]
        if len(parts) != 2:
            continue
        ur_raw, pp = parts
        ur = int(ur_raw) if ur_raw.lstrip("-").isdigit() else ur_raw
        combos.append((ur, pp))
    return combos

lista_manual = _parse_lista_manual(lista_manual_txt)

if archivo is None:
    st.info("Sube el archivo MAP para comenzar.")
    st.stop()

# ── Determinar corte ──────────────────────────────────────────────────────────
if modo_fecha == "Detectar del nombre del archivo":
    corte = lib.parse_fecha(archivo.name)
    if corte is None:
        st.warning("No se pudo detectar la fecha de corte del nombre del archivo. Usa 'Especificar manualmente' en la barra lateral.")
        st.stop()
else:
    corte = corte_manual

cm, anio, periodo_label, fecha_corte_str, fecha_rep_str = lib.periodo_info(corte)

st.markdown(f"**Corte:** {fecha_corte_str}  |  **Periodo:** {periodo_label}  |  **Fecha de reporte:** {fecha_rep_str}")

# ── Procesar ──────────────────────────────────────────────────────────────────
with st.spinner("Leyendo y calculando…"):
    try:
        df = lib.leer_y_calcular(archivo, archivo.name, cm)
    except Exception as e:
        st.error(f"No se pudo leer el archivo: {e}")
        st.stop()
    grp = lib.agregar(df)
    caps_sel = lib.seleccionar(grp, disp_minimo, capitulo_min, capitulo_max, lista_manual)

if caps_sel.empty:
    st.warning("No hay combinaciones que cumplan los filtros actuales.")
    st.stop()

resumen = lib.resumen_general(caps_sel)

# ── Resumen general ────────────────────────────────────────────────────────────
st.subheader("Resumen general")

n_combos = len(resumen[["UR", "PP"]].drop_duplicates())
total_mod = resumen["MOD_MDP"].sum()
total_disp = resumen["DISP_MDP"].sum()

c1, c2, c3 = st.columns(3)
c1.metric("Combinaciones UR + Pp", n_combos)
c2.metric("Modificado total (MDP)", f"{total_mod:,.1f}")
c3.metric("Disponible total (MDP)", f"{total_disp:,.1f}")

resumen_fmt = resumen.copy()
resumen_fmt["MOD_MDP"] = resumen_fmt["MOD_MDP"].round(1)
resumen_fmt["EJE_MDP"] = resumen_fmt["EJE_MDP"].round(1)
resumen_fmt["DISP_MDP"] = resumen_fmt["DISP_MDP"].round(1)
resumen_fmt["PCT"] = resumen_fmt["PCT"].round(1)
resumen_fmt = resumen_fmt.rename(columns={
    "UR": "UR", "UR_Nombre": "Unidad Responsable", "PP": "Pp", "PP_Nombre": "Programa presupuestario",
    "CAPITULO": "Capítulo", "CAP_Nombre": "Denominación del capítulo",
    "MOD_MDP": "Modificado (MDP)", "EJE_MDP": "Ejercido (MDP)", "DISP_MDP": "Disponible (MDP)", "PCT": "% disp/mod",
})

st.dataframe(
    resumen_fmt,
    use_container_width=True,
    hide_index=True,
    column_config={
        "Capítulo": st.column_config.NumberColumn(format="%d"),
        "% disp/mod": st.column_config.NumberColumn(format="%.1f%%"),
        "Modificado (MDP)": st.column_config.NumberColumn(format="%.1f"),
        "Ejercido (MDP)": st.column_config.NumberColumn(format="%.1f"),
        "Disponible (MDP)": st.column_config.NumberColumn(format="%.1f"),
    },
)

# ── Disponible por programa ───────────────────────────────────────────────────
st.subheader("Disponible por programa presupuestario")
st.caption("Suma de todas las UR y capítulos seleccionados de cada Pp, ordenado de mayor a menor disponible.")

por_pp = lib.resumen_por_programa(caps_sel)
total_row = pd.DataFrame([{
    "PP": "TOTAL", "PP_Nombre": "", "URs": "",
    "ORI_MDP": por_pp["ORI_MDP"].sum(), "MOD_MDP": por_pp["MOD_MDP"].sum(),
    "EJE_MDP": por_pp["EJE_MDP"].sum(), "DISP_MDP": por_pp["DISP_MDP"].sum(),
}])
tm = total_row.at[0, "MOD_MDP"]
total_row["PCT_DISP"] = total_row["DISP_MDP"] / tm * 100 if tm else 0
total_row["PCT_EJE"] = total_row["EJE_MDP"] / tm * 100 if tm else 0
por_pp_fmt = pd.concat([por_pp, total_row], ignore_index=True)
for c in ["ORI_MDP", "MOD_MDP", "EJE_MDP", "DISP_MDP", "PCT_DISP", "PCT_EJE"]:
    por_pp_fmt[c] = por_pp_fmt[c].astype(float).round(1)
por_pp_fmt = por_pp_fmt.rename(columns={
    "PP": "Pp", "PP_Nombre": "Programa presupuestario", "URs": "UR",
    "ORI_MDP": "Aprobado (MDP)", "MOD_MDP": "Modificado (MDP)", "EJE_MDP": "Ejercido (MDP)",
    "DISP_MDP": "Disponible (MDP)", "PCT_DISP": "% disp/mod", "PCT_EJE": "% eje/mod",
})

st.dataframe(
    por_pp_fmt,
    use_container_width=True,
    hide_index=True,
    column_config={
        "Aprobado (MDP)": st.column_config.NumberColumn(format="%.1f"),
        "Modificado (MDP)": st.column_config.NumberColumn(format="%.1f"),
        "Ejercido (MDP)": st.column_config.NumberColumn(format="%.1f"),
        "Disponible (MDP)": st.column_config.NumberColumn(format="%.1f"),
        "% disp/mod": st.column_config.NumberColumn(format="%.1f%%"),
        "% eje/mod": st.column_config.NumberColumn(format="%.1f%%"),
    },
)

# ── Descarga ──────────────────────────────────────────────────────────────────
st.subheader("Descargar")

with st.spinner("Generando el Excel…"):
    xlsx_bytes, n_hojas = lib.generar_workbook(caps_sel, anio, periodo_label, fecha_corte_str, fecha_rep_str)

periodo_safe = periodo_label.replace(" ", "_").replace("-", "_")
nombre_salida = f"Cuadros_Subejercicio_{periodo_safe}_{anio}.xlsx"

st.download_button(
    label=f"Descargar Excel ({n_hojas} hojas)",
    data=xlsx_bytes,
    file_name=nombre_salida,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
