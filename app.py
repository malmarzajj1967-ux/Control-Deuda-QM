import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Control Deuda QM", layout="wide")

st.markdown("""
<style>
.block-container{padding:1rem .8rem}
h1{color:#0b3d66}
[data-testid="stMetric"]{background:#eef5fb;border:1px solid #cfe3f3;
border-radius:14px;padding:12px}
.stTabs [data-baseweb="tab"]{font-size:17px;font-weight:700}
</style>
""", unsafe_allow_html=True)

COLUMNAS = [
"EECC","Zonal","Delegacion","Fecha envío","Fecha ejecución","Descripción",
"Estado de Pago","Monto","Estatus","Obs. Estatus","Status de la Deuda",
"Tipo Costo","Nivel 1 Costo","Nivel 2 Costo","Nivel 3 Costo",
"Objeto de Imputación","N° ID (Cotalcker)","N° OC","N° Folio (Portal)",
"Folio Planilla Emergencia","N° HES","Supervisor CGE","Proceso EJEC",
"Documento","Fecha Hes","Mes Hes","Año HES","Status Folio",
"Fecha Ingreso Folio","Mes de Ingreso Folio","Fecha Hoy","Sub-Estado",
"Cantidad de Dias de folio","Antigüedad de Folios","EDP Con OC (Si/No)",
"EDP con Folio (Si/No)","Mes Ejecución","Año Ingreso Folio","Area Gestión"
]

st.title("📊 Control Deuda QM")
st.caption("Resumen, Folio y Pago desde una sola base")

archivo = st.file_uploader("Sube el Excel de la deuda", type=["xlsx","xlsm"])

if not archivo:
    st.info("Sube el archivo Excel para comenzar.")
    st.stop()

@st.cache_data(show_spinner="Cargando base...")
def cargar(f):
    df = pd.read_excel(f, sheet_name=0)
    df = df.iloc[:, :len(COLUMNAS)]
    df.columns = COLUMNAS[:len(df.columns)]
    df["Monto"] = pd.to_numeric(df["Monto"], errors="coerce").fillna(0)
    return df

df = cargar(archivo)
f = df.copy()

st.sidebar.header("🔎 Filtros")

def filtro(col):
    global f
    vals = sorted(f[col].dropna().astype(str).unique())
    sel = st.sidebar.multiselect(col, vals)
    if sel:
        f = f[f[col].astype(str).isin(sel)]

for c in ["Zonal","Delegacion","Tipo Costo","Estado de Pago","Estatus",
          "Status de la Deuda","Status Folio","Mes Ejecución",
          "Año Ingreso Folio","Supervisor CGE","Area Gestión"]:
    filtro(c)

buscar = st.sidebar.text_input("Buscar texto, OC, folio o HES")
if buscar:
    f = f[f.astype(str).apply(
        lambda r: buscar.lower() in " ".join(r).lower(), axis=1)]

def dinero(x):
    return "$" + f"{x:,.0f}".replace(",", ".")

def descargar(datos, nombre):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        datos.to_excel(w, index=False, sheet_name="Filtrado")
    st.download_button("⬇️ Descargar Excel filtrado", out.getvalue(),
        file_name=nombre,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

tab1, tab2, tab3 = st.tabs(["📌 Resumen", "🧾 Folio", "💰 Pago"])

with tab1:
    c1, c2, c3 = st.columns(3)
    c1.metric("Registros", f"{len(f):,}".replace(",", "."))
    c2.metric("Monto total", dinero(f["Monto"].sum()))
    con_folio = f["N° Folio (Portal)"].notna() & (f["N° Folio (Portal)"].astype(str).str.strip() != "")
    c3.metric("Con folio", int(con_folio.sum()))

    st.subheader("Monto por Tipo Costo")
    st.bar_chart(f.groupby("Tipo Costo")["Monto"].sum())

    st.subheader("Monto por Estado de Pago")
    st.bar_chart(f.groupby("Estado de Pago")["Monto"].sum())

    st.dataframe(f, use_container_width=True, height=450)
    descargar(f, "deuda_filtrada.xlsx")

with tab2:
    excluir = ["Hes Liberada", "Rechazada", "Rechazada SSPP"]
    folio = f[~f["Estatus"].astype(str).str.strip().isin(excluir)].copy()

    c1, c2, c3 = st.columns(3)
    c1.metric("Folios válidos", len(folio))
    c2.metric("Monto", dinero(folio["Monto"].sum()))
    sin = folio["N° Folio (Portal)"].isna() | (folio["N° Folio (Portal)"].astype(str).str.strip() == "")
    c3.metric("Sin folio", int(sin.sum()))

    cols = ["EECC","Zonal","Delegacion","Descripción","Monto","Estatus",
            "Tipo Costo","N° OC","N° Folio (Portal)",
            "Folio Planilla Emergencia","N° HES","Status Folio",
            "Fecha Ingreso Folio","Mes de Ingreso Folio",
            "Cantidad de Dias de folio","Antigüedad de Folios",
            "EDP con Folio (Si/No)"]
    st.dataframe(folio[cols], use_container_width=True, height=500)
    descargar(folio[cols], "folios_filtrados.xlsx")

with tab3:
    c1, c2 = st.columns(2)
    c1.metric("Registros", len(f))
    c2.metric("Monto", dinero(f["Monto"].sum()))

    st.subheader("Monto por Estado de Pago")
    resumen = f.groupby("Estado de Pago", dropna=False).agg(
        Registros=("Monto","size"), Monto=("Monto","sum")).reset_index()
    st.dataframe(resumen, use_container_width=True)

    cols = ["EECC","Zonal","Delegacion","Fecha envío","Fecha ejecución",
            "Descripción","Estado de Pago","Monto","Estatus",
            "Status de la Deuda","Tipo Costo","N° OC",
            "N° Folio (Portal)","N° HES","EDP Con OC (Si/No)",
            "EDP con Folio (Si/No)","Mes Ejecución"]
    st.dataframe(f[cols], use_container_width=True, height=500)
    descargar(f[cols], "pagos_filtrados.xlsx")
