import streamlit as st, pandas as pd, urllib.parse
st.set_page_config(page_title="Control Deuda OPEX CAPEX", layout="wide")
st.markdown("""<style>
.stApp{background:#f4f7fb}.card{background:linear-gradient(135deg,#062a4d,#0a4d68);color:white;
padding:22px;border-radius:18px}.card small{opacity:.8}.card h2{margin:4px 0;color:white}
h1,h2,h3{color:#062a4d}</style>""",unsafe_allow_html=True)
st.title("Panel de Control Deuda OPEX / CAPEX")
f=st.file_uploader("Sube el Excel de deuda",type=["xlsx","xls","txt"])
if not f: st.info("Sube el archivo para comenzar"); st.stop()
df=pd.read_excel(f,sheet_name="< Planilla >")
df.columns=[str(c).strip() for c in df.columns]
df["Tipo de Costo"]=df["Tipo de Costo"].astype(str).str.upper().str.strip()
df["Area Gestón"]=df["Area Gestón"].replace({"Front de Pago":"Soporte Proceso"}).fillna("Sin asignar")
for c in ["Fecha ejecución","Fecha Hes","Fecha Ingreso Folio"]:
    df[c]=pd.to_datetime(df[c],errors="coerce")
df["Año"]=df["Fecha ejecución"].dt.year
st.sidebar.header("Filtros")
sel={}
for col,label in [("Delegacion","Delegación"),("EECC","Empresa Contratista"),("Supervisor CGE","Gestor Responsable"),("Año","Año en ejercicio"),("Area Gestón","Área Responsable"),("Tipo de Costo","Tipo de Costo")]:
    sel[col]=st.sidebar.multiselect(label,sorted(df[col].dropna().astype(str).unique()))
if st.sidebar.button("Restablecer filtros"): st.rerun()
d=df.copy()
for col,vals in sel.items():
    if vals: d=d[d[col].astype(str).isin(vals)]
EXCL=["0.0. EDP Rechazado (irreversible)","4.0. EDP con HES Liberada"]
deuda=d[~d["Estatus"].isin(EXCL)]
pago=d[d["Estatus"]=="4.0. EDP con HES Liberada"]
c=deuda[deuda["Tipo de Costo"]=="CAPEX"]["Monto"].sum()
o=deuda[deuda["Tipo de Costo"]=="OPEX"]["Monto"].sum()
cols=st.columns(3)
for col,t,v in zip(cols,["Deuda CAPEX","Deuda OPEX","Deuda TOTAL"],[c,o,c+o]):
    col.markdown(f'<div class="card"><small>{t}</small><h2>${v:,.0f}</h2></div>'.replace(",","."),unsafe_allow_html=True)
resumen=urllib.parse.quote(f"Deuda total OPEX/CAPEX: ${c+o:,.0f}")
a,b,cc=st.columns(3)
a.download_button("Exportar deuda CSV",deuda.to_csv(index=False),"deuda.csv")
b.link_button("Compartir WhatsApp",f"https://wa.me/?text={resumen}")
cc.link_button("Compartir correo",f"mailto:?subject=Deuda OPEX CAPEX&body={resumen}")
def tabla(x,col,titulo):
    st.subheader(titulo)
    t=x.groupby(col,dropna=False)["Monto"].agg(Cantidad="count",Monto="sum").reset_index().sort_values("Monto",ascending=False)
    st.dataframe(t,use_container_width=True,hide_index=True)
    return t
tab1,tab2,tab3=st.tabs(["Deuda","Status Folio","Pago"])
with tab1:
    tabla(deuda,"Delegacion","Deuda por Delegación")
    tabla(deuda,"EECC","Deuda por Empresa Contratista")
    x=deuda.copy(); x["Mes"]=x["Fecha ejecución"].dt.to_period("M").astype(str)
    t=tabla(x,"Mes","Deuda por Mes de Ejecución"); st.bar_chart(t.set_index("Mes")["Monto"])
with tab2:
    est=st.multiselect("Status del Folio",sorted(d["Status Folio"].dropna().unique()))
    x=d[d["Status Folio"].isin(est)] if est else d
    tabla(x,"Status Folio","Cantidad y monto por Status del Folio")
    x=x.copy(); x["Días"]=(pd.Timestamp.today()-x["Fecha Ingreso Folio"]).dt.days
    x["Tramo"]=pd.cut(x["Días"],[-1,5,10,20,30,45,99999],labels=["0-5","5-10","10-20","20-30","30-45","Mayor a 45"])
    st.subheader("Folios por Delegación y tramo de días")
    st.dataframe(pd.crosstab(x["Delegacion"],x["Tramo"],margins=True),use_container_width=True)
with tab3:
    st.caption("Pago = 4.0. EDP con HES Liberada, mes según Fecha Hes")
    t1=tabla(pago,"Delegacion","Pago por Delegación"); st.bar_chart(t1.set_index("Delegacion")["Monto"])
    t2=tabla(pago,"EECC","Pago por Contratista"); st.bar_chart(t2.set_index("EECC")["Monto"])
    p=pago.copy(); p["Mes Pago"]=p["Fecha Hes"].dt.to_period("M").astype(str)
    t3=tabla(p,"Mes Pago","Pago por Mes"); st.bar_chart(t3.set_index("Mes Pago")["Monto"])
