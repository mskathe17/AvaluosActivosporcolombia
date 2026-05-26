import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime, date
import json
import os
import io

# ─── CONFIG ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Cuadro de Control - Gestión de Avalúos | APC",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

DATA_FILE = "data_seg.json"
DATA_CAL_FILE = "data_cal.json"
ADMIN_PASS = st.secrets.get("ADMIN_PASS", "apc2026")  # cambiar en secrets

# ─── FUNCIONES AUXILIARES ────────────────────────────────────────────────
def load_saved_data():
    seg, cal = None, None
    if os.path.exists(DATA_FILE):
        seg = pd.read_json(DATA_FILE)
        seg = ensure_dates(seg)
    if os.path.exists(DATA_CAL_FILE):
        cal = pd.read_json(DATA_CAL_FILE)
    return seg, cal

def save_data(seg, cal):
    seg.to_json(DATA_FILE, force_ascii=False, date_format="iso", date_unit="s")
    if cal is not None:
        cal.to_json(DATA_CAL_FILE, force_ascii=False)

def parse_excel(file):
    xls = pd.ExcelFile(file)
    # SEGUIMIENTO
    seg_name = next((s for s in xls.sheet_names if "seguimiento" in s.lower()), xls.sheet_names[0])
    seg = pd.read_excel(xls, sheet_name=seg_name, header=1)
    seg.columns = [str(c).strip() for c in seg.columns]
    # Rename if needed
    if "EMPRESA ASIGNADA" in seg.columns and "AVALUADOR ASIGNADO" not in seg.columns:
        seg = seg.rename(columns={"EMPRESA ASIGNADA": "AVALUADOR ASIGNADO"})
    seg = seg[seg["FMI"].notna() & (seg["FMI"].astype(str).str.strip() != "")]
    seg["FMI"] = seg["FMI"].astype(str).str.strip()
    # Convert date columns
    date_cols = [c for c in seg.columns if "FECHA" in c.upper()]
    for c in date_cols:
        seg[c] = pd.to_datetime(seg[c], errors="coerce")
    # CALIDAD
    cal = None
    cal_name = next((s for s in xls.sheet_names if "calidad" in s.lower()), None)
    if cal_name:
        cal = pd.read_excel(xls, sheet_name=cal_name, header=0)
        cal.columns = [str(c).strip() for c in cal.columns]
        cal = cal[cal["FMI"].notna() & (cal["FMI"].astype(str).str.strip() != "")]
        cal["FMI"] = cal["FMI"].astype(str).str.strip()
    return seg, cal

def safe_date_str(val):
    """Safely format any date value to YYYY-MM-DD string"""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return "-"
    try:
        ts = pd.Timestamp(val)
        if pd.isna(ts):
            return "-"
        return ts.strftime('%Y-%m-%d')
    except:
        return "-"

def ensure_dates(df):
    """Ensure all FECHA columns are proper datetime after loading from JSON"""
    date_cols = [c for c in df.columns if "FECHA" in c.upper()]
    for c in date_cols:
        df[c] = pd.to_datetime(df[c], errors="coerce", utc=True)
        # Remove timezone info to keep naive timestamps
        if df[c].dt.tz is not None:
            df[c] = df[c].dt.tz_localize(None)
    return df

def get_empresa(row):
    for col in ["AVALUADOR ASIGNADO", "EMPRESA ASIGNADA"]:
        if col in row.index and pd.notna(row[col]):
            return str(row[col]).strip()
    return ""

def get_revisor(row):
    col = "REVISOR DE CALIDAD ASIGNADO"
    if col in row.index and pd.notna(row[col]):
        return str(row[col]).strip()
    return ""

def get_inicio(row):
    for col in ["FECHA DE ASIGNACIÓN A  APC", "FECHA DE ASIGNACIÓN A APC"]:
        if col in row.index and pd.notna(row[col]):
            return row[col]
    return pd.NaT

def get_stage(row):
    if pd.notna(row.get("FECHA DE APROBACIÓN")): return "Aprobado cliente"
    if pd.notna(row.get("FECHA APROBADO")): return "Remitido a cliente"
    if pd.notna(row.get("ESTADO COMITÉ")) and str(row.get("ESTADO COMITÉ")).strip(): return "En comité"
    if pd.notna(row.get("ESTADO REVISION")) and str(row.get("ESTADO REVISION")).strip(): return "Revisado calidad"
    if pd.notna(row.get("FECHA DE ASIGNACION A CALIDAD")): return "En control calidad"
    if pd.notna(row.get("FECHA DE ENTREGA AVALUO A APC")): return "Entregado a APC"
    if pd.notna(row.get("FECHA DE VISITA")): return "Visitado"
    if get_empresa(row): return "Asignado"
    return "Pendiente"

STAGE_ORDER = ["Pendiente","Asignado","Visitado","Entregado a APC","En control calidad",
               "Revisado calidad","En comité","Remitido a cliente","Aprobado cliente"]
STAGE_COLORS = {"Pendiente":"#94a3b8","Asignado":"#0d7377","Visitado":"#185fa5",
                "Entregado a APC":"#d4920b","En control calidad":"#534ab7",
                "Revisado calidad":"#e85d3a","En comité":"#0f6e56",
                "Remitido a cliente":"#3b82f6","Aprobado cliente":"#059669"}

def days_between(a, b):
    try:
        ta = pd.Timestamp(a)
        tb = pd.Timestamp(b)
        if pd.isna(ta) or pd.isna(tb):
            return None
        d = (tb - ta).days
        # Solo descartar si es negativo o absurdamente grande (>3 años)
        if d < 0 or d > 1095:
            return None
        return d
    except:
        return None

def get_responsable(row):
    s = get_stage(row)
    e = get_empresa(row)
    r = get_revisor(row)
    if s == "Visitado": return f"{e} (pendiente entrega)"
    if s == "Entregado a APC": return "KATHE (asignar calidad)"
    if s == "En control calidad": return f"{r} (revisando)"
    if s == "Revisado calidad": return f"{e} (subsanar)"
    if s == "En comité": return "COMITÉ"
    if s == "Remitido a cliente": return "SAE (cliente)"
    return "-"

# ─── LOAD DATA ───────────────────────────────────────────────────────────
seg_saved, cal_saved = load_saved_data()

# ─── SIDEBAR ─────────────────────────────────────────────────────────────
with st.sidebar:
    st.image("https://img.icons8.com/color/48/combo-chart.png", width=40)
    st.markdown("### Activos por Colombia S.A.S.")
    st.caption("Cuadro de Control - Gestión de Avalúos")
    st.divider()

    # Admin upload
    with st.expander("🔐 Actualizar datos (admin)"):
        pwd = st.text_input("Contraseña", type="password", key="pwd")
        if pwd == ADMIN_PASS:
            uploaded = st.file_uploader("Cargar Excel", type=["xlsx","xls"], key="uploader")
            if uploaded:
                with st.spinner("Procesando..."):
                    seg_new, cal_new = parse_excel(uploaded)
                    save_data(seg_new, cal_new)
                    st.success(f"✅ {len(seg_new)} registros cargados")
                    st.rerun()
        elif pwd:
            st.error("Contraseña incorrecta")

    st.divider()

    # Filters
    st.markdown("**Filtros**")

# PDF generation function
def generate_pdf(dff, cal_df, f_emp, f_rev):
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), topMargin=15*mm, bottomMargin=10*mm, leftMargin=10*mm, rightMargin=10*mm)
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('Title2', parent=styles['Heading1'], fontSize=14, textColor=colors.HexColor("#0f2b46"))
    sub_style = ParagraphStyle('Sub2', parent=styles['Normal'], fontSize=8, textColor=colors.gray)
    cell_style = ParagraphStyle('Cell', parent=styles['Normal'], fontSize=7, leading=9)
    elements = []

    # Header
    elements.append(Paragraph("Activos por Colombia S.A.S. — Cuadro de Control Gestión de Avalúos", title_style))
    filtro_txt = f"Filtros: Avaluador={f_emp}, Revisor={f_rev} | Fecha: {date.today().strftime('%d/%m/%Y')} | {len(dff)} registros"
    elements.append(Paragraph(filtro_txt, sub_style))
    elements.append(Spacer(1, 6*mm))

    # KPIs
    today_ts = pd.Timestamp.now()
    total = len(dff)
    ent = dff["FECHA DE ENTREGA AVALUO A APC"].notna().sum() if "FECHA DE ENTREGA AVALUO A APC" in dff.columns else 0
    apr = dff["FECHA DE APROBACIÓN"].notna().sum() if "FECHA DE APROBACIÓN" in dff.columns else 0
    pe = ((dff["FECHA DE VISITA"].notna()) & (dff["FECHA DE ENTREGA AVALUO A APC"].isna())).sum() if "FECHA DE VISITA" in dff.columns else 0
    kpi_data = [["Total","Entregados","Aprobados","Pend. Entrega"],[str(total),str(ent),str(apr),str(pe)]]
    t = Table(kpi_data, colWidths=[60*mm]*4)
    t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor("#0f2b46")),('TEXTCOLOR',(0,0),(-1,0),colors.white),
                           ('FONTSIZE',(0,0),(-1,-1),9),('ALIGN',(0,0),(-1,-1),'CENTER'),('GRID',(0,0),(-1,-1),0.5,colors.lightgrey)]))
    elements.append(t)
    elements.append(Spacer(1, 6*mm))

    # Detail table
    elements.append(Paragraph("Detalle de Avalúos", ParagraphStyle('H2', parent=styles['Heading2'], fontSize=11)))
    headers = ["FMI","Código","Avaluador","Revisor","Etapa","Asig. APC","Visita","Entrega","Rev. Calidad","Estado","Comité","Aprobación","Días"]
    rows = [headers]
    for _, r in dff.iterrows():
        ini = get_inicio(r)
        fin = r.get("FECHA DE APROBACIÓN", pd.NaT)
        d = days_between(ini, fin if pd.notna(fin) else today_ts)
        rows.append([
            str(r.get("FMI","")).strip()[:15], str(r.get("CODIGO CLIENTE","")).strip()[:15],
            get_empresa(r)[:15], get_revisor(r)[:15], get_stage(r)[:15],
            safe_date_str(ini), safe_date_str(r.get("FECHA DE VISITA")),
            safe_date_str(r.get("FECHA DE ENTREGA AVALUO A APC")),
            safe_date_str(r.get("FECHA REVISION DE CALIDAD")),
            str(r.get("ESTADO REVISION",""))[:10] if pd.notna(r.get("ESTADO REVISION")) else "-",
            str(r.get("ESTADO COMITÉ",""))[:15] if pd.notna(r.get("ESTADO COMITÉ")) else "-",
            safe_date_str(r.get("FECHA DE APROBACIÓN")),
            f"{d}d" if d is not None else "-"
        ])
    cw = [20*mm,20*mm,20*mm,18*mm,18*mm,18*mm,18*mm,18*mm,18*mm,14*mm,18*mm,18*mm,12*mm]
    t2 = Table(rows, colWidths=cw, repeatRows=1)
    t2.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor("#0f2b46")),('TEXTCOLOR',(0,0),(-1,0),colors.white),
                            ('FONTSIZE',(0,0),(-1,-1),6.5),('FONTSIZE',(0,0),(-1,0),7),('ALIGN',(0,0),(-1,-1),'CENTER'),
                            ('GRID',(0,0),(-1,-1),0.3,colors.lightgrey),('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor("#f8fafc")])]))
    elements.append(t2)

    # Calidad page
    if cal_df is not None:
        elements.append(Spacer(1, 8*mm))
        elements.append(Paragraph("Calidad por Avaluador", ParagraphStyle('H2', parent=styles['Heading2'], fontSize=11)))
        fmis_f = set(dff["FMI"].astype(str).str.strip())
        cal_f = cal_df[cal_df["FMI"].astype(str).str.strip().isin(fmis_f)]
        cal_eval = cal_f[cal_f["CALIFICACION GENERAL INFORME"].notna()]
        if len(cal_eval):
            cal_rows = [["Avaluador","Evaluados","Forma","Fondo","General"]]
            for emp_name, grp in cal_eval.groupby(cal_eval["AVALUADOR ASIGNADO"].str.strip()):
                cal_rows.append([emp_name, str(len(grp)),
                    f"{round(grp['TOTAL FORMA'].mean()*100)}%", f"{round(grp['TOTAL FONDO'].mean()*100)}%",
                    f"{round(grp['CALIFICACION GENERAL INFORME'].mean()*100)}%"])
            t3 = Table(cal_rows, colWidths=[50*mm,25*mm,25*mm,25*mm,25*mm])
            t3.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor("#0d7377")),('TEXTCOLOR',(0,0),(-1,0),colors.white),
                                    ('FONTSIZE',(0,0),(-1,-1),8),('ALIGN',(0,0),(-1,-1),'CENTER'),('GRID',(0,0),(-1,-1),0.3,colors.lightgrey)]))
            elements.append(t3)

    doc.build(elements)
    buf.seek(0)
    return buf

# Use saved data or show message
if seg_saved is not None:
    df = seg_saved.copy()
else:
    st.info("👋 Aún no se han cargado datos. El administrador debe subir el Excel desde la barra lateral.")
    st.stop()

cal_df = cal_saved

# Ensure columns
df["_empresa"] = df.apply(get_empresa, axis=1)
df["_revisor"] = df.apply(get_revisor, axis=1)
df["_inicio"] = df.apply(get_inicio, axis=1)
df["_stage"] = df.apply(get_stage, axis=1)

# Sidebar filters
with st.sidebar:
    empresas = sorted(df["_empresa"].unique().tolist())
    f_emp = st.selectbox("Avaluador", ["Todos"] + empresas)

    revisores = sorted([r for r in df["_revisor"].unique().tolist() if r])
    f_rev = st.selectbox("Revisor", ["Todos"] + revisores)

    col1, col2 = st.columns(2)
    with col1:
        f_desde = st.date_input("Desde", value=None, key="fdesde")
    with col2:
        f_hasta = st.date_input("Hasta", value=None, key="fhasta")

    st.divider()
    st.caption(f"📅 {date.today().strftime('%d/%m/%Y')} | {len(df)} registros totales")

# Apply filters
dff = df.copy()
if f_emp != "Todos":
    dff = dff[dff["_empresa"] == f_emp]
if f_rev != "Todos":
    dff = dff[dff["_revisor"] == f_rev]
if f_desde:
    dff = dff[dff["_inicio"].notna() & (dff["_inicio"] >= pd.Timestamp(f_desde))]
if f_hasta:
    dff = dff[dff["_inicio"].notna() & (dff["_inicio"] <= pd.Timestamp(f_hasta))]

# ─── TABS ────────────────────────────────────────────────────────────────
# PDF download button
col_pdf, col_space = st.columns([1, 5])
with col_pdf:
    if st.button("📄 Descargar PDF"):
        with st.spinner("Generando PDF..."):
            pdf_buf = generate_pdf(dff, cal_df, f_emp, f_rev)
            st.download_button("⬇️ Descargar", data=pdf_buf, file_name=f"Cuadro_Control_Avaluos_{date.today().isoformat()}.pdf", mime="application/pdf")

tab1, tab2, tab3, tab4, tab5 = st.tabs(["📊 Panel General", "🔄 Pipeline", "⏱️ Tiempos", "✅ Calidad", "📋 Detalle"])

today = pd.Timestamp.now()

# ═══════════════════════════════════════════════════════════════════════
# TAB 1: PANEL GENERAL
# ═══════════════════════════════════════════════════════════════════════
with tab1:
    total = len(dff)
    entregados = dff["FECHA DE ENTREGA AVALUO A APC"].notna().sum()
    en_calidad = dff["FECHA DE ASIGNACION A CALIDAD"].notna().sum() if "FECHA DE ASIGNACION A CALIDAD" in dff.columns else 0
    aprobados = dff["FECHA DE APROBACIÓN"].notna().sum() if "FECHA DE APROBACIÓN" in dff.columns else 0
    pend_entrega = ((dff["FECHA DE VISITA"].notna()) & (dff["FECHA DE ENTREGA AVALUO A APC"].isna())).sum()

    dias_list = []
    for _, r in dff.iterrows():
        ini = get_inicio(r)
        fin = r.get("FECHA DE APROBACIÓN", pd.NaT)
        if pd.isna(fin): fin = today
        d = days_between(ini, fin)
        if d is not None and d >= 0: dias_list.append(d)
    avg_dias = round(sum(dias_list)/len(dias_list)) if dias_list else 0
    max_dias = max(dias_list) if dias_list else 0

    c1,c2,c3,c4,c5,c6 = st.columns(6)
    c1.metric("Total avalúos", total)
    c2.metric("Entregados", entregados, f"{round(entregados/total*100) if total else 0}%")
    c3.metric("En calidad", en_calidad)
    c4.metric("Aprobados", aprobados, f"{round(aprobados/total*100) if total else 0}%")
    c5.metric("Pend. entrega", pend_entrega)
    c6.metric("Prom. días", f"{avg_dias}d", f"Máx: {max_dias}d")

    # Stage bar
    stage_counts = dff["_stage"].value_counts()
    st.markdown("**Avance por etapa del flujo**")
    fig_bar = go.Figure()
    for s in STAGE_ORDER:
        c = stage_counts.get(s, 0)
        if c > 0:
            fig_bar.add_trace(go.Bar(x=[c], y=[""], orientation="h", name=s,
                                     marker_color=STAGE_COLORS[s], text=str(c),
                                     textposition="inside", hovertemplate=f"{s}: {c}<extra></extra>"))
    fig_bar.update_layout(barmode="stack", height=60, margin=dict(l=0,r=0,t=0,b=0),
                          showlegend=True, legend=dict(orientation="h", font=dict(size=10)),
                          xaxis=dict(showticklabels=False), yaxis=dict(showticklabels=False))
    st.plotly_chart(fig_bar, use_container_width=True)

    # Charts
    col_a, col_b = st.columns(2)
    with col_a:
        emp_counts = dff["_empresa"].value_counts().reset_index()
        emp_counts.columns = ["Avaluador", "Cantidad"]
        fig_pie = px.pie(emp_counts, values="Cantidad", names="Avaluador", hole=0.4,
                         color_discrete_sequence=["#0d7377","#e85d3a","#d4920b","#534ab7"])
        fig_pie.update_layout(height=280, margin=dict(l=0,r=0,t=30,b=0), title="Distribución por avaluador")
        st.plotly_chart(fig_pie, use_container_width=True)
    with col_b:
        stage_data = pd.DataFrame([(s, stage_counts.get(s,0)) for s in STAGE_ORDER if stage_counts.get(s,0)>0],
                                  columns=["Etapa","Cantidad"])
        fig_st = px.bar(stage_data, x="Cantidad", y="Etapa", orientation="h",
                        color="Etapa", color_discrete_map=STAGE_COLORS)
        fig_st.update_layout(height=280, margin=dict(l=0,r=0,t=30,b=0), title="Estado en el flujo",
                             showlegend=False)
        st.plotly_chart(fig_st, use_container_width=True)

    # Alertas
    alertas = []
    for _, r in dff.iterrows():
        fmi = str(r["FMI"]).strip()
        ini = get_inicio(r)
        dias = days_between(ini, today)
        rp = get_responsable(r)
        stg = get_stage(r)

        if dias and dias > 30 and pd.isna(r.get("FECHA DE APROBACIÓN")):
            alertas.append({"FMI": fmi, "Alerta": "Proceso > 30 días", "Días": dias, "Responsable": rp, "Etapa": stg})
        if pd.notna(r.get("FECHA DE VISITA")) and pd.isna(r.get("FECHA DE ENTREGA AVALUO A APC")):
            dv = days_between(r["FECHA DE VISITA"], today)
            if dv and dv > 10:
                alertas.append({"FMI": fmi, "Alerta": "Entrega pendiente post-visita", "Días": dv, "Responsable": get_empresa(r), "Etapa": "Visitado"})
        if "FECHA DE ASIGNACION A CALIDAD" in r.index and pd.notna(r.get("FECHA DE ASIGNACION A CALIDAD")) and pd.isna(r.get("FECHA REVISION DE CALIDAD")):
            dc = days_between(r["FECHA DE ASIGNACION A CALIDAD"], today)
            if dc and dc > 5:
                alertas.append({"FMI": fmi, "Alerta": "Revisión calidad pendiente", "Días": dc, "Responsable": get_revisor(r), "Etapa": "En control calidad"})
        if str(r.get("ESTADO REVISION","")).strip() == "DEVUELTO" and pd.notna(r.get("FECHA REVISION DE CALIDAD")) and pd.isna(r.get("FECHA SUBSANACION OBSERVACIONES 1")):
            ds = days_between(r["FECHA REVISION DE CALIDAD"], today)
            if ds and ds > 3:
                alertas.append({"FMI": fmi, "Alerta": "Subsanación pendiente", "Días": ds, "Responsable": get_empresa(r), "Etapa": "Devuelto"})
        if str(r.get("CARGADO EN SIGMA","")).strip() == "PENDIENTE" and pd.notna(r.get("FECHA DE APROBACIÓN")):
            alertas.append({"FMI": fmi, "Alerta": "Pendiente cargue SIGMA", "Días": "-", "Responsable": "Pedro Albor", "Etapa": "Aprobado"})

    if alertas:
        st.markdown(f"### 🚨 Alertas de gestión ({len(alertas)})")
        st.dataframe(pd.DataFrame(alertas), use_container_width=True, hide_index=True,
                     column_config={"Días": st.column_config.NumberColumn(format="%d d")})

# ═══════════════════════════════════════════════════════════════════════
# TAB 2: PIPELINE
# ═══════════════════════════════════════════════════════════════════════
with tab2:
    st.markdown("Cada avalúo según su posición en el flujo")
    for stg in STAGE_ORDER:
        items = dff[dff["_stage"] == stg]
        if items.empty: continue
        st.markdown(f"#### :{STAGE_COLORS[stg][1:]}[⬤] {stg} ({len(items)})")
        cols = st.columns(min(len(items), 4))
        for i, (_, r) in enumerate(items.iterrows()):
            with cols[i % len(cols)]:
                fmi = str(r["FMI"]).strip()
                emp_name = get_empresa(r)
                rev_name = get_revisor(r)
                with st.container(border=True):
                    st.markdown(f"**{fmi}**")
                    st.caption(f"🏢 {emp_name}  \n🔍 Rev: {rev_name or '-'}")
                    with st.expander("Ver detalle"):
                        ini = get_inicio(r)
                        st.text(f"Cliente: {r.get('CODIGO CLIENTE','')}")
                        st.text(f"Asig. APC: {safe_date_str(ini)}")
                        st.text(f"Visita: {safe_date_str(r.get('FECHA DE VISITA'))}")
                        st.text(f"Entrega: {safe_date_str(r.get('FECHA DE ENTREGA AVALUO A APC'))}")
                        st.text(f"Calidad: {r.get('ESTADO REVISION','-')}")
                        st.text(f"Comité: {r.get('ESTADO COMITÉ','-')}")
                        st.text(f"Aprobación: {safe_date_str(r.get('FECHA DE APROBACIÓN'))}")

# ═══════════════════════════════════════════════════════════════════════
# TAB 3: TIEMPOS
# ═══════════════════════════════════════════════════════════════════════
with tab3:
    # Calculate times
    def calc_avg(series):
        valid = [x for x in series if x is not None and x >= 0]
        return round(sum(valid)/len(valid)) if valid else 0

    t_asig_vis = [days_between(r.get("FECHA DE ASIGNACIÓN AVALUADOR ACTIVALUOS"), r.get("FECHA DE VISITA")) for _, r in dff.iterrows()]
    t_vis_ent = [days_between(r.get("FECHA DE VISITA"), r.get("FECHA DE ENTREGA AVALUO A APC")) for _, r in dff.iterrows() if pd.notna(r.get("FECHA DE ENTREGA AVALUO A APC"))]
    t_cal_rev = [(days_between(r.get("FECHA DE ASIGNACION A CALIDAD"), r.get("FECHA REVISION DE CALIDAD")), get_revisor(r))
                 for _, r in dff.iterrows() if pd.notna(r.get("FECHA DE ASIGNACION A CALIDAD")) and pd.notna(r.get("FECHA REVISION DE CALIDAD"))]
    t_sub = [days_between(r.get("FECHA REVISION DE CALIDAD"), r.get("FECHA SUBSANACION OBSERVACIONES 1"))
             for _, r in dff.iterrows() if str(r.get("ESTADO REVISION","")).strip()=="DEVUELTO" and pd.notna(r.get("FECHA SUBSANACION OBSERVACIONES 1"))]
    t_2cal = [days_between(r.get("ENVIO OBSERVACIONES A AVALUADOR"), r.get("RESPUESTA OBSERVACIONES AVALUADOR"))
              for _, r in dff.iterrows() if pd.notna(r.get("ENVIO OBSERVACIONES A AVALUADOR")) and pd.notna(r.get("RESPUESTA OBSERVACIONES AVALUADOR"))]
    con1 = dff["ESTADO COMITÉ"].notna().sum() if "ESTADO COMITÉ" in dff.columns else 0
    con2 = dff["ESTADO COMITÉ 2"].notna().sum() if "ESTADO COMITÉ 2" in dff.columns else 0
    total_dias = [days_between(get_inicio(r), r.get("FECHA DE APROBACIÓN", today)) for _, r in dff.iterrows()]

    c1,c2,c3 = st.columns(3)
    c1.metric("Asignación → Visita", f"{calc_avg(t_asig_vis)}d", "Promedio")
    c2.metric("Visita → Entrega", f"{calc_avg(t_vis_ent)}d", "Promedio")
    c3.metric("Asig. calidad → Revisión (R→S)", f"{calc_avg([t[0] for t in t_cal_rev])}d", "Promedio")

    c4,c5,c6,c7 = st.columns(4)
    c4.metric("Revisión → Subsanación", f"{calc_avg(t_sub)}d", "Solo devueltos")
    c5.metric("Obs. cliente → Respuesta (AD→AF)", f"{calc_avg(t_2cal)}d", "2da calidad")
    c6.metric("Con 1 comité", con1)
    c7.metric("Con 2 comités", con2)

    c8,c9 = st.columns(2)
    c8.metric("Proceso total promedio", f"{calc_avg(total_dias)}d", f"Máx: {max([x for x in total_dias if x is not None and x>=0], default=0)}d")
    c9.metric("Avalúos filtrados", len(dff))

    # Chart: R→S by revisor
    if t_cal_rev:
        rev_data = {}
        for d, rv in t_cal_rev:
            if d is not None and rv:
                rev_data.setdefault(rv, []).append(d)
        rev_df = pd.DataFrame([(r, round(sum(v)/len(v))) for r, v in rev_data.items()], columns=["Revisor","Días promedio"])
        fig_rev = px.bar(rev_df, x="Días promedio", y="Revisor", orientation="h",
                         color_discrete_sequence=["#534ab7"], title="Tiempo revisión calidad por revisor (R→S)")
        fig_rev.update_layout(height=200, margin=dict(l=0,r=0,t=40,b=0))
        st.plotly_chart(fig_rev, use_container_width=True)

    # Chart: Visita → Entrega by avaluador
    ve_data = {}
    for _, r in dff.iterrows():
        if pd.notna(r.get("FECHA DE VISITA")) and pd.notna(r.get("FECHA DE ENTREGA AVALUO A APC")):
            e = get_empresa(r)
            d = days_between(r["FECHA DE VISITA"], r["FECHA DE ENTREGA AVALUO A APC"])
            if d is not None and e:
                ve_data.setdefault(e, []).append(d)
    if ve_data:
        ve_df = pd.DataFrame([(e, round(sum(v)/len(v)), len(v)) for e, v in ve_data.items()],
                             columns=["Avaluador","Días promedio","Avalúos"])
        fig_ve = px.bar(ve_df, x="Días promedio", y="Avaluador", orientation="h",
                        text="Días promedio", title="Promedio días Visita → Entrega por avaluador",
                        color_discrete_sequence=["#d4920b"])
        fig_ve.update_layout(height=200, margin=dict(l=0,r=0,t=40,b=0))
        st.plotly_chart(fig_ve, use_container_width=True)

    # Chart: días por FMI
    fmi_data = []
    for _, r in dff.iterrows():
        ini = get_inicio(r)
        fin = r.get("FECHA DE APROBACIÓN", today)
        d = days_between(ini, fin)
        if d is not None:
            fmi_data.append({"FMI": str(r["FMI"]).strip()[:14], "Días": d, "Etapa": get_stage(r)})
    if fmi_data:
        fmi_df = pd.DataFrame(fmi_data)
        fig_fmi = px.bar(fmi_df, x="Días", y="FMI", orientation="h", color="Etapa",
                         color_discrete_map=STAGE_COLORS, title="Días por avalúo (desde asignación APC)")
        fig_fmi.update_layout(height=max(len(fmi_data)*25+60, 200), margin=dict(l=0,r=0,t=40,b=0))
        st.plotly_chart(fig_fmi, use_container_width=True)

# ═══════════════════════════════════════════════════════════════════════
# TAB 4: CALIDAD
# ═══════════════════════════════════════════════════════════════════════
with tab4:
    if cal_df is None:
        st.info("No se encontró la hoja CALIDAD AVALUOS en el Excel cargado.")
    else:
        # Filter calidad by FMIs in filtered seg
        fmis_filtrados = set(dff["FMI"].astype(str).str.strip())
        cal_f = cal_df[cal_df["FMI"].astype(str).str.strip().isin(fmis_filtrados)].copy()
        if f_emp != "Todos":
            cal_f = cal_f[cal_f["AVALUADOR ASIGNADO"].astype(str).str.strip() == f_emp]
        if f_rev != "Todos":
            cal_f = cal_f[cal_f["REVISOR"].astype(str).str.strip() == f_rev]

        cal_eval = cal_f[cal_f["CALIFICACION GENERAL INFORME"].notna()]

        c1,c2,c3 = st.columns(3)
        c1.metric("Evaluados", len(cal_eval), f"de {len(cal_f)} filtrados")
        avg_gen = round(cal_eval["CALIFICACION GENERAL INFORME"].mean()*100) if len(cal_eval) else 0
        c2.metric("Promedio general", f"{avg_gen}%")
        c3.metric("Pendientes evaluar", len(cal_f) - len(cal_eval))

        if len(cal_eval):
            # By empresa
            st.markdown("#### Calidad por avaluador")
            by_emp = cal_eval.groupby(cal_eval["AVALUADOR ASIGNADO"].str.strip()).agg(
                Evaluados=("CALIFICACION GENERAL INFORME","count"),
                Forma=("TOTAL FORMA","mean"),
                Fondo=("TOTAL FONDO","mean"),
                General=("CALIFICACION GENERAL INFORME","mean")
            ).reset_index()
            by_emp["Forma"] = (by_emp["Forma"]*100).round().astype(int).astype(str) + "%"
            by_emp["Fondo"] = (by_emp["Fondo"]*100).round().astype(int).astype(str) + "%"
            by_emp["General"] = (by_emp["General"]*100).round().astype(int).astype(str) + "%"
            by_emp.columns = ["Avaluador","Evaluados","Forma","Fondo","General"]
            st.dataframe(by_emp, use_container_width=True, hide_index=True)

            # By revisor
            st.markdown("#### Calidad por revisor")
            by_rev = cal_eval.groupby(cal_eval["REVISOR"].str.strip()).agg(
                Evaluados=("CALIFICACION GENERAL INFORME","count"),
                General=("CALIFICACION GENERAL INFORME","mean")
            ).reset_index()
            by_rev["General"] = (by_rev["General"]*100).round().astype(int).astype(str) + "%"
            by_rev.columns = ["Revisor","Evaluados","Prom. General"]
            st.dataframe(by_rev, use_container_width=True, hide_index=True)

            # Chart
            fig_cal = go.Figure()
            emp_names = cal_eval["AVALUADOR ASIGNADO"].str.strip().unique()
            for metric, color, label in [("TOTAL FORMA","#0d7377","Forma"),("TOTAL FONDO","#e85d3a","Fondo"),("CALIFICACION GENERAL INFORME","#0f2b46","General")]:
                vals = [round(cal_eval[cal_eval["AVALUADOR ASIGNADO"].str.strip()==e][metric].mean()*100) for e in emp_names]
                fig_cal.add_trace(go.Bar(x=list(emp_names), y=vals, name=label, marker_color=color))
            fig_cal.update_layout(title="Comparativo Forma vs Fondo por avaluador", height=300,
                                  yaxis=dict(title="%", range=[0,100]), barmode="group")
            st.plotly_chart(fig_cal, use_container_width=True)

        # Detail table
        st.markdown("#### Detalle por FMI")
        display_cols = ["FMI","AVALUADOR ASIGNADO","REVISOR","TOTAL FORMA","TOTAL FONDO","CALIFICACION GENERAL INFORME"]
        available = [c for c in display_cols if c in cal_f.columns]
        cal_display = cal_f[available].copy()
        for c in ["TOTAL FORMA","TOTAL FONDO","CALIFICACION GENERAL INFORME"]:
            if c in cal_display.columns:
                cal_display[c] = cal_display[c].apply(lambda x: f"{round(x*100)}%" if pd.notna(x) else "Pendiente")
        st.dataframe(cal_display, use_container_width=True, hide_index=True)

# ═══════════════════════════════════════════════════════════════════════
# TAB 5: DETALLE
# ═══════════════════════════════════════════════════════════════════════
with tab5:
    st.markdown(f"**{len(dff)} registros**")
    detail_data = []
    for _, r in dff.iterrows():
        ini = get_inicio(r)
        fin = r.get("FECHA DE APROBACIÓN", pd.NaT)
        d = days_between(ini, fin if pd.notna(fin) else today)
        detail_data.append({
            "FMI": str(r["FMI"]).strip(),
            "Código": str(r.get("CODIGO CLIENTE","")).strip(),
            "Avaluador": get_empresa(r),
            "Revisor": get_revisor(r),
            "Etapa": get_stage(r),
            "Asig. APC": safe_date_str(ini),
            "Visita": safe_date_str(r.get("FECHA DE VISITA")),
            "Entrega": safe_date_str(r.get("FECHA DE ENTREGA AVALUO A APC")),
            "Rev. calidad": safe_date_str(r.get("FECHA REVISION DE CALIDAD")),
            "Estado rev.": str(r.get("ESTADO REVISION","")) if pd.notna(r.get("ESTADO REVISION")) else "-",
            "Comité": str(r.get("ESTADO COMITÉ","")) if pd.notna(r.get("ESTADO COMITÉ")) else "-",
            "Aprobación": safe_date_str(r.get("FECHA DE APROBACIÓN")),
            "Días": d if d is not None else "-"
        })
    st.dataframe(pd.DataFrame(detail_data), use_container_width=True, hide_index=True)
