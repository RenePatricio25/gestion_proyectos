import sqlite3
from pathlib import Path
from datetime import date, datetime
import pandas as pd
import streamlit as st
import plotly.express as px
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

BASE_DIR = Path(__file__).parent
DATA_DIR = BASE_DIR / "data"
EXPORTS_DIR = BASE_DIR / "exports"
DB_PATH = DATA_DIR / "requerimientos_logisticos.db"
DATA_DIR.mkdir(exist_ok=True)
EXPORTS_DIR.mkdir(exist_ok=True)

st.set_page_config(page_title="Centro de Requerimientos Logísticos", page_icon="📌", layout="wide", initial_sidebar_state="collapsed")

CSS = """
<style>
#MainMenu, footer, header, [data-testid="stToolbar"], [data-testid="stDecoration"], [data-testid="stDeployButton"] {visibility: hidden !important; height: 0 !important;}
.block-container {padding-top: 1.0rem; max-width: 1500px;}
.stApp {background: #F4F6F9; color: #102033;}
.topbar {background: linear-gradient(90deg,#0F2A44,#1E5B89); padding: 18px 24px; border-radius: 18px; color: white; margin-bottom: 18px; box-shadow: 0 8px 28px rgba(15,42,68,.18);}
.topbar h1 {font-size: 28px; margin: 0; font-weight: 800;}
.topbar p {margin: 5px 0 0 0; opacity: .9;}
.metric-card {background: white; border-radius: 18px; padding: 18px; border: 1px solid #E3EAF2; box-shadow: 0 8px 24px rgba(16,32,51,.06);}
.metric-title {font-size: 13px; color: #637083; font-weight: 700; text-transform: uppercase;}
.metric-value {font-size: 31px; font-weight: 850; color: #0F2A44; margin-top: 4px;}
.section-card {background: white; border-radius: 18px; padding: 22px; border: 1px solid #E3EAF2; box-shadow: 0 8px 24px rgba(16,32,51,.06); margin-top: 12px;}
.small-help {font-size: 13px; color: #637083;}
.stButton>button {border-radius: 12px; font-weight: 800; border: 0; background: #1E86C8; color: white; padding: .62rem 1rem;}
.stButton>button:hover {background: #0F6EA8; color:white;}
div[data-testid="stDataFrame"] {border-radius: 16px; overflow: hidden; border: 1px solid #DDE6F0;}
div[data-testid="stDataFrame"] [role="columnheader"] {background: #1E5B89 !important; color: #FFFFFF !important; font-weight: 800 !important;}
.req-table-wrap {max-height: 430px; overflow: auto; border: 1px solid #DDE6F0; border-radius: 14px; background: #FFFFFF;}
.req-table-wrap table {border-collapse: collapse; width: 100%; min-width: 1220px; font-size: 13px;}
.req-table-wrap thead th {background: #1E5B89; color: #FFFFFF; font-weight: 800; text-align: left; padding: 10px 8px; border: 1px solid #174A73; position: sticky; top: 0; z-index: 1;}
.req-table-wrap tbody td {padding: 10px 8px; border: 1px solid #E1E7EF; color: #102033; vertical-align: top;}
.req-table-wrap tbody tr {height: 36px;}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

PRIORIDAD_ICONOS = {
    "Alta": "🚨 Alta",
    "Media": "⚠️ Media",
    "Baja": "🟢 Baja",
}

PROGRESOS = ["0%", "25%", "50%", "75%", "100%"]

PRIORIDAD_ESTILOS = {
    "Alta": "color: #B42318; font-weight: 800;",
    "Media": "color: #B45309;",
    "Baja": "color: #166534;",
}


def get_conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)


def init_db():
    with get_conn() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS requerimientos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                proyecto TEXT NOT NULL,
                fecha_requerimiento TEXT NOT NULL,
                requerimiento TEXT NOT NULL,
                solicitado_por TEXT NOT NULL,
                fecha_compromiso TEXT NOT NULL,
                prioridad TEXT NOT NULL,
                progreso INTEGER NOT NULL DEFAULT 0,
                observaciones TEXT,
                fecha_cierre TEXT,
                creado_en TEXT NOT NULL
            )
            """
        )
        conn.commit()


def parse_date(value):
    if not value:
        return None
    if isinstance(value, date):
        return value
    return datetime.strptime(str(value)[:10], "%Y-%m-%d").date()


def estado_operativo(fecha_compromiso, progreso, fecha_cierre=None):
    hoy = date.today()
    fc = parse_date(fecha_compromiso)
    cierre = parse_date(fecha_cierre) if fecha_cierre else None
    if progreso >= 100:
        if cierre and cierre <= fc:
            return "Cerrado a tiempo"
        if cierre and cierre > fc:
            return "Cerrado atrasado"
        return "Cerrado"
    if fc < hoy:
        return "Atrasado"
    if (fc - hoy).days <= 3:
        return "Por vencer"
    return "En plazo"


def dias_para_cierre(fecha_compromiso, progreso):
    fc = parse_date(fecha_compromiso)
    if progreso >= 100:
        return "Cerrado"
    delta = (fc - date.today()).days
    if delta < 0:
        return f"Vencido hace {abs(delta)} días"
    if delta == 0:
        return "Vence hoy"
    return f"Faltan {delta} días"


def load_df():
    with get_conn() as conn:
        df = pd.read_sql_query("SELECT * FROM requerimientos ORDER BY fecha_compromiso ASC, prioridad ASC", conn)
    if df.empty:
        return df
    df["prioridad_icono"] = df["prioridad"].map(PRIORIDAD_ICONOS)
    df["estado"] = df.apply(lambda r: estado_operativo(r["fecha_compromiso"], int(r["progreso"]), r.get("fecha_cierre")), axis=1)
    df["tiempo_cierre"] = df.apply(lambda r: dias_para_cierre(r["fecha_compromiso"], int(r["progreso"])), axis=1)
    df["fecha_requerimiento_fmt"] = pd.to_datetime(df["fecha_requerimiento"]).dt.strftime("%d/%m/%Y")
    df["fecha_compromiso_fmt"] = pd.to_datetime(df["fecha_compromiso"]).dt.strftime("%d/%m/%Y")
    return df


def add_req(proyecto, fecha_req, req, solicitado, fecha_comp, prioridad, progreso, obs):
    fecha_cierre = date.today().isoformat() if progreso == 100 else None
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO requerimientos
            (proyecto, fecha_requerimiento, requerimiento, solicitado_por, fecha_compromiso, prioridad, progreso, observaciones, fecha_cierre, creado_en)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (proyecto.strip(), fecha_req.isoformat(), req.strip(), solicitado.strip(), fecha_comp.isoformat(), prioridad, progreso, obs.strip(), fecha_cierre, datetime.now().isoformat(timespec="seconds")),
        )
        conn.commit()


def update_progress(req_id, progreso):
    fecha_cierre = date.today().isoformat() if progreso == 100 else None
    with get_conn() as conn:
        conn.execute("UPDATE requerimientos SET progreso=?, fecha_cierre=? WHERE id=?", (progreso, fecha_cierre, req_id))
        conn.commit()


def delete_req(req_id):
    with get_conn() as conn:
        conn.execute("DELETE FROM requerimientos WHERE id=?", (req_id,))
        conn.commit()


def style_rows(row):
    estado = row.get("Estado", row.get("estado", ""))
    base = [""] * len(row)
    if estado == "Atrasado":
        base = ["background-color: #FDECEC; color: #7A1E1E;"] * len(row)
    elif estado in ["Cerrado a tiempo", "Cerrado"]:
        base = ["background-color: #EAF7EA; color: #1F5F2A;"] * len(row)
    elif estado == "Por vencer":
        base = ["background-color: #FFF7E6; color: #6B4A00;"] * len(row)
    if "Prioridad" in row.index:
        prioridad_txt = str(row.get("Prioridad", ""))
        for prioridad, estilo in PRIORIDAD_ESTILOS.items():
            if prioridad in prioridad_txt:
                idx = row.index.get_loc("Prioridad")
                base[idx] = base[idx] + estilo
                break
    return base


def style_table(df):
    return (
        df.style
        .apply(style_rows, axis=1)
        .set_table_styles(
            [
                {
                    "selector": "thead th",
                    "props": [
                        ("background-color", "#1E5B89"),
                        ("color", "#FFFFFF"),
                        ("font-weight", "800"),
                    ],
                }
            ]
        )
    )


def render_table(df, height=430):
    html = style_table(df).hide(axis="index").to_html()
    st.markdown(
        f"<div class='req-table-wrap' style='max-height: {height}px;'>{html}</div>",
        unsafe_allow_html=True,
    )


def export_excel(df):
    if df.empty:
        return None
    out = EXPORTS_DIR / f"reporte_requerimientos_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    cols = ["proyecto", "fecha_requerimiento_fmt", "requerimiento", "solicitado_por", "fecha_compromiso_fmt", "prioridad_icono", "progreso", "tiempo_cierre", "estado", "observaciones"]
    names = ["Proyecto", "Fecha requerimiento", "Requerimiento", "Solicitado por", "Fecha compromiso", "Prioridad", "Progreso %", "Tiempo para cierre", "Estado", "Observaciones"]
    exp = df[cols].copy()
    exp.columns = names
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        exp.to_excel(writer, index=False, sheet_name="Requerimientos")
    wb = load_workbook(out)
    ws = wb["Requerimientos"]
    header_fill = PatternFill("solid", fgColor="0F2A44")
    white = Font(color="FFFFFF", bold=True)
    border = Border(left=Side(style="thin", color="D9E2EC"), right=Side(style="thin", color="D9E2EC"), top=Side(style="thin", color="D9E2EC"), bottom=Side(style="thin", color="D9E2EC"))
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = white
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    for row in ws.iter_rows(min_row=2):
        estado = row[8].value
        fill = None
        if estado == "Atrasado":
            fill = PatternFill("solid", fgColor="FDECEC")
        elif estado in ["Cerrado", "Cerrado a tiempo"]:
            fill = PatternFill("solid", fgColor="EAF7EA")
        elif estado == "Por vencer":
            fill = PatternFill("solid", fgColor="FFF7E6")
        for cell in row:
            if fill:
                cell.fill = fill
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    widths = [24, 18, 48, 22, 18, 16, 12, 20, 18, 45]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[chr(64+i)].width = width
    ws.freeze_panes = "A2"
    wb.save(out)
    return out


def topbar():
    st.markdown(
        """
        <div class='topbar'>
            <h1>📌 Centro de Requerimientos Logísticos</h1>
            <p>Control ejecutivo de compromisos, prioridades, fechas críticas y avance de cierre.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def nav():
    return st.radio("", ["📋 Requerimientos", "📊 Dashboard"], horizontal=True, label_visibility="collapsed")


def metric_card(title, value):
    st.markdown(f"<div class='metric-card'><div class='metric-title'>{title}</div><div class='metric-value'>{value}</div></div>", unsafe_allow_html=True)


def requerimientos_page():
    st.markdown("<div class='section-card'>", unsafe_allow_html=True)
    st.subheader("Agregar requerimiento logístico")
    st.caption("Cada requerimiento queda asociado a un proyecto, con fecha de compromiso, prioridad, progreso y días disponibles para cierre.")

    if "limpiar_form" not in st.session_state:
        st.session_state.limpiar_form = 0
    key_suffix = st.session_state.limpiar_form

    with st.form(f"form_req_{key_suffix}", clear_on_submit=True):
        c1, c2, c3 = st.columns([1.2, 1, 1])
        with c1:
            proyecto = st.text_input("Proyecto *", placeholder="Ej: Proyecto Norte / Campaña sondajes / Logística muestrera")
        with c2:
            fecha_req = st.date_input("Fecha de requerimiento *", value=date.today(), format="DD/MM/YYYY")
        with c3:
            fecha_comp = st.date_input("Fecha de compromiso *", value=date.today(), format="DD/MM/YYYY")

        c4, c5, c6 = st.columns([1.5, 1, 1])
        with c4:
            solicitado = st.text_input("Solicitado por *", placeholder="Nombre del solicitante")
        with c5:
            prioridad = st.selectbox("Prioridad", ["Alta", "Media", "Baja"], format_func=lambda x: PRIORIDAD_ICONOS[x])
        with c6:
            progreso_txt = st.selectbox("Progreso", PROGRESOS)
            progreso = int(progreso_txt.replace("%", ""))

        requerimiento = st.text_area("Requerimiento *", placeholder="Describe claramente qué se necesita gestionar, comprar, coordinar o cerrar.", height=110)
        obs = st.text_area("Observaciones", placeholder="Comentarios, acuerdos, restricciones, proveedor, OC, SAP ARIBA, etc.", height=70)
        guardar = st.form_submit_button("💾 Guardar requerimiento")

        if guardar:
            if not proyecto.strip() or not requerido_ok(requerimiento) or not solicitado.strip():
                st.error("Completa Proyecto, Requerimiento y Solicitado por.")
            elif fecha_comp < fecha_req:
                st.error("La fecha de compromiso no puede ser anterior a la fecha de requerimiento.")
            else:
                add_req(proyecto, fecha_req, requerimiento, solicitado, fecha_comp, prioridad, progreso, obs)
                st.session_state.limpiar_form += 1
                st.success("Requerimiento guardado correctamente.")
                st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

    df = load_df()
    st.markdown("<div class='section-card'>", unsafe_allow_html=True)
    st.subheader("Listado de requerimientos")
    if df.empty:
        st.info("Aún no hay requerimientos registrados.")
    else:
        filtro1, filtro2, filtro3 = st.columns(3)
        proyectos = ["Todos"] + sorted(df["proyecto"].dropna().unique().tolist())
        with filtro1:
            fp = st.selectbox("Filtrar por proyecto", proyectos)
        with filtro2:
            fe = st.selectbox("Filtrar por estado", ["Todos"] + sorted(df["estado"].unique().tolist()))
        with filtro3:
            fpr = st.selectbox("Filtrar por prioridad", ["Todos", "Alta", "Media", "Baja"])
        view = df.copy()
        if fp != "Todos": view = view[view["proyecto"] == fp]
        if fe != "Todos": view = view[view["estado"] == fe]
        if fpr != "Todos": view = view[view["prioridad"] == fpr]
        show = view[["id", "proyecto", "fecha_requerimiento_fmt", "requerimiento", "solicitado_por", "fecha_compromiso_fmt", "tiempo_cierre", "prioridad_icono", "progreso", "estado", "observaciones"]].copy()
        show.columns = ["ID", "Proyecto", "Fecha req.", "Requerimiento", "Solicitado por", "Fecha compromiso", "Tiempo cierre", "Prioridad", "Progreso %", "Estado", "Observaciones"]
        render_table(show, height=430)

        c1, c2, c3 = st.columns([1,1,2])
        with c1:
            req_id = st.number_input("ID para actualizar/eliminar", min_value=1, step=1)
        with c2:
            nuevo_prog = st.selectbox("Nuevo progreso", [0, 25, 50, 75, 100], format_func=lambda x: f"{x}%")
        with c3:
            st.write("")
            st.write("")
            a, b, c = st.columns(3)
            with a:
                if st.button("Actualizar progreso"):
                    update_progress(int(req_id), int(nuevo_prog)); st.rerun()
            with b:
                if st.button("Eliminar ID"):
                    delete_req(int(req_id)); st.rerun()
            with c:
                path = export_excel(df)
                if path:
                    st.download_button("📥 Descargar Excel", data=path.read_bytes(), file_name=path.name, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.markdown("</div>", unsafe_allow_html=True)


def requerido_ok(txt):
    return bool(txt and txt.strip())


def dashboard_page():
    df = load_df()
    if df.empty:
        st.info("Agrega requerimientos para visualizar el dashboard.")
        return
    total = len(df)
    atrasados = int((df["estado"] == "Atrasado").sum())
    cerrados = int(df["progreso"].ge(100).sum())
    por_vencer = int((df["estado"] == "Por vencer").sum())
    avance = round(df["progreso"].mean(), 1)

    c1, c2, c3, c4, c5 = st.columns(5)
    with c1: metric_card("Total requerimientos", total)
    with c2: metric_card("Avance promedio", f"{avance}%")
    with c3: metric_card("Cerrados", cerrados)
    with c4: metric_card("Por vencer", por_vencer)
    with c5: metric_card("Atrasados", atrasados)

    st.markdown("<div class='section-card'>", unsafe_allow_html=True)
    g1, g2 = st.columns(2)
    with g1:
        st.subheader("Estado de requerimientos")
        estado_counts = df["estado"].value_counts().reset_index()
        estado_counts.columns = ["Estado", "Cantidad"]
        fig = px.pie(estado_counts, names="Estado", values="Cantidad", hole=.45)
        fig.update_layout(height=390, margin=dict(l=10,r=10,t=30,b=10), legend=dict(orientation="h"))
        st.plotly_chart(fig, use_container_width=True)
    with g2:
        st.subheader("Requerimientos por proyecto")
        proyecto_counts = df.groupby("proyecto").size().reset_index(name="Cantidad").sort_values("Cantidad", ascending=True)
        fig2 = px.bar(proyecto_counts, x="Cantidad", y="proyecto", orientation="h")
        fig2.update_layout(height=390, margin=dict(l=10,r=10,t=30,b=10), yaxis_title="Proyecto", xaxis_title="Cantidad")
        st.plotly_chart(fig2, use_container_width=True)
    st.markdown("</div>", unsafe_allow_html=True)

    st.markdown("<div class='section-card'>", unsafe_allow_html=True)
    st.subheader("Requerimientos críticos")
    crit = df[df["estado"].isin(["Atrasado", "Por vencer"])].copy()
    if crit.empty:
        st.success("No hay requerimientos atrasados ni próximos a vencer.")
    else:
        show = crit[["proyecto", "requerimiento", "solicitado_por", "fecha_compromiso_fmt", "tiempo_cierre", "prioridad_icono", "progreso", "estado"]]
        show.columns = ["Proyecto", "Requerimiento", "Solicitado por", "Fecha compromiso", "Tiempo cierre", "Prioridad", "Progreso %", "Estado"]
        render_table(show, height=350)
    st.markdown("</div>", unsafe_allow_html=True)


def main():
    init_db()
    topbar()
    page = nav()
    if page == "📋 Requerimientos":
        requerimientos_page()
    else:
        dashboard_page()

if __name__ == "__main__":
    main()
