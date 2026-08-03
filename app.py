
from __future__ import annotations

from io import BytesIO
from pathlib import Path
from html import escape

import pandas as pd
import plotly.express as px
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from modules.componentes import (
    AMBER,
    GREEN,
    NAVY,
    RED,
    metric_card,
    percentage,
    risk_badge,
)
from modules.datos import apply_filters, filter_moment, load_excel, validate_columns
from modules.graficos import donut_chart, pain_chart
from modules.informe_pdf import build_worker_pdf as build_worker_evolution_pdf


APP_DIR = Path(__file__).parent
ASSETS_DIR = APP_DIR / "assets"
DEMO_FILE = APP_DIR / "evaluacion_demo_50_trabajadores.xlsx"

BG = "#F7F9FC"
TEXT = "#0E2A55"
MUTED = "#68778A"
BORDER = "#E5EBF1"
NAVY_2 = "#153C73"
GREEN_LIGHT = "#A7CE69"


st.set_page_config(
    page_title="Activa Tu Vida v2.5 Final",
    page_icon="💚",
    layout="wide",
    initial_sidebar_state="expanded",
)


def reset_application() -> None:
    """Elimina la fuente de datos y crea una sesión visual completamente nueva."""
    # Cambiar la clave del cargador es indispensable: borrar solamente su valor
    # de session_state no siempre vacía el archivo que conserva el navegador.
    next_upload_generation = st.session_state.get("upload_generation", 0) + 1

    for key in list(st.session_state.keys()):
        del st.session_state[key]

    st.session_state["upload_generation"] = next_upload_generation
    st.session_state["use_demo"] = False
    st.session_state["nav_section"] = "Inicio"
    st.session_state["reset_notice"] = True


st.markdown(
    f"""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {{
        font-family: "Manrope", sans-serif;
    }}

    .stApp {{ background: {BG}; }}

    [data-testid="stHeader"],
    [data-testid="stToolbar"],
    #MainMenu,
    footer {{
        visibility: hidden;
        height: 0;
    }}

    .block-container {{
        max-width: 1500px;
        padding-top: 1rem;
        padding-bottom: 2rem;
    }}

    [data-testid="stSidebar"] {{
        background: linear-gradient(180deg, #062754 0%, #153C73 100%);
        display: block !important;
        visibility: visible !important;
        transform: translateX(0) !important;
        margin-left: 0 !important;
        min-width: 21rem !important;
        width: 21rem !important;
    }}

    /* Fuerza la apertura incluso si el navegador guardó la barra como cerrada. */
    [data-testid="stSidebar"][aria-expanded="false"] {{
        display: block !important;
        visibility: visible !important;
        transform: translateX(0) !important;
        margin-left: 0 !important;
        min-width: 21rem !important;
        width: 21rem !important;
    }}

    /* La barra azul debe permanecer siempre visible. */
    [data-testid="stSidebarCollapseButton"],
    [data-testid="collapsedControl"],
    button[aria-label="Collapse sidebar"],
    button[title="Collapse sidebar"] {{
        display: none !important;
    }}

    [data-testid="stSidebar"] * {{ color: white; }}

    [data-testid="stSidebar"] img {{
        background: white;
        border-radius: 20px;
        padding: 8px;
    }}

    .hero-title {{
        color: {TEXT};
        font-size: 2.2rem;
        font-weight: 800;
        letter-spacing: -0.03em;
        margin-bottom: .1rem;
    }}

    .hero-title span {{ color: {GREEN}; }}

    .hero-subtitle {{
        color: {MUTED};
        font-size: 1rem;
        margin-bottom: 1rem;
    }}

    .upload-shell {{
        border: 1.5px dashed {GREEN_LIGHT};
        background: linear-gradient(180deg, #FFFFFF 0%, #FBFFF7 100%);
        border-radius: 18px;
        padding: 1.1rem;
        text-align: center;
    }}

    .upload-icon {{
        width: 62px;
        height: 62px;
        margin: 0 auto .55rem auto;
        border-radius: 18px;
        display: flex;
        align-items: center;
        justify-content: center;
        background: #EEF7E5;
        color: {GREEN};
        font-size: 1.75rem;
    }}

    .upload-title {{
        color: {TEXT};
        font-size: 1.3rem;
        font-weight: 800;
    }}

    .upload-title span {{ color: {GREEN}; }}

    .upload-note {{
        color: {MUTED};
        font-size: .84rem;
        margin-top: .25rem;
    }}

    .security-box,
    .info-card,
    .metric-card {{
        background: white;
        border: 1px solid {BORDER};
        box-shadow: 0 8px 24px rgba(8,47,99,.045);
    }}

    .security-box {{
        border-radius: 16px;
        padding: .8rem .95rem;
        color: {TEXT};
        margin-top: .55rem;
        font-size: .83rem;
    }}

    .info-card {{
        border-radius: 16px;
        padding: .85rem 1rem;
        min-height: 84px;
    }}

    .info-label {{
        color: {MUTED};
        font-size: .73rem;
        font-weight: 600;
    }}

    .info-value {{
        color: {TEXT};
        font-size: 1.05rem;
        font-weight: 800;
        margin-top: .15rem;
    }}

    .metric-card {{
        border-radius: 18px;
        padding: .95rem;
        min-height: 132px;
    }}

    .metric-icon {{
        width: 43px;
        height: 43px;
        border-radius: 14px;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        color: white;
        font-size: 1.2rem;
        margin-bottom: .55rem;
    }}

    .metric-label {{
        color: {MUTED};
        font-size: .72rem;
        font-weight: 700;
    }}

    .metric-value {{
        color: {TEXT};
        font-size: 1.7rem;
        font-weight: 800;
        line-height: 1.05;
        margin-top: .15rem;
    }}

    .metric-note {{
        color: {MUTED};
        font-size: .7rem;
        margin-top: .35rem;
    }}

    .section-title {{
        color: {TEXT};
        font-size: 1.15rem;
        font-weight: 800;
        margin: .45rem 0 .6rem;
    }}

    .worker-header {{
        background: linear-gradient(135deg, {NAVY} 0%, {NAVY_2} 100%);
        color: white;
        border-radius: 18px;
        padding: 1.15rem 1.2rem;
        margin: .25rem 0 .85rem;
    }}

    .worker-header h3 {{
        color: white;
        margin: 0;
        font-size: 1.35rem;
    }}

    .worker-header p {{
        color: #D9E5F2;
        margin: .25rem 0 0;
        font-size: .86rem;
    }}

    .badge {{
        display: inline-block;
        padding: .28rem .72rem;
        border-radius: 999px;
        font-size: .78rem;
        font-weight: 800;
    }}

    .badge-bajo {{ color:#376D15; background:#E8F5DA; }}
    .badge-moderado {{ color:#8B5B00; background:#FFF2C9; }}
    .badge-alto {{ color:#9A2118; background:#FFE0DC; }}

    [data-testid="stFileUploaderDropzone"] {{
        background: #FBFFF8;
        border: 1px solid #B8D990;
        border-radius: 14px;
        padding: .45rem;
    }}

    [data-testid="stDataFrame"] {{
        border: 1px solid {BORDER};
        border-radius: 16px;
        overflow: hidden;
    }}

    .evolution-card {{
        background: white;
        border: 1px solid {BORDER};
        border-radius: 18px;
        padding: 1rem;
        min-height: 150px;
        box-shadow: 0 8px 24px rgba(8,47,99,.04);
    }}

    .evolution-card-title {{
        color: {TEXT};
        font-size: .88rem;
        font-weight: 800;
        margin-bottom: .55rem;
    }}

    .evolution-values {{
        color: {TEXT};
        font-size: 1.05rem;
        font-weight: 800;
        letter-spacing: .01em;
    }}

    .evolution-change {{
        margin-top: .55rem;
        font-size: .82rem;
        font-weight: 800;
    }}

    .change-good {{ color: #2F7D32; }}
    .change-watch {{ color: #9A6500; }}
    .change-alert {{ color: #B42318; }}

    .recommendation-box {{
        background: white;
        border: 1px solid {BORDER};
        border-left: 5px solid {GREEN};
        border-radius: 16px;
        padding: 1rem 1.1rem;
        margin-top: .75rem;
        color: {TEXT};
        line-height: 1.55;
    }}

    .recommendation-title {{
        font-weight: 800;
        font-size: 1rem;
        margin-bottom: .35rem;
    }}

    .footer-brand {{
        color: {MUTED};
        text-align: center;
        font-size: .74rem;
        padding-top: 1.2rem;
    }}
    </style>
    """,
    unsafe_allow_html=True,
)


# Sidebar
logo_path = ASSETS_DIR / "logo_activa_tu_vida.png"
if logo_path.exists():
    st.sidebar.image(str(logo_path), use_container_width=True)

st.sidebar.markdown("### Navegación")
section = st.sidebar.radio(
    "Sección",
    ["Inicio", "Dashboard", "Evolución", "Trabajadores"],
    label_visibility="collapsed",
    key="nav_section",
)

st.sidebar.divider()
moment_options = ["Última disponible", "Inicial", "Intermedia", "Final", "Todas"]
selected_moment = st.sidebar.selectbox(
    "Momento de evaluación",
    moment_options,
    index=0,
    help="Permite revisar una evaluación específica sin mezclar los tres momentos.",
    key="selected_moment",
)

st.sidebar.button(
    "🗑️ Limpiar datos y reiniciar",
    key="reset_all_button",
    on_click=reset_application,
    use_container_width=True,
    help="Elimina el Excel cargado, los resultados, filtros y selecciones de esta sesión.",
)

st.sidebar.divider()
use_demo = st.sidebar.toggle(
    "Usar archivo de demostración",
    value=False,
    key="use_demo",
)
st.sidebar.caption("Los datos se procesan únicamente durante la sesión.")
st.sidebar.caption("No se guardan permanentemente en la plataforma.")


# Header
st.markdown(
    '<div class="hero-title">Bienvenido a <span>Activa Tu Vida v2.5</span></div>',
    unsafe_allow_html=True,
)
st.markdown(
    '<div class="hero-subtitle">Plataforma de Salud Ocupacional</div>',
    unsafe_allow_html=True,
)


# Upload block
upload_generation = st.session_state.get("upload_generation", 0)
upload_column, image_column = st.columns([1.28, .82], gap="large")

with upload_column:
    with st.container(border=True):
        st.markdown(
            """
            <div class="upload-shell">
                <div class="upload-icon">☁</div>
                <div class="upload-title">Sube tu <span>Evaluación</span></div>
                <div class="upload-note">Selecciona el archivo Excel de Activa Tu Vida.</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        uploaded_file = st.file_uploader(
            "Seleccionar archivo Excel",
            type=["xlsx"],
            label_visibility="collapsed",
            key=f"uploaded_excel_{upload_generation}",
        )
        st.caption("Formato permitido: Excel (.xlsx)")

        if st.session_state.pop("reset_notice", False):
            st.success("Sesión reiniciada. El archivo y todos los resultados fueron eliminados.")

with image_column:
    image_path = ASSETS_DIR / "imagen_portada.jpg"
    if image_path.exists():
        st.image(str(image_path), use_container_width=True)

    st.markdown(
        """
        <div class="security-box">
            <strong>🛡 Seguridad y confidencialidad</strong><br>
            La información debe ser revisada únicamente por personas autorizadas.
        </div>
        """,
        unsafe_allow_html=True,
    )


source = uploaded_file if uploaded_file is not None else DEMO_FILE if use_demo else None

if source is None:
    if section == "Inicio":
        st.info("Sube un archivo Excel para comenzar.")
    else:
        st.warning(
            "No hay datos cargados. Ve a Inicio y sube un archivo Excel para habilitar esta sección."
        )
    st.stop()

try:
    df = load_excel(source)
except Exception as error:
    st.error(f"No fue posible leer el archivo: {error}")
    st.stop()

missing = validate_columns(df)
if missing:
    st.error("El archivo no corresponde a la plantilla Activa Tu Vida v2.")
    st.write("Columnas faltantes:", missing)
    st.stop()

# Conservamos las 150 evaluaciones y trabajamos en pantalla con el momento elegido.
df_all = df.copy()
df = filter_moment(df_all, selected_moment)

if df.empty:
    st.warning(f"No existen registros para el momento: {selected_moment}.")
    st.stop()

company = str(df_all["Empresa"].dropna().iloc[0])
date_value = df["Fecha evaluación"].dropna().min()
date_text = date_value.strftime("%d/%m/%Y") if pd.notna(date_value) else "Sin fecha"

MOMENT_ORDER = ["Inicial", "Intermedia", "Final"]
MOMENT_COLORS = {"Inicial": "#EF493B", "Intermedia": "#FFB21A", "Final": "#7DB343"}


def single_indicator_chart(data: pd.DataFrame, column: str, title: str, unit: str = ""):
    chart_data = data[["Momento evaluación", column]].copy()
    chart_data[column] = pd.to_numeric(chart_data[column], errors="coerce")
    chart_data = chart_data.dropna(subset=[column])
    fig = px.line(
        chart_data,
        x="Momento evaluación",
        y=column,
        markers=True,
        text=column,
        title=title,
        category_orders={"Momento evaluación": MOMENT_ORDER},
    )
    fig.update_traces(
        line=dict(color=NAVY, width=3),
        marker=dict(size=10, color=NAVY),
        texttemplate="%{y:.1f}" + (f" {unit}" if unit else ""),
        textposition="top center",
    )
    values = chart_data[column].dropna()
    if not values.empty:
        spread = max(float(values.max() - values.min()), 1.0)
        lower = max(0.0, float(values.min()) - spread * 0.35)
        upper = float(values.max()) + spread * 0.45
    else:
        lower, upper = 0, 1
    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        showlegend=False,
        xaxis_title="",
        yaxis_title=unit,
        yaxis=dict(range=[lower, upper], gridcolor="#E9EEF3"),
        xaxis=dict(showgrid=False),
        margin=dict(l=20, r=20, t=55, b=25),
        height=290,
        hovermode="x unified",
    )
    return fig


def relative_change(initial: float, final: float, lower_is_better: bool = False) -> float | None:
    if pd.isna(initial) or pd.isna(final) or float(initial) == 0:
        return None
    raw = (float(final) - float(initial)) / abs(float(initial)) * 100
    return -raw if lower_is_better else raw


def format_change(value: float | None) -> str:
    if value is None or pd.isna(value):
        return "Sin comparación"
    arrow = "↑" if value > 0 else "↓" if value < 0 else "→"
    return f"{arrow} {abs(value):.0f}%"


def display_text(value: object, fallback: str = "Sin registro") -> str:
    """Formatea valores de la ficha sin mostrar NaN, NaT ni estructuras de Python."""
    if value is None or pd.isna(value):
        return fallback
    if isinstance(value, pd.Timestamp):
        return value.strftime("%d/%m/%Y")
    return str(value)


def mobility_display(value: object) -> str:
    """Admite la escala histórica 0–18 y la plantilla nueva expresada en porcentaje."""
    numeric = pd.to_numeric(pd.Series([value]), errors="coerce").iloc[0]
    if pd.isna(numeric):
        return "Sin registro"
    return f"{numeric:.0f}%" if float(numeric) > 18 else f"{numeric:.0f}/18"


def mobility_segment_display(value: object) -> str:
    numeric = pd.to_numeric(pd.Series([value]), errors="coerce").iloc[0]
    if pd.isna(numeric):
        return "Sin registro"
    return f"{numeric:.0f}%" if float(numeric) > 3 else f"{numeric:.0f}/3"


def build_worker_pdf(worker: pd.Series) -> bytes:
    """Genera el informe individual descargable sin guardar datos en el servidor."""
    buffer = BytesIO()
    document = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=1.5 * cm,
        leftMargin=1.5 * cm,
        topMargin=1.5 * cm,
        bottomMargin=1.5 * cm,
        title="Informe individual Activa Tu Vida",
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ATVTitle", parent=styles["Title"], textColor=colors.HexColor(NAVY),
        alignment=TA_CENTER, fontSize=18, spaceAfter=8,
    )
    section_style = ParagraphStyle(
        "ATVSection", parent=styles["Heading2"], textColor=colors.HexColor(NAVY),
        fontSize=12, spaceBefore=10, spaceAfter=6,
    )
    body_style = ParagraphStyle("ATVBody", parent=styles["BodyText"], fontSize=9, leading=12)

    def safe(value: object) -> str:
        return escape(display_text(value))

    story = [
        Paragraph("Informe individual de evaluación", title_style),
        Paragraph("Activa Tu Vida · Salud Ocupacional", styles["Heading3"]),
        Spacer(1, 8),
    ]
    identification = [
        ["Trabajador", safe(worker.get("Nombre completo")), "RUT / ID", safe(worker.get("RUT"))],
        ["Empresa", safe(worker.get("Empresa")), "Área", safe(worker.get("Área"))],
        ["Cargo", safe(worker.get("Cargo")), "Turno", safe(worker.get("Turno"))],
        ["Evaluación", safe(worker.get("Momento evaluación")), "Fecha", safe(worker.get("Fecha evaluación"))],
    ]
    info_table = Table(identification, colWidths=[2.5 * cm, 5.4 * cm, 2.5 * cm, 5.4 * cm])
    info_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EAF1F8")),
        ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#EAF1F8")),
        ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor(TEXT)),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), .5, colors.HexColor("#D7E1EA")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.extend([info_table, Paragraph("Resultados principales", section_style)])
    results = [
        ["Indicador", "Resultado"],
        ["Dolor general (EVA)", f"{worker.get('EVA general', 0):.1f}/10"],
        ["Movilidad global", mobility_display(worker.get("Movilidad total"))],
        ["Handgrip promedio", f"{worker.get('Handgrip promedio (kg)', 0):.1f} kg"],
        ["Sit to Stand 30 s", f"{worker.get('Sit to Stand 30 s (rep.)', 0):.0f} repeticiones"],
        ["Equilibrio promedio", f"{worker.get('Single Leg Balance promedio (s)', 0):.1f} s"],
        ["Clasificación de riesgo", safe(worker.get("Clasificación de riesgo"))],
    ]
    results_table = Table(results, colWidths=[8 * cm, 8.8 * cm])
    results_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), .5, colors.HexColor("#D7E1EA")),
        ("FONTSIZE", (0, 0), (-1, -1), 8.5),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F9FC")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.extend([
        results_table,
        Paragraph("Recomendación profesional", section_style),
        Paragraph(safe(worker.get("Recomendación profesional")), body_style),
        Spacer(1, 12),
        Paragraph(
            "Documento de apoyo profesional. Los resultados deben ser interpretados y validados por el profesional responsable.",
            ParagraphStyle("ATVNote", parent=body_style, textColor=colors.HexColor(MUTED), fontSize=8),
        ),
    ])
    document.build(story)
    return buffer.getvalue()


def worker_recommendation(initial: pd.Series, final: pd.Series) -> tuple[str, str, str]:
    eva_i = pd.to_numeric(pd.Series([initial.get("EVA general")]), errors="coerce").iloc[0]
    eva_f = pd.to_numeric(pd.Series([final.get("EVA general")]), errors="coerce").iloc[0]
    mobility_i = pd.to_numeric(pd.Series([initial.get("Movilidad total")]), errors="coerce").iloc[0]
    mobility_f = pd.to_numeric(pd.Series([final.get("Movilidad total")]), errors="coerce").iloc[0]
    grip_i = pd.to_numeric(pd.Series([initial.get("Handgrip promedio (kg)")]), errors="coerce").iloc[0]
    grip_f = pd.to_numeric(pd.Series([final.get("Handgrip promedio (kg)")]), errors="coerce").iloc[0]
    sts_i = pd.to_numeric(pd.Series([initial.get("Sit to Stand 30 s (rep.)")]), errors="coerce").iloc[0]
    sts_f = pd.to_numeric(pd.Series([final.get("Sit to Stand 30 s (rep.)")]), errors="coerce").iloc[0]
    balance_i = pd.to_numeric(pd.Series([initial.get("Single Leg Balance promedio (s)")]), errors="coerce").iloc[0]
    balance_f = pd.to_numeric(pd.Series([final.get("Single Leg Balance promedio (s)")]), errors="coerce").iloc[0]
    risk_final = str(final.get("Clasificación de riesgo", "")).strip().casefold()
    ipaq_final = str(final.get("IPAQ", "")).strip().casefold()

    improvements = sum([
        pd.notna(eva_i) and pd.notna(eva_f) and eva_f < eva_i,
        pd.notna(mobility_i) and pd.notna(mobility_f) and mobility_f > mobility_i,
        pd.notna(grip_i) and pd.notna(grip_f) and grip_f > grip_i,
        pd.notna(sts_i) and pd.notna(sts_f) and sts_f > sts_i,
        pd.notna(balance_i) and pd.notna(balance_f) and balance_f > balance_i,
    ])
    alerts = sum([
        pd.notna(eva_f) and eva_f >= 6,
        risk_final == "alto",
        pd.notna(mobility_i) and pd.notna(mobility_f) and mobility_f < mobility_i,
        pd.notna(sts_i) and pd.notna(sts_f) and sts_f < sts_i,
    ])

    extra = ""
    if ipaq_final in {"bajo", "baja", "sedentario"}:
        extra = " Además, conviene reforzar progresivamente la actividad física semanal y disminuir los periodos prolongados de sedestación."

    if alerts >= 2:
        return (
            "Prioridad alta",
            "change-alert",
            "Se observa una evolución desfavorable o la persistencia de indicadores de riesgo. Se recomienda evaluación kinésica presencial prioritaria, revisión ergonómica del puesto de trabajo y ajuste individual del plan de ejercicio antes de considerar el alta." + extra,
        )
    if improvements >= 4 and risk_final != "alto":
        return (
            "Evolución favorable",
            "change-good",
            "El trabajador presenta una evolución favorable, con mejoría de la capacidad física y/o disminución del dolor. Se recomienda continuar con ejercicios de fortalecimiento, movilidad y acondicionamiento físico, mantener hábitos activos y realizar un control funcional preventivo en aproximadamente tres meses." + extra,
        )
    return (
        "Seguimiento recomendado",
        "change-watch",
        "La evolución es parcial o estable. Se recomienda mantener el programa, reforzar la adherencia a los ejercicios indicados, revisar las barreras que dificultan el progreso y repetir la evaluación funcional en cuatro a seis semanas." + extra,
    )


area_options = ["Todas", *sorted(df["Área"].dropna().astype(str).unique().tolist())]
shift_options = ["Todos", *sorted(df["Turno"].dropna().astype(str).unique().tolist())]


if section == "Inicio":
    st.markdown(
        '<div class="section-title">Resumen del archivo cargado</div>',
        unsafe_allow_html=True,
    )

    cols = st.columns(4)
    values = [
        ("Empresa", company),
        ("Fecha de evaluación", date_text),
        ("Trabajadores evaluados", str(df["RUT"].nunique())),
        ("Momento seleccionado", selected_moment),
    ]

    for col, (label, value) in zip(cols, values):
        with col:
            st.markdown(
                f"""
                <div class="info-card">
                    <div class="info-label">{label}</div>
                    <div class="info-value">{value}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    st.success(
        f"Archivo validado correctamente: {df_all['RUT'].nunique()} trabajadores y {len(df_all)} evaluaciones. Momento visible: {selected_moment}."
    )


elif section == "Dashboard":
    filter_a, filter_b = st.columns(2)

    with filter_a:
        selected_area = st.selectbox("Área", area_options)

    with filter_b:
        selected_shift = st.selectbox("Turno", shift_options)

    filtered = apply_filters(df, selected_area, selected_shift)

    if filtered.empty:
        st.warning("No hay trabajadores para los filtros seleccionados.")
        st.stop()

    # Comparación general longitudinal sin quitar el Dashboard original.
    comparison_all = apply_filters(df_all, selected_area, selected_shift)
    moment_order = ["Inicial", "Intermedia", "Final"]
    comparison_all = comparison_all[
        comparison_all["Momento evaluación"].astype(str).isin(moment_order)
    ].copy()
    comparison_all["Momento evaluación"] = pd.Categorical(
        comparison_all["Momento evaluación"],
        categories=moment_order,
        ordered=True,
    )

    st.markdown(
        '<div class="section-title">Comparación general · Inicial, Intermedia y Final</div>',
        unsafe_allow_html=True,
    )
    st.caption(
        "Resumen longitudinal de los mismos trabajadores. Debajo se conserva el Dashboard completo "
        f"del momento seleccionado: {selected_moment}."
    )

    def dashboard_moment_mean(column: str, moment: str) -> float:
        subset = comparison_all[
            comparison_all["Momento evaluación"].astype(str) == moment
        ]
        return pd.to_numeric(subset[column], errors="coerce").mean()

    comparison_config = [
        ("EVA promedio", "EVA general", "menor"),
        ("Movilidad global", "Movilidad total", "mayor"),
        ("Handgrip promedio (kg)", "Handgrip promedio (kg)", "mayor"),
        ("Sit to Stand (rep.)", "Sit to Stand 30 s (rep.)", "mayor"),
        ("Equilibrio promedio (s)", "Single Leg Balance promedio (s)", "mayor"),
    ]

    comparison_rows = []
    for label, column, preferred_direction in comparison_config:
        initial = dashboard_moment_mean(column, "Inicial")
        intermediate = dashboard_moment_mean(column, "Intermedia")
        final = dashboard_moment_mean(column, "Final")
        change = final - initial if pd.notna(initial) and pd.notna(final) else pd.NA
        if pd.isna(change):
            result = "Sin comparación"
        elif abs(change) < 0.05:
            result = "Estable"
        elif (preferred_direction == "mayor" and change > 0) or (preferred_direction == "menor" and change < 0):
            result = "Mejoró"
        else:
            result = "Empeoró"
        comparison_rows.append({
            "Indicador": label,
            "Inicial": initial,
            "Intermedia": intermediate,
            "Final": final,
            "Cambio Inicial-Final": change,
            "Resultado": result,
        })

    risk_values = []
    for moment in moment_order:
        subset = comparison_all[comparison_all["Momento evaluación"].astype(str) == moment]
        workers = subset["RUT"].nunique()
        high = subset["Clasificación de riesgo"].astype(str).str.strip().str.casefold().eq("alto").sum()
        risk_values.append(percentage(high, workers) if workers else 0)
    risk_change = risk_values[2] - risk_values[0]
    comparison_rows.append({
        "Indicador": "Trabajadores con riesgo alto (%)",
        "Inicial": risk_values[0],
        "Intermedia": risk_values[1],
        "Final": risk_values[2],
        "Cambio Inicial-Final": risk_change,
        "Resultado": "Mejoró" if risk_change < 0 else "Estable" if abs(risk_change) < 0.05 else "Empeoró",
    })

    comparison_df = pd.DataFrame(comparison_rows)
    st.dataframe(
        comparison_df.style.format({
            "Inicial": "{:.1f}",
            "Intermedia": "{:.1f}",
            "Final": "{:.1f}",
            "Cambio Inicial-Final": "{:+.1f}",
        }),
        use_container_width=True,
        hide_index=True,
    )

    trend_data = comparison_all.groupby("Momento evaluación", observed=False).agg(
        **{
            "EVA": ("EVA general", "mean"),
            "Movilidad": ("Movilidad total", "mean"),
            "Handgrip": ("Handgrip promedio (kg)", "mean"),
            "Sit to Stand": ("Sit to Stand 30 s (rep.)", "mean"),
            "Equilibrio": ("Single Leg Balance promedio (s)", "mean"),
        }
    ).reset_index()

    # Resumen ejecutivo de cambios principales.
    initial_values = comparison_df.set_index("Indicador")["Inicial"]
    final_values = comparison_df.set_index("Indicador")["Final"]
    executive_metrics = [
        ("Dolor", relative_change(initial_values.get("EVA promedio"), final_values.get("EVA promedio"), True)),
        ("Movilidad", relative_change(initial_values.get("Movilidad global"), final_values.get("Movilidad global"))),
        ("Fuerza", relative_change(initial_values.get("Handgrip promedio (kg)"), final_values.get("Handgrip promedio (kg)"))),
        ("Sit to Stand", relative_change(initial_values.get("Sit to Stand (rep.)"), final_values.get("Sit to Stand (rep.)"))),
        ("Equilibrio", relative_change(initial_values.get("Equilibrio promedio (s)"), final_values.get("Equilibrio promedio (s)"))),
        ("Riesgo alto", relative_change(initial_values.get("Trabajadores con riesgo alto (%)"), final_values.get("Trabajadores con riesgo alto (%)"), True)),
    ]
    st.markdown('<div class="section-title">Resumen ejecutivo</div>', unsafe_allow_html=True)
    executive_cols = st.columns(6)
    for col, (label, change_value) in zip(executive_cols, executive_metrics):
        with col:
            note = "Mejora inicial-final" if change_value is not None and change_value > 0 else "Revisar evolución"
            metric_card("↗" if change_value is not None and change_value > 0 else "→", GREEN if change_value is not None and change_value > 0 else AMBER, label, format_change(change_value), note)

    st.markdown('<div class="section-title">Evolución por indicador</div>', unsafe_allow_html=True)
    chart_rows = [
        [("EVA", "Dolor promedio (EVA)", "puntos"), ("Movilidad", "Movilidad global", "puntos")],
        [("Handgrip", "Fuerza de prensión", "kg"), ("Sit to Stand", "Sit to Stand 30 segundos", "rep.")],
        [("Equilibrio", "Equilibrio unipodal", "s")],
    ]
    for row in chart_rows:
        columns = st.columns(len(row), gap="large")
        for col, (data_column, title, unit) in zip(columns, row):
            with col:
                st.plotly_chart(
                    single_indicator_chart(trend_data, data_column, title, unit),
                    use_container_width=True,
                    config={"displayModeBar": False},
                )

    st.markdown(
        f'<div class="section-title">Dashboard del momento seleccionado · {selected_moment}</div>',
        unsafe_allow_html=True,
    )

    total = int(filtered["RUT"].nunique())
    with_pain = int(
        filtered.loc[filtered["EVA general"].fillna(0) > 0, "RUT"].nunique()
    )
    high_risk = int(
        filtered.loc[
            filtered["Clasificación de riesgo"]
            .astype(str)
            .str.strip()
            .str.lower()
            .eq("alto"),
            "RUT",
        ].nunique()
    )

    kpi_cols = st.columns(6)
    kpi_data = [
        ("👥", NAVY, "Trabajadores", f"{total}", "Total evaluados"),
        ("❤", RED, "Con dolor", f"{percentage(with_pain,total):.0f}%", f"{with_pain} de {total}"),
        ("⚠", AMBER, "Riesgo alto", f"{percentage(high_risk,total):.0f}%", f"{high_risk} de {total}"),
        ("✋", GREEN, "Handgrip", f"{filtered['Handgrip promedio (kg)'].mean():.1f} kg", "Promedio"),
        ("🏃", GREEN, "Sit to Stand", f"{filtered['Sit to Stand 30 s (rep.)'].mean():.1f}", "Repeticiones"),
        ("⚖", GREEN, "Equilibrio", f"{filtered['Single Leg Balance promedio (s)'].mean():.1f} s", "Promedio"),
    ]

    for col, data in zip(kpi_cols, kpi_data):
        with col:
            metric_card(*data)

    risk_counts = (
        filtered["Clasificación de riesgo"]
        .fillna("Sin clasificar")
        .astype(str)
        .str.title()
        .value_counts()
        .rename_axis("Riesgo")
        .reset_index(name="Trabajadores")
    )

    activity_counts = (
        filtered["IPAQ"]
        .fillna("Sin registro")
        .astype(str)
        .str.title()
        .value_counts()
        .rename_axis("Nivel")
        .reset_index(name="Trabajadores")
    )

    c1, c2, c3 = st.columns([.9, 1.3, .9], gap="large")

    with c1:
        st.plotly_chart(
            donut_chart(
                risk_counts,
                "Riesgo",
                "Trabajadores",
                {"Bajo": GREEN, "Moderado": AMBER, "Alto": RED},
                "Clasificación de riesgo",
            ),
            use_container_width=True,
            config={"displayModeBar": False},
        )

    with c2:
        st.plotly_chart(
            pain_chart(filtered),
            use_container_width=True,
            config={"displayModeBar": False},
        )

    with c3:
        st.plotly_chart(
            donut_chart(
                activity_counts,
                "Nivel",
                "Trabajadores",
                {
                    "Alto": GREEN, "Alta": GREEN, "Muy Activo": GREEN, "Muy Activa": GREEN,
                    "Moderado": "#3B82F6", "Moderada": "#3B82F6",
                    "Bajo": "#F59E0B", "Baja": "#F59E0B",
                    "Sedentario": RED, "Sedentaria": RED,
                    "Sin Registro": "#94A3B8",
                },
                "Actividad física (IPAQ)",
            ),
            use_container_width=True,
            config={"displayModeBar": False},
        )

    csv_data = filtered.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        "Descargar resultados del Dashboard",
        data=csv_data,
        file_name="dashboard_filtrado_activa_tu_vida_v2.csv",
        mime="text/csv",
    )


elif section == "Evolución":
    st.markdown(
        '<div class="section-title">Comparación Inicial · Intermedia · Final</div>',
        unsafe_allow_html=True,
    )

    evolution_area_options = [
        "Todas",
        *sorted(df_all["Área"].dropna().astype(str).unique().tolist()),
    ]
    evolution_shift_options = [
        "Todos",
        *sorted(df_all["Turno"].dropna().astype(str).unique().tolist()),
    ]

    filter_a, filter_b = st.columns(2)
    with filter_a:
        evolution_area = st.selectbox("Área", evolution_area_options, key="evolution_area")
    with filter_b:
        evolution_shift = st.selectbox("Turno", evolution_shift_options, key="evolution_shift")

    evolution_df = apply_filters(df_all, evolution_area, evolution_shift)
    moment_order = ["Inicial", "Intermedia", "Final"]
    evolution_df["Momento evaluación"] = pd.Categorical(
        evolution_df["Momento evaluación"], categories=moment_order, ordered=True
    )

    available_moments = set(evolution_df["Momento evaluación"].dropna().astype(str))
    missing_moments = [moment for moment in moment_order if moment not in available_moments]
    if missing_moments:
        st.warning(
            "Faltan registros para: " + ", ".join(missing_moments) + ". "
            "La comparación se calculará con los momentos disponibles."
        )

    indicator_config = [
        ("EVA general", "EVA promedio", "menor"),
        ("Movilidad total", "Movilidad global", "mayor"),
        ("Handgrip promedio (kg)", "Handgrip promedio", "mayor"),
        ("Sit to Stand 30 s (rep.)", "Sit to Stand", "mayor"),
        ("Single Leg Balance promedio (s)", "Equilibrio promedio", "mayor"),
    ]

    summary_rows = []
    for column, label, direction in indicator_config:
        grouped = evolution_df.groupby("Momento evaluación", observed=False)[column].mean()
        values = {moment: grouped.get(moment, pd.NA) for moment in moment_order}
        initial = values["Inicial"]
        final = values["Final"]
        change = final - initial if pd.notna(initial) and pd.notna(final) else pd.NA
        if pd.isna(change):
            interpretation = "Sin comparación"
        elif abs(change) < 0.01:
            interpretation = "Estable"
        elif (direction == "mayor" and change > 0) or (direction == "menor" and change < 0):
            interpretation = "Mejoró"
        else:
            interpretation = "Empeoró"
        summary_rows.append({
            "Indicador": label,
            "Inicial": values["Inicial"],
            "Intermedia": values["Intermedia"],
            "Final": values["Final"],
            "Cambio Inicial-Final": change,
            "Resultado": interpretation,
        })

    summary_df = pd.DataFrame(summary_rows)
    st.dataframe(
        summary_df.style.format({
            "Inicial": "{:.1f}",
            "Intermedia": "{:.1f}",
            "Final": "{:.1f}",
            "Cambio Inicial-Final": "{:+.1f}",
        }),
        use_container_width=True,
        hide_index=True,
    )

    risk_by_moment = (
        evolution_df.assign(
            RiesgoAlto=evolution_df["Clasificación de riesgo"]
            .astype(str).str.strip().str.casefold().eq("alto")
        )
        .groupby("Momento evaluación", observed=False)
        .agg(Trabajadores=("RUT", "nunique"), RiesgoAlto=("RiesgoAlto", "sum"))
        .reset_index()
    )
    risk_by_moment["Riesgo alto (%)"] = (
        risk_by_moment["RiesgoAlto"] / risk_by_moment["Trabajadores"].replace(0, pd.NA) * 100
    )

    graph_data = evolution_df.groupby("Momento evaluación", observed=False).agg(
        **{
            "EVA promedio": ("EVA general", "mean"),
            "Movilidad global": ("Movilidad total", "mean"),
            "Handgrip promedio": ("Handgrip promedio (kg)", "mean"),
            "Sit to Stand": ("Sit to Stand 30 s (rep.)", "mean"),
            "Equilibrio promedio": ("Single Leg Balance promedio (s)", "mean"),
        }
    ).reset_index()

    st.markdown('<div class="section-title">Evolución por indicador</div>', unsafe_allow_html=True)
    evolution_chart_rows = [
        [("EVA promedio", "Dolor promedio (EVA)", "puntos"), ("Movilidad global", "Movilidad global", "puntos")],
        [("Handgrip promedio", "Fuerza de prensión", "kg"), ("Sit to Stand", "Sit to Stand 30 segundos", "rep.")],
        [("Equilibrio promedio", "Equilibrio unipodal", "s")],
    ]
    for row in evolution_chart_rows:
        columns = st.columns(len(row), gap="large")
        for col, (data_column, title, unit) in zip(columns, row):
            with col:
                st.plotly_chart(
                    single_indicator_chart(graph_data, data_column, title, unit),
                    use_container_width=True,
                    config={"displayModeBar": False},
                )

    risk_by_moment["Etiqueta"] = risk_by_moment.apply(
        lambda row: f"{int(row['RiesgoAlto'])} trabajador{'es' if int(row['RiesgoAlto']) != 1 else ''}<br>{row['Riesgo alto (%)']:.0f}%",
        axis=1,
    )
    fig_risk = px.bar(
        risk_by_moment,
        x="Momento evaluación",
        y="Riesgo alto (%)",
        color="Momento evaluación",
        text="Etiqueta",
        title="Trabajadores con riesgo musculoesquelético alto",
        category_orders={"Momento evaluación": moment_order},
        color_discrete_map=MOMENT_COLORS,
    )
    max_risk = pd.to_numeric(risk_by_moment["Riesgo alto (%)"], errors="coerce").max()
    fig_risk.update_traces(textposition="outside", cliponaxis=False)
    fig_risk.update_layout(
        yaxis_title="Porcentaje",
        xaxis_title="",
        showlegend=False,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        yaxis=dict(range=[0, max(10, float(max_risk or 0) * 1.35)], gridcolor="#E9EEF3"),
        height=360,
    )
    st.plotly_chart(fig_risk, use_container_width=True, config={"displayModeBar": False})
    if len(risk_by_moment) >= 2:
        risk_initial = risk_by_moment.loc[risk_by_moment["Momento evaluación"].astype(str) == "Inicial", "RiesgoAlto"]
        risk_final = risk_by_moment.loc[risk_by_moment["Momento evaluación"].astype(str) == "Final", "RiesgoAlto"]
        if not risk_initial.empty and not risk_final.empty and float(risk_initial.iloc[0]) > 0:
            reduction = (float(risk_initial.iloc[0]) - float(risk_final.iloc[0])) / float(risk_initial.iloc[0]) * 100
            if reduction > 0:
                st.success(f"La cantidad de trabajadores con riesgo alto disminuyó un {reduction:.0f}% entre la evaluación inicial y final.")

    st.markdown(
        '<div class="section-title">Evolución individual del trabajador</div>',
        unsafe_allow_html=True,
    )

    worker_options = (
        evolution_df[["RUT", "Nombre completo"]]
        .drop_duplicates("RUT")
        .sort_values("Nombre completo")
    )
    worker_labels = {
        f"{row['Nombre completo']} · {row['RUT']}": row["RUT"]
        for _, row in worker_options.iterrows()
    }

    if not worker_labels:
        st.info("No existen trabajadores para los filtros seleccionados.")
    else:
        selected_worker_label = st.selectbox(
            "Seleccionar trabajador",
            list(worker_labels.keys()),
            key="evolution_worker",
        )
        worker_id = worker_labels[selected_worker_label]
        worker_history = evolution_df[evolution_df["RUT"] == worker_id].copy()
        worker_history = worker_history.sort_values("Momento evaluación")

        comparison_columns = [
            "Momento evaluación", "Fecha evaluación", "EVA general", "Movilidad total",
            "Handgrip promedio (kg)", "Sit to Stand 30 s (rep.)",
            "Single Leg Balance promedio (s)", "IPAQ", "Clasificación de riesgo",
            "Puntaje cuestionario funcional",
        ]
        st.dataframe(
            worker_history[comparison_columns],
            use_container_width=True,
            hide_index=True,
        )

        # Vista individual: cada indicador conserva su propia escala y unidad.
        individual_metrics = [
            ("EVA general", "Dolor (EVA)", True, "puntos"),
            ("Movilidad total", "Movilidad", False, "puntos"),
            ("Handgrip promedio (kg)", "Handgrip", False, "kg"),
            ("Sit to Stand 30 s (rep.)", "Sit to Stand", False, "rep."),
            ("Single Leg Balance promedio (s)", "Equilibrio", False, "s"),
        ]
        initial_view = worker_history[worker_history["Momento evaluación"].astype(str) == "Inicial"]
        intermediate_view = worker_history[worker_history["Momento evaluación"].astype(str) == "Intermedia"]
        final_view = worker_history[worker_history["Momento evaluación"].astype(str) == "Final"]
        metric_groups = [individual_metrics[:3], individual_metrics[3:]]
        for metric_group in metric_groups:
            card_columns = st.columns(len(metric_group), gap="large")
            for col, (metric_column, metric_label, lower_is_better, unit) in zip(card_columns, metric_group):
                initial_value = pd.to_numeric(initial_view[metric_column], errors="coerce").iloc[0] if not initial_view.empty else pd.NA
                intermediate_value = pd.to_numeric(intermediate_view[metric_column], errors="coerce").iloc[0] if not intermediate_view.empty else pd.NA
                final_value = pd.to_numeric(final_view[metric_column], errors="coerce").iloc[-1] if not final_view.empty else pd.NA
                change_value = relative_change(initial_value, final_value, lower_is_better)
                css_class = "change-good" if change_value is not None and change_value > 0 else "change-watch" if change_value is not None and abs(change_value) < 3 else "change-alert"
                def display_value(value):
                    return "—" if pd.isna(value) else f"{float(value):.1f}"
                with col:
                    st.markdown(
                        f"""
                        <div class="evolution-card">
                            <div class="evolution-card-title">{metric_label}</div>
                            <div class="evolution-values">{display_value(initial_value)} → {display_value(intermediate_value)} → {display_value(final_value)} {unit}</div>
                            <div class="evolution-change {css_class}">{format_change(change_value)} entre inicial y final</div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

        st.markdown('<div class="section-title">Gráficos individuales</div>', unsafe_allow_html=True)
        individual_chart_rows = [individual_metrics[:2], individual_metrics[2:4], individual_metrics[4:]]
        for row in individual_chart_rows:
            columns = st.columns(len(row), gap="large")
            for col, (metric_column, metric_label, _lower_is_better, unit) in zip(columns, row):
                with col:
                    st.plotly_chart(
                        single_indicator_chart(worker_history, metric_column, metric_label, unit),
                        use_container_width=True,
                        config={"displayModeBar": False},
                    )

        initial_rows = worker_history[
            worker_history["Momento evaluación"].astype(str) == "Inicial"
        ]
        final_rows = worker_history[
            worker_history["Momento evaluación"].astype(str) == "Final"
        ]
        conclusion = "Evaluación de evolución aún incompleta."
        recommendation_status = "Seguimiento pendiente"
        recommendation_text = (
            "El trabajador todavía no cuenta con evaluaciones inicial y final completas. "
            "Se recomienda completar las mediciones pendientes antes de emitir una conclusión definitiva."
        )
        if not initial_rows.empty and not final_rows.empty:
            initial = initial_rows.iloc[0]
            final = final_rows.iloc[-1]
            eva_change = final["EVA general"] - initial["EVA general"]
            mobility_change = final["Movilidad total"] - initial["Movilidad total"]
            grip_change = final["Handgrip promedio (kg)"] - initial["Handgrip promedio (kg)"]
            sts_change = final["Sit to Stand 30 s (rep.)"] - initial["Sit to Stand 30 s (rep.)"]
            balance_change = final["Single Leg Balance promedio (s)"] - initial["Single Leg Balance promedio (s)"]

            favorable = sum([
                eva_change < 0,
                mobility_change > 0,
                grip_change > 0,
                sts_change > 0,
                balance_change > 0,
            ])
            if favorable >= 4:
                conclusion = "Evolución general favorable."
            elif favorable >= 2:
                conclusion = "Evolución parcialmente favorable."
            else:
                conclusion = "Sin mejoría global relevante."

            st.success(
                f"{conclusion} EVA {eva_change:+.1f}; movilidad {mobility_change:+.1f}; "
                f"Handgrip {grip_change:+.1f} kg; Sit to Stand {sts_change:+.1f}; "
                f"equilibrio {balance_change:+.1f} s."
            )
            recommendation_status, recommendation_class, recommendation_text = worker_recommendation(initial, final)
            st.markdown(
                f"""
                <div class="recommendation-box">
                    <div class="recommendation-title {recommendation_class}">Recomendación para este trabajador · {recommendation_status}</div>
                    {recommendation_text}
                </div>
                """,
                unsafe_allow_html=True,
            )
        else:
            st.info("Este trabajador aún no posee evaluación inicial y final completas.")

        evolution_pdf = build_worker_evolution_pdf(
            history=worker_history,
            logo_path=ASSETS_DIR / "logo_activa_tu_vida.png",
            conclusion=conclusion,
            recommendation_status=recommendation_status,
            recommendation_text=recommendation_text,
        )
        selected_worker_name = str(worker_history["Nombre completo"].iloc[-1])
        safe_worker_name = "".join(
            character if character.isalnum() else "_"
            for character in selected_worker_name
        ).strip("_") or "trabajador"
        st.download_button(
            "📄 Descargar evolución del trabajador en PDF",
            data=evolution_pdf,
            file_name=f"evolucion_activa_tu_vida_{safe_worker_name}.pdf",
            mime="application/pdf",
            use_container_width=True,
            key=f"download_evolution_pdf_{worker_id}",
        )

    st.markdown(
        '<div class="section-title">Recomendaciones para todos los trabajadores</div>',
        unsafe_allow_html=True,
    )
    st.caption(
        "Resumen automático de apoyo profesional. Las recomendaciones deben ser revisadas y validadas por el kinesiólogo responsable."
    )

    recommendation_rows = []
    for worker_id, history in evolution_df.groupby("RUT"):
        history = history.sort_values("Momento evaluación")
        initial_rows_all = history[history["Momento evaluación"].astype(str) == "Inicial"]
        final_rows_all = history[history["Momento evaluación"].astype(str) == "Final"]
        name = str(history["Nombre completo"].dropna().iloc[0]) if history["Nombre completo"].notna().any() else str(worker_id)
        area = str(history["Área"].dropna().iloc[0]) if history["Área"].notna().any() else "Sin registro"

        if initial_rows_all.empty or final_rows_all.empty:
            status = "Evaluación incompleta"
            recommendation = "Completar la evaluación inicial y final antes de emitir una recomendación de evolución."
        else:
            status, _css, recommendation = worker_recommendation(
                initial_rows_all.iloc[0], final_rows_all.iloc[-1]
            )

        recommendation_rows.append({
            "ID trabajador": worker_id,
            "Trabajador": name,
            "Área": area,
            "Estado": status,
            "Recomendación": recommendation,
        })

    recommendations_df = pd.DataFrame(recommendation_rows).sort_values(
        ["Estado", "Trabajador"]
    )
    st.dataframe(
        recommendations_df,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Recomendación": st.column_config.TextColumn(width="large"),
        },
    )

    recommendations_csv = recommendations_df.to_csv(index=False).encode("utf-8-sig")
    download_a, download_b = st.columns(2)
    with download_a:
        evolution_csv = evolution_df.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            "Descargar evaluaciones comparadas",
            data=evolution_csv,
            file_name="evolucion_inicial_intermedia_final.csv",
            mime="text/csv",
            use_container_width=True,
        )
    with download_b:
        st.download_button(
            "Descargar recomendaciones por trabajador",
            data=recommendations_csv,
            file_name="recomendaciones_trabajadores_activa_tu_vida.csv",
            mime="text/csv",
            use_container_width=True,
        )


elif section == "Trabajadores":
    filter_a, filter_b = st.columns(2)

    with filter_a:
        selected_area = st.selectbox("Área", area_options, key="workers_area")

    with filter_b:
        selected_shift = st.selectbox("Turno", shift_options, key="workers_shift")

    search = st.text_input(
        "Buscar trabajador",
        placeholder="Nombre o RUT",
        label_visibility="collapsed",
    )

    workers = apply_filters(df, selected_area, selected_shift, search)

    st.markdown(
        '<div class="section-title">Trabajadores evaluados</div>',
        unsafe_allow_html=True,
    )

    display_columns = [
        "RUT", "Nombre completo", "Área", "Cargo", "Turno",
        "EVA general", "Clasificación de riesgo",
        "Handgrip promedio (kg)", "Sit to Stand 30 s (rep.)",
        "Single Leg Balance promedio (s)", "IPAQ",
    ]

    st.dataframe(
        workers[display_columns],
        use_container_width=True,
        hide_index=True,
    )

    visible_csv = workers.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        "Descargar trabajadores visibles",
        data=visible_csv,
        file_name="trabajadores_visibles_activa_tu_vida_v2.csv",
        mime="text/csv",
    )

    st.markdown(
        '<div class="section-title">Ficha kinésica individual</div>',
        unsafe_allow_html=True,
    )

    if workers.empty:
        st.info("No hay trabajadores disponibles.")
    else:
        selected = st.selectbox(
            "Seleccionar trabajador",
            workers["Nombre completo"].astype(str).tolist(),
        )

        worker = workers[
            workers["Nombre completo"].astype(str) == selected
        ].iloc[0]

        st.markdown(
            f"""
            <div class="worker-header">
                <h3>{worker['Nombre completo']}</h3>
                <p>{worker['RUT']} · {worker['Área']} · {worker['Cargo']} · {worker['Turno']}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        tab_info, tab_dolor, tab_mov, tab_fuerza, tab_salud, tab_funcional = st.tabs(
            [
                "Información",
                "Dolor",
                "Movilidad",
                "Fuerza y equilibrio",
                "Salud",
                "Cuestionario funcional",
            ]
        )

        with tab_info:
            info_items = [
                ("Empresa", worker["Empresa"]),
                ("Faena", worker["Faena"]),
                ("Edad", worker["Edad"]),
                ("Sexo", worker["Sexo"]),
                ("Fecha", worker["Fecha evaluación"]),
                ("Evaluador", worker["Evaluador"]),
            ]
            info_columns = st.columns(3)
            for index, (label, value) in enumerate(info_items):
                with info_columns[index % 3]:
                    st.markdown(
                        f'<div class="info-card"><div class="info-label">{escape(label)}</div>'
                        f'<div class="info-value">{escape(display_text(value))}</div></div>',
                        unsafe_allow_html=True,
                    )
            st.markdown("**Clasificación de riesgo**")
            st.markdown(risk_badge(worker["Clasificación de riesgo"]), unsafe_allow_html=True)

            worker_pdf = build_worker_pdf(worker)
            safe_worker_name = "_".join(str(worker["Nombre completo"]).strip().split())
            st.download_button(
                "📄 Descargar informe individual en PDF",
                data=worker_pdf,
                file_name=f"informe_activa_tu_vida_{safe_worker_name}.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

        with tab_dolor:
            st.metric("EVA general", f"{worker['EVA general']:.1f}/10")
            pain_cols = [
                "Dolor cervical", "Dolor hombro derecho", "Dolor hombro izquierdo",
                "Dolor dorsal", "Dolor lumbar", "Dolor cadera",
                "Dolor rodilla derecha", "Dolor rodilla izquierda",
                "Dolor tobillo derecho", "Dolor tobillo izquierdo",
            ]
            st.dataframe(
                pd.DataFrame({
                    "Zona": pain_cols,
                    "EVA": [worker[c] for c in pain_cols],
                }),
                use_container_width=True,
                hide_index=True,
            )

        with tab_mov:
            mobility_cols = [
                "Movilidad cervical", "Movilidad hombro", "Movilidad columna",
                "Movilidad cadera", "Movilidad rodilla", "Movilidad tobillo",
            ]
            st.metric("Movilidad global", mobility_display(worker["Movilidad total"]))
            st.dataframe(
                pd.DataFrame({
                    "Segmento": [column.replace("Movilidad ", "").title() for column in mobility_cols],
                    "Resultado": [mobility_segment_display(worker[c]) for c in mobility_cols],
                }),
                use_container_width=True,
                hide_index=True,
            )

        with tab_fuerza:
            cols = st.columns(4)
            cols[0].metric("Handgrip derecha", f"{worker['Handgrip derecha (kg)']:.1f} kg")
            cols[1].metric("Handgrip izquierda", f"{worker['Handgrip izquierda (kg)']:.1f} kg")
            cols[2].metric("Sit to Stand", f"{worker['Sit to Stand 30 s (rep.)']:.0f} rep")
            cols[3].metric("Equilibrio promedio", f"{worker['Single Leg Balance promedio (s)']:.1f} s")

        with tab_salud:
            cols = st.columns(3)
            cols[0].metric(
                "Presión arterial",
                f"{worker['Presión arterial sistólica']:.0f}/{worker['Presión arterial diastólica']:.0f}",
            )
            cols[1].metric(
                "Frecuencia cardíaca",
                f"{worker['Frecuencia cardíaca reposo']:.0f} lpm",
            )
            cols[2].metric("IPAQ", str(worker["IPAQ"]))
            st.write(f"Tiempo sentado: {worker['Tiempo sentado (min/día)']:.0f} min/día")

        with tab_funcional:
            st.metric(
                str(worker["Cuestionario funcional"]),
                f"{worker['Puntaje cuestionario funcional']:.0f} puntos",
            )
            st.write(f"Clasificación: {worker['Clasificación funcional']}")
            st.markdown("#### Recomendación profesional")
            st.info(str(worker["Recomendación profesional"]))


st.markdown(
    '<div class="footer-brand">Activa Tu Vida v2.5 Final · Salud · Bienestar · Online</div>',
    unsafe_allow_html=True,
)
