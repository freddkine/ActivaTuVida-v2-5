from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Iterable

import pandas as pd
from reportlab.graphics.charts.linecharts import HorizontalLineChart
from reportlab.graphics.shapes import Drawing, String
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    Image,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

NAVY = colors.HexColor("#0E2A55")
NAVY_2 = colors.HexColor("#153C73")
GREEN = colors.HexColor("#7DB343")
GREEN_LIGHT = colors.HexColor("#EEF7E5")
RED = colors.HexColor("#D6453D")
AMBER = colors.HexColor("#E9A11B")
MUTED = colors.HexColor("#68778A")
BORDER = colors.HexColor("#DFE7EF")
BG = colors.HexColor("#F7F9FC")
WHITE = colors.white

MOMENTS = ["Inicial", "Intermedia", "Final"]


def _safe(value, decimals: int = 1, suffix: str = "") -> str:
    number = pd.to_numeric(pd.Series([value]), errors="coerce").iloc[0]
    if pd.isna(number):
        return "Sin registro"
    return f"{float(number):.{decimals}f}{suffix}"


def _text(value) -> str:
    if value is None or pd.isna(value):
        return "Sin registro"
    text = str(value).strip()
    return text or "Sin registro"


def _row_for_moment(history: pd.DataFrame, moment: str) -> pd.Series | None:
    rows = history[history["Momento evaluación"].astype(str).str.casefold() == moment.casefold()]
    if rows.empty:
        return None
    return rows.sort_values("Fecha evaluación").iloc[-1]


def _metric_values(history: pd.DataFrame, column: str) -> list[float | None]:
    values: list[float | None] = []
    for moment in MOMENTS:
        row = _row_for_moment(history, moment)
        if row is None:
            values.append(None)
            continue
        value = pd.to_numeric(pd.Series([row.get(column)]), errors="coerce").iloc[0]
        values.append(None if pd.isna(value) else float(value))
    return values


def _line_chart(title: str, values: list[float | None], unit: str = "") -> Drawing:
    clean = [value for value in values if value is not None]
    drawing = Drawing(240, 145)
    drawing.add(String(6, 129, title, fontName="Helvetica-Bold", fontSize=9, fillColor=NAVY))

    if not clean:
        drawing.add(String(6, 68, "Sin datos disponibles", fontSize=8, fillColor=MUTED))
        return drawing

    numeric = [float(value) if value is not None else float("nan") for value in values]
    minimum = min(clean)
    maximum = max(clean)
    spread = max(maximum - minimum, 1.0)

    chart = HorizontalLineChart()
    chart.x = 32
    chart.y = 25
    chart.height = 88
    chart.width = 190
    chart.data = [numeric]
    chart.categoryAxis.categoryNames = MOMENTS
    chart.categoryAxis.labels.fontSize = 7
    chart.categoryAxis.labels.fillColor = MUTED
    chart.valueAxis.valueMin = max(0, minimum - spread * 0.35)
    chart.valueAxis.valueMax = maximum + spread * 0.45
    chart.valueAxis.valueStep = max((chart.valueAxis.valueMax - chart.valueAxis.valueMin) / 4, 1)
    chart.valueAxis.labels.fontSize = 7
    chart.valueAxis.labels.fillColor = MUTED
    chart.valueAxis.gridStrokeColor = BORDER
    chart.lines[0].strokeColor = NAVY_2
    chart.lines[0].strokeWidth = 2.5
    chart.lines[0].symbol = None
    drawing.add(chart)

    labels = []
    for value in values:
        labels.append("—" if value is None else f"{value:.1f}{unit}")
    drawing.add(String(32, 6, "   ·   ".join(labels), fontSize=6.8, fillColor=NAVY))
    return drawing


def _risk_color(risk: str):
    text = risk.strip().casefold()
    if text == "alto":
        return RED
    if text == "moderado":
        return AMBER
    if text == "bajo":
        return GREEN
    return MUTED


def build_worker_pdf(
    history: pd.DataFrame,
    logo_path: str | Path | None,
    conclusion: str,
    recommendation_status: str,
    recommendation_text: str,
) -> bytes:
    history = history.copy().sort_values("Fecha evaluación")
    latest = history.iloc[-1]
    initial = _row_for_moment(history, "Inicial")
    final = _row_for_moment(history, "Final")

    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=1.35 * cm,
        leftMargin=1.35 * cm,
        topMargin=1.25 * cm,
        bottomMargin=1.2 * cm,
        title=f"Informe individual - {_text(latest.get('Nombre completo'))}",
        author="Activa Tu Vida",
    )

    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="TitleATV", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=20, leading=23, textColor=NAVY, alignment=TA_LEFT, spaceAfter=5))
    styles.add(ParagraphStyle(name="SubtitleATV", parent=styles["Normal"], fontSize=9, leading=12, textColor=MUTED, spaceAfter=8))
    styles.add(ParagraphStyle(name="SectionATV", parent=styles["Heading2"], fontName="Helvetica-Bold", fontSize=11, leading=14, textColor=NAVY, spaceBefore=7, spaceAfter=6))
    styles.add(ParagraphStyle(name="BodyATV", parent=styles["BodyText"], fontSize=8.7, leading=12, textColor=NAVY))
    styles.add(ParagraphStyle(name="SmallATV", parent=styles["BodyText"], fontSize=7.4, leading=10, textColor=MUTED))
    styles.add(ParagraphStyle(name="CenterSmallATV", parent=styles["BodyText"], fontSize=7.4, leading=9, textColor=MUTED, alignment=TA_CENTER))

    story = []

    header_left = []
    logo = Path(logo_path) if logo_path else None
    if logo and logo.exists():
        header_left.append(Image(str(logo), width=4.6 * cm, height=1.45 * cm, kind="proportional"))
    else:
        header_left.append(Paragraph("ACTIVA TU VIDA", styles["TitleATV"]))

    header_right = [
        Paragraph("INFORME INDIVIDUAL", ParagraphStyle("hdr", parent=styles["TitleATV"], alignment=2, fontSize=14)),
        Paragraph("Evaluación inicial · intermedia · final", ParagraphStyle("hdr2", parent=styles["SubtitleATV"], alignment=2)),
    ]
    header_table = Table([[header_left, header_right]], colWidths=[8.2 * cm, 9.0 * cm])
    header_table.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LINEBELOW", (0, 0), (-1, -1), 1, GREEN),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    story.extend([header_table, Spacer(1, 0.3 * cm)])

    story.append(Paragraph(_text(latest.get("Nombre completo")), styles["TitleATV"]))
    story.append(Paragraph(
        f"ID: {_text(latest.get('RUT'))} &nbsp;&nbsp;|&nbsp;&nbsp; Empresa: {_text(latest.get('Empresa'))} &nbsp;&nbsp;|&nbsp;&nbsp; Fecha de emisión: {pd.Timestamp.today().strftime('%d/%m/%Y')}",
        styles["SubtitleATV"],
    ))

    personal_data = [
        ["Área", _text(latest.get("Área")), "Cargo", _text(latest.get("Cargo"))],
        ["Faena", _text(latest.get("Faena")), "Turno", _text(latest.get("Turno"))],
        ["Edad", _safe(latest.get("Edad"), 0, " años"), "Sexo", _text(latest.get("Sexo"))],
    ]
    info_table = Table(personal_data, colWidths=[2.1 * cm, 6.4 * cm, 2.1 * cm, 6.4 * cm])
    info_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), GREEN_LIGHT),
        ("BACKGROUND", (2, 0), (2, -1), GREEN_LIGHT),
        ("TEXTCOLOR", (0, 0), (-1, -1), NAVY),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.5, BORDER),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.extend([info_table, Spacer(1, 0.35 * cm)])

    story.append(Paragraph("Resumen de evolución", styles["SectionATV"]))

    metrics = [
        ("Dolor EVA", "EVA general", "", True),
        ("Movilidad global", "Movilidad total", "", False),
        ("Handgrip", "Handgrip promedio (kg)", " kg", False),
        ("Sit to Stand", "Sit to Stand 30 s (rep.)", " rep.", False),
        ("Equilibrio", "Single Leg Balance promedio (s)", " s", False),
    ]
    metric_cells = []
    for label, column, suffix, lower_better in metrics:
        ini = None if initial is None else pd.to_numeric(pd.Series([initial.get(column)]), errors="coerce").iloc[0]
        fin = None if final is None else pd.to_numeric(pd.Series([final.get(column)]), errors="coerce").iloc[0]
        if ini is None or fin is None or pd.isna(ini) or pd.isna(fin):
            change_text = "Sin comparación"
            result = "Pendiente"
            result_color = MUTED
        else:
            delta = float(fin) - float(ini)
            favorable = delta < 0 if lower_better else delta > 0
            stable = abs(delta) < 0.05
            result = "Estable" if stable else "Mejoró" if favorable else "Empeoró"
            result_color = MUTED if stable else GREEN if favorable else RED
            change_text = f"{float(ini):.1f} → {float(fin):.1f}{suffix}"
        box = Table([
            [Paragraph(label, styles["SmallATV"])],
            [Paragraph(change_text, ParagraphStyle("mval", parent=styles["BodyATV"], fontName="Helvetica-Bold", fontSize=11))],
            [Paragraph(result, ParagraphStyle("mres", parent=styles["SmallATV"], textColor=result_color, fontName="Helvetica-Bold"))],
        ], colWidths=[3.15 * cm])
        box.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), WHITE),
            ("BOX", (0, 0), (-1, -1), 0.7, BORDER),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        metric_cells.append(box)

    metric_table = Table([metric_cells], colWidths=[3.35 * cm] * 5)
    metric_table.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))
    story.extend([metric_table, Spacer(1, 0.35 * cm)])

    story.append(Paragraph("Comparación por momento de evaluación", styles["SectionATV"]))
    comparison_header = ["Indicador", *MOMENTS]
    comparison_data = [comparison_header]
    comparison_columns = [
        ("Dolor EVA", "EVA general", ""),
        ("Movilidad hombro", "Movilidad hombro", "%"),
        ("Movilidad cadera", "Movilidad cadera", "%"),
        ("Movilidad tobillo", "Movilidad tobillo", "%"),
        ("Handgrip promedio", "Handgrip promedio (kg)", " kg"),
        ("Sit to Stand", "Sit to Stand 30 s (rep.)", " rep."),
        ("Equilibrio promedio", "Single Leg Balance promedio (s)", " s"),
        ("Riesgo", "Clasificación de riesgo", ""),
        ("IPAQ", "IPAQ", ""),
    ]
    for label, column, suffix in comparison_columns:
        row = [label]
        for moment in MOMENTS:
            record = _row_for_moment(history, moment)
            if record is None:
                row.append("—")
            elif column in {"Clasificación de riesgo", "IPAQ"}:
                row.append(_text(record.get(column)))
            else:
                row.append(_safe(record.get(column), 1, suffix))
        comparison_data.append(row)

    comparison_table = Table(comparison_data, colWidths=[5.0 * cm, 4.0 * cm, 4.0 * cm, 4.0 * cm], repeatRows=1)
    comparison_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), WHITE),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTNAME", (0, 1), (0, -1), "Helvetica-Bold"),
        ("TEXTCOLOR", (0, 1), (-1, -1), NAVY),
        ("FONTSIZE", (0, 0), (-1, -1), 7.5),
        ("GRID", (0, 0), (-1, -1), 0.45, BORDER),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [WHITE, BG]),
        ("ALIGN", (1, 1), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(comparison_table)

    story.append(PageBreak())
    story.append(Paragraph("Gráficos de evolución individual", styles["TitleATV"]))
    story.append(Paragraph("Cada gráfico muestra los resultados iniciales, intermedios y finales del trabajador.", styles["SubtitleATV"]))

    charts = [
        _line_chart("Dolor EVA", _metric_values(history, "EVA general")),
        _line_chart("Movilidad global", _metric_values(history, "Movilidad total"), "%"),
        _line_chart("Handgrip promedio", _metric_values(history, "Handgrip promedio (kg)"), " kg"),
        _line_chart("Sit to Stand 30 segundos", _metric_values(history, "Sit to Stand 30 s (rep.)"), " rep."),
        _line_chart("Equilibrio promedio", _metric_values(history, "Single Leg Balance promedio (s)"), " s"),
        _line_chart("Puntaje funcional", _metric_values(history, "Puntaje cuestionario funcional")),
    ]
    chart_table = Table([[charts[0], charts[1]], [charts[2], charts[3]], [charts[4], charts[5]]], colWidths=[8.6 * cm, 8.6 * cm])
    chart_table.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("BOX", (0, 0), (-1, -1), 0.5, BORDER),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, BORDER),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.extend([chart_table, Spacer(1, 0.35 * cm)])

    final_risk = _text(final.get("Clasificación de riesgo")) if final is not None else "Sin registro"
    risk_box = Table([
        [Paragraph("Resultado general", styles["SmallATV"]), Paragraph("Riesgo final", styles["SmallATV"])],
        [Paragraph(conclusion, ParagraphStyle("conc", parent=styles["BodyATV"], fontName="Helvetica-Bold", fontSize=10)),
         Paragraph(final_risk, ParagraphStyle("risk", parent=styles["BodyATV"], fontName="Helvetica-Bold", fontSize=10, textColor=_risk_color(final_risk), alignment=TA_CENTER))],
    ], colWidths=[13.1 * cm, 4.1 * cm])
    risk_box.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), GREEN_LIGHT),
        ("BOX", (0, 0), (-1, -1), 0.7, BORDER),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, BORDER),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    story.extend([risk_box, Spacer(1, 0.3 * cm)])

    recommendation_box = Table([
        [Paragraph(f"Recomendación profesional · {recommendation_status}", ParagraphStyle("rec_title", parent=styles["BodyATV"], fontName="Helvetica-Bold", fontSize=10, textColor=NAVY))],
        [Paragraph(recommendation_text, styles["BodyATV"])],
    ], colWidths=[17.2 * cm])
    recommendation_box.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), GREEN_LIGHT),
        ("BOX", (0, 0), (-1, -1), 0.8, GREEN),
        ("LINEBEFORE", (0, 0), (0, -1), 4, GREEN),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    story.extend([recommendation_box, Spacer(1, 0.35 * cm)])

    if final is not None:
        professional_note = _text(final.get("Recomendación profesional"))
        if professional_note != "Sin registro" and professional_note.casefold() not in recommendation_text.casefold():
            story.append(KeepTogether([
                Paragraph("Observación registrada en el Excel", styles["SectionATV"]),
                Paragraph(professional_note, styles["BodyATV"]),
            ]))

    story.extend([
        Spacer(1, 0.45 * cm),
        Paragraph(
            "Este informe es un apoyo para el seguimiento del programa Activa Tu Vida. Los resultados deben ser interpretados y validados por el profesional responsable, considerando la evaluación clínica y el contexto laboral del trabajador.",
            styles["SmallATV"],
        ),
        Spacer(1, 0.35 * cm),
        Paragraph("Activa Tu Vida · Salud, movimiento y bienestar", styles["CenterSmallATV"]),
    ])

    doc.build(story)
    return buffer.getvalue()
