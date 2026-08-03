
from __future__ import annotations
import pandas as pd
import plotly.express as px

NAVY = "#082F63"
GREEN = "#7DB343"
RED = "#EF493B"
AMBER = "#FFB21A"
TEXT = "#0E2A55"

def donut_chart(data, names, values, color_map, title):
    fig = px.pie(
        data,
        names=names,
        values=values,
        hole=0.6,
        color=names,
        color_discrete_map=color_map,
    )
    fig.update_traces(
        textposition="inside",
        textinfo="percent",
        marker=dict(line=dict(color="white", width=2)),
    )
    total = int(pd.to_numeric(data[values], errors="coerce").fillna(0).sum())
    fig.update_layout(
        title=dict(text=title, font=dict(size=15, color=TEXT)),
        margin=dict(l=5, r=5, t=45, b=20),
        paper_bgcolor="rgba(0,0,0,0)",
        font=dict(color=TEXT),
        legend=dict(orientation="h", y=-0.08, x=0.5, xanchor="center"),
        height=330,
        annotations=[dict(
            text=f"<b>{total}</b><br><span style='font-size:11px'>Trabajadores</span>",
            x=0.5,
            y=0.5,
            showarrow=False,
            font=dict(color=TEXT, size=18),
        )],
    )
    return fig

def pain_chart(df):
    mapping = {
        "Dolor cervical": "Cervical",
        "Dolor hombro derecho": "Hombro D.",
        "Dolor hombro izquierdo": "Hombro I.",
        "Dolor dorsal": "Dorsal",
        "Dolor lumbar": "Lumbar",
        "Dolor cadera": "Cadera",
        "Dolor rodilla derecha": "Rodilla D.",
        "Dolor rodilla izquierda": "Rodilla I.",
        "Dolor tobillo derecho": "Tobillo D.",
        "Dolor tobillo izquierdo": "Tobillo I.",
    }

    rows = []
    for column, label in mapping.items():
        rows.append({
            "Zona": label,
            "EVA promedio": pd.to_numeric(df[column], errors="coerce").mean(),
        })

    chart_df = pd.DataFrame(rows).sort_values("EVA promedio", ascending=False)

    fig = px.bar(
        chart_df,
        x="Zona",
        y="EVA promedio",
        text_auto=".1f",
    )
    fig.update_traces(marker_color=NAVY, textfont_color=TEXT)
    fig.update_layout(
        title=dict(text="Dolor por zona corporal", font=dict(size=15, color=TEXT)),
        margin=dict(l=10, r=10, t=45, b=10),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        yaxis=dict(range=[0, 10], gridcolor="#E9EEF3", title="EVA"),
        xaxis=dict(title="", showgrid=False, tickangle=-25),
        height=330,
    )
    return fig
