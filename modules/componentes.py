
from __future__ import annotations
import streamlit as st

NAVY = "#082F63"
GREEN = "#7DB343"
RED = "#EF493B"
AMBER = "#FFB21A"
TEXT = "#0E2A55"
MUTED = "#68778A"

def metric_card(icon: str, color: str, label: str, value: str, note: str) -> None:
    st.markdown(
        f"""
        <div class="metric-card">
            <div class="metric-icon" style="background:{color}">{icon}</div>
            <div class="metric-label">{label}</div>
            <div class="metric-value">{value}</div>
            <div class="metric-note">{note}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

def risk_badge(value: str) -> str:
    normalized = str(value).strip().lower()
    css = "badge-bajo"
    if normalized == "moderado":
        css = "badge-moderado"
    elif normalized == "alto":
        css = "badge-alto"

    return f'<span class="badge {css}">{str(value).title()}</span>'

def percentage(value: int | float, total: int | float) -> float:
    return 0.0 if not total else float(value) / float(total) * 100
