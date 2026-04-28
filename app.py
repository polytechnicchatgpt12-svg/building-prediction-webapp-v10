import io
import os
import traceback
from datetime import datetime
from typing import Any, Dict, List, Tuple

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from building_project_predictor import BuildingPredictor

APP_VERSION = "V7.0 - Premium Engineering UI + Graphical PDF + Exact Uploaded Prediction Logic"
EXCEL_PATH = "D_Building_2000_prediction_dataset.xlsx"
UNIVERSITY_LOGO = "university_logo.png"
APP_LOGO = "app_logo.png"

STUDENTS = ["Hashemi Sayed Baset", "Salehy Sayed Moh Meraj"]
SUPERVISOR = "Mikheev Pavel Yurievich"
UNIVERSITY = "Peter the Great St. Petersburg Polytechnic University (SPbSTU)"

GREEN = "#39A935"
DARK = "#0B1F3A"
TEAL = "#0F766E"
MUTED = "#64748B"
LIGHT = "#F4F8F6"
CARD = "rgba(255,255,255,0.92)"

COMPUTED_COLS = {"avg_floor_plate_m2", "planned_unit_cost_per_m2", "schedule_days_per_1000_m2"}
CORE_INPUTS = ["gross_floor_area_m2", "floors_count", "planned_cost", "planned_duration", "complexity_level", "building_use_type"]
SITE_INPUTS = ["climate_zone", "structural_system", "foundation_type", "soil_type", "seismic_zone_or_pga", "load_bearing_capacity", "temperature", "humidity", "weather_condition", "air_quality_index"]
RESOURCE_INPUTS = ["equipment_utilization", "material_intensity_per_m2", "labor_intensity_hr_per_m2"]

st.set_page_config(page_title="Building Project Prediction System", page_icon="🏗️", layout="wide", initial_sidebar_state="expanded")


def inject_css() -> None:
    st.markdown(
        f"""
        <style>
        .stApp {{
            background:
                radial-gradient(circle at 10% 10%, rgba(57,169,53,0.09), transparent 30%),
                radial-gradient(circle at 90% 20%, rgba(15,118,110,0.09), transparent 28%),
                linear-gradient(180deg, #f4f8f6 0%, #eef6f1 100%);
        }}
        section[data-testid="stSidebar"] {{
            background: linear-gradient(180deg, #08162b 0%, #0b1f3a 52%, #103654 100%);
            border-right: 1px solid rgba(255,255,255,0.08);
        }}
        section[data-testid="stSidebar"] * {{
            color: #f8fafc !important;
        }}
        .brand-wrap {{
            padding: 0.35rem 0 0.8rem 0;
        }}
        .topnav-card, .section-card, .stat-card, .feature-card, .info-card {{
            background: {CARD};
            border: 1px solid rgba(148,163,184,0.24);
            border-radius: 22px;
            box-shadow: 0 14px 30px rgba(11,31,58,0.07);
        }}
        .hero {{
            padding: 2rem 2rem;
            border-radius: 28px;
            background:
                linear-gradient(135deg, rgba(8,22,43,0.97) 0%, rgba(11,31,58,0.96) 38%, rgba(16,54,84,0.92) 72%, rgba(57,169,53,0.88) 100%);
            color: white;
            box-shadow: 0 24px 48px rgba(8,22,43,0.18);
            margin-bottom: 1.15rem;
            overflow: hidden;
            position: relative;
        }}
        .hero:before {{
            content: "";
            position: absolute;
            top: -60px;
            right: -60px;
            width: 220px;
            height: 220px;
            border-radius: 50%;
            background: rgba(255,255,255,0.08);
        }}
        .hero h1 {{
            font-size: 2.5rem;
            font-weight: 900;
            margin: 0 0 0.5rem 0;
            color: white;
        }}
        .hero p {{
            color: #e2f7e1;
            font-size: 1.02rem;
            line-height: 1.7;
            max-width: 950px;
            margin-bottom: 0.6rem;
        }}
        .version-pill {{
            display: inline-block;
            padding: 0.38rem 0.8rem;
            border-radius: 999px;
            font-size: 0.84rem;
            background: rgba(255,255,255,0.12);
            border: 1px solid rgba(255,255,255,0.22);
            color: white;
        }}
        .nav-grid {{
            display: grid;
            grid-template-columns: repeat(3, minmax(0, 1fr));
            gap: 0.9rem;
            margin: 0.5rem 0 1.1rem 0;
        }}
        .nav-box {{
            border-radius: 20px;
            padding: 1rem 1.1rem;
            background: white;
            border: 1px solid rgba(148,163,184,0.20);
            box-shadow: 0 10px 24px rgba(11,31,58,0.05);
        }}
        .nav-box h4 {{ margin: 0 0 0.35rem 0; color: {DARK}; font-size: 1rem; }}
        .nav-box p {{ margin: 0; color: {MUTED}; font-size: 0.92rem; line-height: 1.5; }}
        .section-card {{ padding: 1.2rem 1.3rem; margin-bottom: 1rem; }}
        .section-title {{ color: {DARK}; font-size: 1.28rem; font-weight: 900; margin-bottom: 0.35rem; }}
        .section-sub {{ color: {MUTED}; font-size: 0.95rem; line-height: 1.6; }}
        .feature-card {{ padding: 1rem 1.05rem; min-height: 165px; }}
        .feature-title {{ font-weight: 900; color: {DARK}; margin-bottom: 0.35rem; font-size: 1rem; }}
        .feature-text {{ color: {MUTED}; font-size: 0.92rem; line-height: 1.58; }}
        .feature-icon {{ font-size: 1.55rem; margin-bottom: 0.35rem; }}
        .stat-card {{ padding: 1rem; }}
        .kpi-label {{ color: {MUTED}; font-size: 0.83rem; font-weight: 800; text-transform: uppercase; letter-spacing: 0.05em; }}
        .kpi-value {{ color: {DARK}; font-size: 1.48rem; font-weight: 900; margin-top: 0.25rem; }}
        .kpi-sub {{ color: {MUTED}; font-size: 0.9rem; margin-top: 0.15rem; }}
        .green-callout {{
            border-left: 5px solid {GREEN};
            background: #edf9ed;
            color: {DARK};
            padding: 1rem 1rem;
            border-radius: 16px;
            margin-bottom: 0.65rem;
        }}
        .warn-box {{
            border-left: 5px solid #ea580c;
            background: #fff7ed;
            color: #9a3412;
            padding: 0.95rem 1rem;
            border-radius: 16px;
            margin-bottom: 0.55rem;
        }}
        .about-badge {{
            display: inline-block;
            padding: 0.25rem 0.6rem;
            border-radius: 999px;
            background: rgba(57,169,53,0.10);
            color: {GREEN};
            font-weight: 800;
            font-size: 0.83rem;
            margin-right: 0.4rem;
            margin-bottom: 0.35rem;
        }}
        div[data-testid="stMetric"] {{
            background: white;
            border: 1px solid rgba(148,163,184,0.22);
            padding: 0.95rem;
            border-radius: 18px;
            box-shadow: 0 10px 24px rgba(11,31,58,0.05);
        }}
        .stButton > button, .stDownloadButton > button {{
            border-radius: 14px;
            border: 0;
            background: linear-gradient(135deg, {GREEN} 0%, #2f8f2c 100%);
            color: white;
            font-weight: 800;
            padding: 0.72rem 1.1rem;
            box-shadow: 0 10px 22px rgba(57,169,53,0.25);
        }}
        .stTabs [data-baseweb="tab-list"] {{ gap: 0.55rem; }}
        .stTabs [data-baseweb="tab"] {{
            border-radius: 999px;
            padding: 0.55rem 1rem;
            background: white;
            border: 1px solid rgba(148,163,184,0.20);
        }}
        .stTabs [aria-selected="true"] {{
            background: rgba(57,169,53,0.12) !important;
            border-color: rgba(57,169,53,0.35) !important;
        }}
        .sidebar-note {{ color: #dbeafe !important; font-size: 0.9rem; line-height: 1.5; }}
        .home-photo-caption {{ text-align:center; color:{MUTED}; font-size:0.86rem; margin-top:-0.45rem; margin-bottom:0.3rem; }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def labelize(name: str) -> str:
    special = {
        "gross_floor_area_m2": "Gross Floor Area (m²)",
        "material_intensity_per_m2": "Material Intensity per m²",
        "labor_intensity_hr_per_m2": "Labor Intensity (hr/m²)",
        "planned_unit_cost_per_m2": "Planned Unit Cost per m²",
        "schedule_days_per_1000_m2": "Schedule Days per 1,000 m²",
        "avg_floor_plate_m2": "Average Floor Plate (m²)",
        "seismic_zone_or_pga": "Seismic Zone / PGA",
        "air_quality_index": "Air Quality Index",
    }
    return special.get(name, name.replace("_", " ").title())


def fmt_money(v: float) -> str:
    return f"${float(v):,.0f}"


def fmt_days(v: float) -> str:
    return f"{float(v):,.0f} days"


def fmt_pct(v: float) -> str:
    return f"{float(v) * 100:.2f}%"


def safe_float(value: Any, default: float = 0.0) -> float:
    try:
        if pd.isna(value):
            return default
        return float(value)
    except Exception:
        return default


def risk_color(risk: str) -> str:
    r = str(risk).lower()
    if "low" in r:
        return "#15803d"
    if "high" in r:
        return "#b91c1c"
    return "#b45309"


@st.cache_resource(show_spinner=False)
def load_system() -> BuildingPredictor:
    system = BuildingPredictor(EXCEL_PATH)
    system.load_data()
    system.train(system.data.copy())
    return system


def init_state() -> None:
    if "page" not in st.session_state:
        st.session_state.page = "Home"
    if "prediction_result" not in st.session_state:
        st.session_state.prediction_result = None
    if "raw_df" not in st.session_state:
        st.session_state.raw_df = None


def go_to(page: str) -> None:
    st.session_state.page = page


def render_sidebar(system: BuildingPredictor) -> None:
    with st.sidebar:
        st.markdown('<div class="brand-wrap">', unsafe_allow_html=True)
        if os.path.exists(UNIVERSITY_LOGO):
            st.image(UNIVERSITY_LOGO, use_container_width=True)
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown("### Navigation")
        page = st.radio("Go to", ["Home", "New Prediction", "About"], index=["Home", "New Prediction", "About"].index(st.session_state.page), label_visibility="collapsed")
        st.session_state.page = page
        st.divider()
        st.markdown("### Dashboard Overview")
        st.markdown('<div class="sidebar-note">This application supports early-stage building project decision-making by estimating cost performance, schedule performance, and risk level.</div>', unsafe_allow_html=True)
        st.divider()
        st.markdown("**Developed by**")
        for s in STUDENTS:
            st.write(s)
        st.markdown("**Supervisor**")
        st.write(SUPERVISOR)
        st.markdown("**University**")
        st.write(UNIVERSITY)
        st.divider()
        st.caption(APP_VERSION)


def numeric_stats(system: BuildingPredictor, col_name: str) -> Tuple[float, float, float, bool]:
    vals = pd.to_numeric(system.inputs_df[col_name], errors="coerce").dropna()
    lo = float(vals.min()) if not vals.empty else 0.0
    hi = float(vals.max()) if not vals.empty else 0.0
    med = float(vals.median()) if not vals.empty else 0.0
    int_like = bool(np.allclose(vals, np.round(vals))) if not vals.empty else False
    return lo, hi, med, int_like


def broad_min_for_col(col_name: str, lo: float) -> float:
    if col_name == "temperature":
        return min(-50.0, lo)
    if col_name == "floors_count":
        return 1.0
    return 0.0


def numeric_input_for(system: BuildingPredictor, col_name: str, key: str) -> float:
    lo, hi, median, int_like = numeric_stats(system, col_name)
    min_value = float(broad_min_for_col(col_name, lo))
    value = float(median)
    if col_name in {"humidity", "equipment_utilization"}:
        max_value = 100.0
        step = 1.0 if int_like else 0.1
    elif col_name == "air_quality_index":
        max_value = 500.0
        step = 1.0
    else:
        max_value = None
        span = max(abs(hi - lo), 1.0)
        if int_like:
            step = max(1.0, round(span / 100.0))
        elif span > 1000:
            step = 100.0
        elif span > 100:
            step = 10.0
        elif span > 10:
            step = 1.0
        else:
            step = 0.1
    fmt = "%.0f" if int_like else "%.4f"
    val = st.number_input(
        labelize(col_name), min_value=float(min_value), max_value=(None if max_value is None else float(max_value)),
        value=float(value), step=float(step), format=fmt, key=key,
        help=f"Workbook reference range: {lo:,.2f} to {hi:,.2f}. Values outside this range are allowed but will generate a warning.")
    st.caption(f"Reference range: {lo:,.2f} – {hi:,.2f}")
    return float(val)


def categorical_input_for(system: BuildingPredictor, col_name: str, key: str) -> str:
    options = sorted([str(x) for x in system.inputs_df[col_name].dropna().astype(str).unique().tolist()], key=lambda x: x.lower())
    if not options:
        return st.text_input(labelize(col_name), value="", key=key)
    mode_series = system.inputs_df[col_name].mode(dropna=True)
    mode = str(mode_series.iloc[0]) if not mode_series.empty else options[0]
    idx = options.index(mode) if mode in options else 0
    return st.selectbox(labelize(col_name), options=options, index=idx, key=key)


def render_field(system: BuildingPredictor, col_name: str, raw: Dict[str, Any], container) -> None:
    with container:
        if col_name in system.numeric_columns:
            raw[col_name] = numeric_input_for(system, col_name, f"field_{col_name}")
        else:
            raw[col_name] = categorical_input_for(system, col_name, f"field_{col_name}")


def add_computed_fields(raw: Dict[str, Any]) -> Dict[str, Any]:
    area = max(safe_float(raw.get("gross_floor_area_m2"), 0.0), 0.0001)
    floors = max(safe_float(raw.get("floors_count"), 1.0), 1.0)
    planned_cost = safe_float(raw.get("planned_cost"), 0.0)
    planned_duration = safe_float(raw.get("planned_duration"), 0.0)
    raw["avg_floor_plate_m2"] = area / floors
    raw["planned_unit_cost_per_m2"] = planned_cost / area
    raw["schedule_days_per_1000_m2"] = planned_duration / (area / 1000.0)
    return raw


def build_input_form(system: BuildingPredictor) -> Tuple[pd.DataFrame, bool]:
    st.markdown('<div class="section-card"><div class="section-title">New building project input</div><div class="section-sub">Enter the project information below. Derived consistency indicators are calculated automatically from the main inputs.</div></div>', unsafe_allow_html=True)
    raw: Dict[str, Any] = {"project_id": f"NEW_{datetime.now().strftime('%Y%m%d_%H%M%S')}"}
    editable_cols = [c for c in system.input_columns if c not in COMPUTED_COLS]
    with st.form("prediction_form", clear_on_submit=False):
        st.subheader("1. Project scale and planning")
        a, b = st.columns(2)
        for i, col_name in enumerate([c for c in CORE_INPUTS if c in editable_cols]):
            render_field(system, col_name, raw, a if i % 2 == 0 else b)
        st.subheader("2. Site and structural context")
        c, d = st.columns(2)
        for i, col_name in enumerate([cname for cname in SITE_INPUTS if cname in editable_cols]):
            render_field(system, col_name, raw, c if i % 2 == 0 else d)
        st.subheader("3. Resource and productivity assumptions")
        e, f = st.columns(2)
        for i, col_name in enumerate([cname for cname in RESOURCE_INPUTS if cname in editable_cols]):
            render_field(system, col_name, raw, e if i % 2 == 0 else f)
        remaining = [c for c in editable_cols if c not in set(CORE_INPUTS + SITE_INPUTS + RESOURCE_INPUTS)]
        if remaining:
            st.subheader("4. Additional inputs")
            g, h = st.columns(2)
            for i, col_name in enumerate(remaining):
                render_field(system, col_name, raw, g if i % 2 == 0 else h)
        submitted = st.form_submit_button("Run project prediction", type="primary", use_container_width=True)
    raw = add_computed_fields(raw)
    ordered = {"project_id": raw.get("project_id")}
    for col in system.input_columns:
        if col in raw:
            ordered[col] = raw[col]
        elif col in system.numeric_columns:
            _, _, med, _ = numeric_stats(system, col)
            ordered[col] = float(med)
        else:
            mode_series = system.inputs_df[col].mode(dropna=True)
            ordered[col] = str(mode_series.iloc[0]) if not mode_series.empty else ""
    raw_df = pd.DataFrame([ordered], columns=["project_id"] + system.input_columns)
    for col in system.numeric_columns:
        vals = pd.to_numeric(system.inputs_df[col], errors="coerce").dropna()
        if len(vals) and np.allclose(vals, np.round(vals)):
            raw_df[col] = pd.to_numeric(raw_df[col], errors="coerce").round().astype(int)
        else:
            raw_df[col] = pd.to_numeric(raw_df[col], errors="coerce").astype(float)
    return raw_df, submitted


def render_hero() -> None:
    col_logo, col_text = st.columns([1.2, 3.2], vertical_alignment="center")
    with col_logo:
        if os.path.exists(APP_LOGO):
            st.image(APP_LOGO, use_container_width=True)
    with col_text:
        st.markdown(
            f"""
            <div class="hero">
                <h1>Building Project Prediction System</h1>
                <p>
                A modern engineering decision-support platform for forecasting actual cost, actual duration,
                cost and schedule overrun, risk level, risk scores, and practical project recommendations.
                </p>
                <span class="version-pill">{APP_VERSION}</span>
            </div>
            """,
            unsafe_allow_html=True,
        )


def render_home_page() -> None:
    render_hero()
    st.markdown('<div class="nav-grid"><div class="nav-box"><h4>🏠 Home</h4><p>Professional landing page with project purpose, system features, and engineering context.</p></div><div class="nav-box"><h4>🧮 New Prediction</h4><p>Open the project input form and generate a complete analytical dashboard and PDF report.</p></div><div class="nav-box"><h4>ℹ️ About</h4><p>View methodology, development credits, supervision, and intended use guidance.</p></div></div>', unsafe_allow_html=True)
    btn1, btn2, btn3 = st.columns(3)
    with btn1:
        if st.button("Go to Home", use_container_width=True):
            go_to("Home")
    with btn2:
        if st.button("Start New Prediction", use_container_width=True):
            go_to("New Prediction")
            st.rerun()
    with btn3:
        if st.button("About the Project", use_container_width=True):
            go_to("About")
            st.rerun()
    st.markdown('<div class="section-card"><div class="section-title">Why this system matters</div><div class="section-sub">The system supports early-stage planning for building projects by linking structured project inputs to predictive machine-learning outputs trained on the provided workbook. It is designed for engineering interpretation, academic presentation, and decision support.</div></div>', unsafe_allow_html=True)
    c1, c2, c3, c4 = st.columns(4)
    cards = [
        ("📊", "Predictive dashboard", "Professional KPI cards, charts, explanations, and risk interpretation in one place."),
        ("🧠", "Real prediction logic", "The website uses the uploaded BuildingPredictor logic rather than a simplified demo engine."),
        ("📝", "Graphical PDF report", "Export a branded engineering report with tables, interpretations, and graphs."),
        ("🏗️", "Project management focus", "Useful for cost planning, schedule awareness, risk screening, and academic presentation."),
    ]
    for col, card in zip([c1, c2, c3, c4], cards):
        icon, title, text = card
        col.markdown(f'<div class="feature-card"><div class="feature-icon">{icon}</div><div class="feature-title">{title}</div><div class="feature-text">{text}</div></div>', unsafe_allow_html=True)
    st.markdown('<div class="section-card"><div class="section-title">Engineering dashboard flow</div><div class="section-sub">Start from the landing page, move to <b>New Prediction</b> to enter a project, review the dashboard with risk gauges and bar charts, then export the graphical PDF report for documentation or thesis demonstration.</div></div>', unsafe_allow_html=True)
    with st.expander("How to use this application", expanded=True):
        st.markdown("""
        1. Open **New Prediction** from the navigation.
        2. Enter the building project's initial data.
        3. Click **Run project prediction**.
        4. Review the KPI summary, graphs, explanation, warnings, and recommendations.
        5. Download the **graphical PDF report** for reporting, discussion, or presentation.
        6. Use the result as a decision-support output together with engineering judgment.
        """)


def render_about_page() -> None:
    st.markdown('<div class="section-card"><div class="section-title">About this project</div><div class="section-sub">An academic-professional engineering dashboard developed to present and use the uploaded building project prediction model in a more modern, presentation-ready way.</div></div>', unsafe_allow_html=True)
    left, right = st.columns([1.3, 2.2], vertical_alignment="top")
    with left:
        if os.path.exists(UNIVERSITY_LOGO):
            st.image(UNIVERSITY_LOGO, use_container_width=True)
        st.markdown('<span class="about-badge">Academic</span><span class="about-badge">Professional</span><span class="about-badge">Modern UI</span>', unsafe_allow_html=True)
    with right:
        st.markdown(f"""
        **Developed by:** {STUDENTS[0]} and {STUDENTS[1]}  
        **Supervisor:** {SUPERVISOR}  
        **University:** {UNIVERSITY}
        """)
        st.markdown("""
        This application is intended for early-stage building project analysis. It predicts actual cost,
        actual duration, cost overrun percentage, schedule overrun percentage, cost and time scenarios,
        risk level, and related risk scores. It also returns likely explanation causes, warnings,
        and input-driven flags.
        """)
    m1, m2 = st.columns(2)
    with m1:
        st.markdown('<div class="feature-card"><div class="feature-icon">⚙️</div><div class="feature-title">Methodology</div><div class="feature-text">The app loads the provided workbook, engineers additional features, trains the uploaded prediction models, and applies the same prediction logic to new submitted projects.</div></div>', unsafe_allow_html=True)
    with m2:
        st.markdown('<div class="feature-card"><div class="feature-icon">📌</div><div class="feature-title">Use guidance</div><div class="feature-text">Treat predictions as decision-support estimates. Final project decisions should also consider engineering review, site conditions, market changes, contract details, and expert judgment.</div></div>', unsafe_allow_html=True)
    st.markdown('<div class="section-card"><div class="section-title">Included deliverables</div><div class="section-sub">Interactive prediction interface, analytical charts, project explanation section, input profile table, and a green-themed graphical PDF report with university branding.</div></div>', unsafe_allow_html=True)


def kpi_card(label: str, value: str, caption: str = "") -> str:
    return f'<div class="stat-card"><div class="kpi-label">{label}</div><div class="kpi-value">{value}</div><div class="kpi-sub">{caption}</div></div>'


def make_gauge(title: str, value: float, max_value: float = 100.0, bar_color: str = GREEN) -> go.Figure:
    fig = go.Figure(go.Indicator(mode="gauge+number", value=float(value), number={"font": {"size": 34}}, title={"text": title, "font": {"size": 16}}, gauge={"axis": {"range": [0, max_value]}, "bar": {"color": bar_color}, "bgcolor": "white", "borderwidth": 1, "bordercolor": "#cbd5e1", "steps": [{"range": [0, max_value*0.33], "color": "#dcfce7"}, {"range": [max_value*0.33, max_value*0.66], "color": "#fef3c7"}, {"range": [max_value*0.66, max_value], "color": "#fee2e2"}] }))
    fig.update_layout(height=300, margin=dict(l=20, r=20, t=58, b=20), paper_bgcolor="rgba(0,0,0,0)")
    return fig


def risk_probability_chart(probs: Dict[str, float]) -> go.Figure:
    items = [(k, 100*float(v)) for k, v in sorted(probs.items(), key=lambda kv: kv[0])]
    x = [k for k, _ in items]
    y = [v for _, v in items]
    fig = go.Figure(go.Bar(x=x, y=y, text=[f"{v:.1f}%" for v in y], textposition="outside", marker_color=[GREEN, "#eab308", "#ef4444"][:len(x)]))
    fig.update_layout(title="Risk probability distribution", yaxis_title="Probability (%)", height=340, margin=dict(l=20, r=20, t=60, b=40), paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(255,255,255,0.7)", yaxis=dict(range=[0, max(100, max(y) + 10 if y else 100)]))
    return fig


def score_bar_chart(out: Dict[str, Any]) -> go.Figure:
    labels = ["Overall risk", "Cost risk", "Schedule risk"]
    values = [safe_float(out.get("risk_score")), safe_float(out.get("cost_risk_score")), safe_float(out.get("schedule_risk_score"))]
    fig = go.Figure(go.Bar(x=labels, y=values, text=[f"{v:.1f}" for v in values], textposition="outside", marker_color=[GREEN, "#2563eb", TEAL]))
    fig.update_layout(title="Risk score comparison", yaxis_title="Score (0-100)", yaxis=dict(range=[0, 105]), height=340, margin=dict(l=20, r=20, t=60, b=40), paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(255,255,255,0.7)")
    return fig


def overrun_chart(out: Dict[str, Any]) -> go.Figure:
    labels = ["Cost overrun", "Schedule overrun"]
    vals = [100*safe_float(out.get("cost_overrun_percentage")), 100*safe_float(out.get("schedule_overrun_percentage"))]
    fig = go.Figure(go.Bar(x=labels, y=vals, text=[f"{v:.2f}%" for v in vals], textposition="outside", marker_color=[GREEN, TEAL]))
    fig.update_layout(title="Overrun percentage profile", yaxis_title="Overrun (%)", height=340, margin=dict(l=20, r=20, t=60, b=40), paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(255,255,255,0.7)")
    return fig


def planned_vs_predicted_chart(raw_df: pd.DataFrame, out: Dict[str, Any]) -> go.Figure:
    planned_cost = safe_float(raw_df.iloc[0]["planned_cost"])
    predicted_cost = safe_float(out["actual_cost"])
    planned_duration = safe_float(raw_df.iloc[0]["planned_duration"])
    predicted_duration = safe_float(out["actual_duration"])
    fig = go.Figure()
    fig.add_trace(go.Bar(name="Planned cost", x=["Cost"], y=[planned_cost], text=[fmt_money(planned_cost)], textposition="outside", marker_color="#94a3b8"))
    fig.add_trace(go.Bar(name="Predicted actual cost", x=["Cost"], y=[predicted_cost], text=[fmt_money(predicted_cost)], textposition="outside", marker_color=GREEN))
    fig.add_trace(go.Bar(name="Planned duration", x=["Duration"], y=[planned_duration], text=[fmt_days(planned_duration)], textposition="outside", marker_color="#cbd5e1"))
    fig.add_trace(go.Bar(name="Predicted actual duration", x=["Duration"], y=[predicted_duration], text=[fmt_days(predicted_duration)], textposition="outside", marker_color=TEAL))
    fig.update_layout(barmode="group", title="Planned vs predicted performance", height=370, margin=dict(l=20, r=20, t=60, b=40), paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(255,255,255,0.7)", legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
    return fig


def build_recommendations(result: Dict[str, Any]) -> List[str]:
    out = result["predicted_outputs"]
    recs: List[str] = []
    risk = str(out.get("risk_level", "Medium"))
    cost_scenario = str(out.get("cost_scenario", "Most Likely"))
    time_scenario = str(out.get("time_scenario", "Most Likely"))
    if risk.lower() == "high":
        recs.append("Treat this project as a high-priority control case and establish an explicit risk register before execution.")
    elif risk.lower() == "medium":
        recs.append("Use weekly monitoring because the project shows moderate risk exposure and needs structured follow-up.")
    else:
        recs.append("Maintain standard controls but keep cost and schedule indicators under regular review.")
    if cost_scenario == "Pessimistic":
        recs.append("Prepare a cost contingency plan and monitor material prices, procurement timing, and high-value packages closely.")
    else:
        recs.append("Keep the cost baseline updated whenever scope, quantities, or market prices change.")
    if time_scenario == "Pessimistic":
        recs.append("Strengthen schedule control by checking the critical path, labor availability, and weather-sensitive work sequences.")
    else:
        recs.append("Use look-ahead planning and weekly progress checks to keep schedule deviation manageable.")
    for flag in result.get("input_driven_flags", [])[:4]:
        recs.append(flag)
    recs.append("Use the result as decision support together with engineering judgment, site review, and current market information.")
    return list(dict.fromkeys(recs))[:8]


def input_profile_table(raw_df: pd.DataFrame) -> pd.DataFrame:
    row = raw_df.iloc[0].to_dict()
    selected = CORE_INPUTS + SITE_INPUTS + RESOURCE_INPUTS + ["avg_floor_plate_m2", "planned_unit_cost_per_m2", "schedule_days_per_1000_m2"]
    rows = []
    for c in selected:
        if c in row:
            val = row[c]
            if isinstance(val, (int, float, np.number)):
                if c == "planned_cost":
                    val = fmt_money(float(val))
                elif c == "planned_duration":
                    val = fmt_days(float(val))
                else:
                    val = f"{float(val):,.2f}"
            rows.append({"Input": labelize(c), "Value": val})
    return pd.DataFrame(rows)


def result_table(result: Dict[str, Any]) -> pd.DataFrame:
    out = result["predicted_outputs"]
    return pd.DataFrame([
        {"Output": "Predicted actual cost", "Value": fmt_money(out["actual_cost"])},
        {"Output": "Predicted actual duration", "Value": fmt_days(out["actual_duration"])},
        {"Output": "Cost overrun", "Value": fmt_money(out["cost_overrun"])},
        {"Output": "Schedule deviation", "Value": fmt_days(out["schedule_deviation"])},
        {"Output": "Cost overrun percentage", "Value": fmt_pct(out["cost_overrun_percentage"])},
        {"Output": "Schedule overrun percentage", "Value": fmt_pct(out["schedule_overrun_percentage"])},
        {"Output": "Cost scenario", "Value": out["cost_scenario"]},
        {"Output": "Time scenario", "Value": out["time_scenario"]},
        {"Output": "Risk level", "Value": out["risk_level"]},
        {"Output": "Risk score", "Value": f"{safe_float(out['risk_score']):.2f}/100"},
        {"Output": "Cost risk score", "Value": f"{safe_float(out['cost_risk_score']):.2f}/100"},
        {"Output": "Schedule risk score", "Value": f"{safe_float(out['schedule_risk_score']):.2f}/100"},
    ])


def _fig_to_png_bytes(fig) -> bytes:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=180, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def create_pdf_chart_images(raw_df: pd.DataFrame, result: Dict[str, Any]) -> List[bytes]:
    out = result["predicted_outputs"]
    charts: List[bytes] = []
    # Risk probabilities
    probs = result.get("risk_probabilities", {})
    fig1 = plt.figure(figsize=(5.8, 3.2))
    ax1 = fig1.add_subplot(111)
    labels = list(probs.keys()) if probs else ["Low", "Medium", "High"]
    values = [100 * float(probs[k]) for k in labels] if probs else [0, 0, 0]
    colors_bar = [GREEN if l.lower()=="low" else "#eab308" if l.lower()=="medium" else "#ef4444" for l in labels]
    ax1.bar(labels, values, color=colors_bar)
    ax1.set_title("Risk probability distribution", color=DARK, fontsize=12, fontweight="bold")
    ax1.set_ylabel("Probability (%)")
    ax1.set_ylim(0, max(100, (max(values) + 10) if values else 100))
    for i, v in enumerate(values):
        ax1.text(i, v + 1, f"{v:.1f}%", ha="center", fontsize=9)
    ax1.grid(axis="y", alpha=0.2)
    charts.append(_fig_to_png_bytes(fig1))
    # Score chart
    fig2 = plt.figure(figsize=(5.8, 3.2))
    ax2 = fig2.add_subplot(111)
    score_labels = ["Overall", "Cost", "Schedule"]
    score_vals = [safe_float(out.get("risk_score")), safe_float(out.get("cost_risk_score")), safe_float(out.get("schedule_risk_score"))]
    bars = ax2.bar(score_labels, score_vals, color=[GREEN, "#2563eb", TEAL])
    ax2.set_title("Risk score comparison", color=DARK, fontsize=12, fontweight="bold")
    ax2.set_ylabel("Score (0-100)")
    ax2.set_ylim(0, 105)
    for bar, v in zip(bars, score_vals):
        ax2.text(bar.get_x()+bar.get_width()/2, v+1, f"{v:.1f}", ha="center", fontsize=9)
    ax2.grid(axis="y", alpha=0.2)
    charts.append(_fig_to_png_bytes(fig2))
    # Planned vs predicted cost & duration
    fig3 = plt.figure(figsize=(5.8, 3.2))
    ax3 = fig3.add_subplot(111)
    cats = ["Cost", "Duration"]
    planned = [safe_float(raw_df.iloc[0]["planned_cost"]), safe_float(raw_df.iloc[0]["planned_duration"])]
    predicted = [safe_float(out["actual_cost"]), safe_float(out["actual_duration"])]
    x = np.arange(len(cats))
    width = 0.35
    b1 = ax3.bar(x - width/2, planned, width, label="Planned", color="#94a3b8")
    b2 = ax3.bar(x + width/2, predicted, width, label="Predicted", color=GREEN)
    ax3.set_xticks(x)
    ax3.set_xticklabels(cats)
    ax3.set_title("Planned vs predicted performance", color=DARK, fontsize=12, fontweight="bold")
    ax3.legend(frameon=False)
    ax3.grid(axis="y", alpha=0.2)
    charts.append(_fig_to_png_bytes(fig3))
    # Overruns
    fig4 = plt.figure(figsize=(5.8, 3.2))
    ax4 = fig4.add_subplot(111)
    olabels = ["Cost overrun", "Schedule overrun"]
    ovals = [100*safe_float(out.get("cost_overrun_percentage")), 100*safe_float(out.get("schedule_overrun_percentage"))]
    bars4 = ax4.bar(olabels, ovals, color=[GREEN, TEAL])
    ax4.set_title("Overrun percentage profile", color=DARK, fontsize=12, fontweight="bold")
    ax4.set_ylabel("Overrun (%)")
    for bar, v in zip(bars4, ovals):
        ax4.text(bar.get_x()+bar.get_width()/2, v+0.2, f"{v:.2f}%", ha="center", fontsize=9)
    ax4.grid(axis="y", alpha=0.2)
    charts.append(_fig_to_png_bytes(fig4))
    return charts


def generate_pdf(raw_df: pd.DataFrame, result: Dict[str, Any], recommendations: List[str]) -> bytes:
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=36, leftMargin=36, topMargin=30, bottomMargin=30)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="SmallNote", fontSize=8.5, leading=11, textColor=colors.HexColor(MUTED)))
    styles.add(ParagraphStyle(name="GreenTitle", parent=styles["Title"], textColor=colors.HexColor(GREEN), fontSize=20, leading=24))
    styles.add(ParagraphStyle(name="GreenHeader", parent=styles["Heading2"], textColor=colors.HexColor(GREEN), fontSize=13, leading=16))
    styles.add(ParagraphStyle(name="BodySmall", parent=styles["BodyText"], fontSize=9.3, leading=12.8, textColor=colors.HexColor(DARK)))
    story = []
    if os.path.exists(UNIVERSITY_LOGO):
        try:
            story.append(Image(UNIVERSITY_LOGO, width=3.7*inch, height=2.07*inch, kind="proportional"))
            story.append(Spacer(1, 6))
        except Exception:
            pass
    story.append(Paragraph("Building Project Prediction Report", styles["GreenTitle"]))
    story.append(Paragraph("A Data-Driven Integrated Risk Intelligence Framework for Predictive and Sustainable Construction Project Management", styles["SmallNote"]))
    story.append(Spacer(1, 8))
    story.append(Paragraph(f"<b>Developed by:</b> {', '.join(STUDENTS)}", styles["BodySmall"]))
    story.append(Paragraph(f"<b>Supervisor:</b> {SUPERVISOR}", styles["BodySmall"]))
    story.append(Paragraph(f"<b>University:</b> {UNIVERSITY}", styles["BodySmall"]))
    story.append(Paragraph(f"<b>Generated:</b> {datetime.now().strftime('%Y-%m-%d %H:%M')}", styles["BodySmall"]))
    story.append(Spacer(1, 10))
    out = result["predicted_outputs"]
    summary_data = [["Indicator", "Prediction"], ["Actual cost", fmt_money(out["actual_cost"])], ["Actual duration", fmt_days(out["actual_duration"])], ["Cost overrun percentage", fmt_pct(out["cost_overrun_percentage"])], ["Schedule overrun percentage", fmt_pct(out["schedule_overrun_percentage"])], ["Cost scenario", str(out["cost_scenario"])], ["Time scenario", str(out["time_scenario"])], ["Risk level", str(out["risk_level"])], ["Risk score", f"{safe_float(out['risk_score']):.2f}/100"], ["Cost risk score", f"{safe_float(out['cost_risk_score']):.2f}/100"], ["Schedule risk score", f"{safe_float(out['schedule_risk_score']):.2f}/100"]]
    story.append(Paragraph("1. Executive prediction summary", styles["GreenHeader"]))
    t = Table(summary_data, colWidths=[2.45*inch, 3.65*inch])
    t.setStyle(TableStyle([("BACKGROUND", (0,0), (-1,0), colors.HexColor(GREEN)), ("TEXTCOLOR", (0,0), (-1,0), colors.white), ("GRID", (0,0), (-1,-1), 0.25, colors.HexColor("#cbd5e1")), ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"), ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#f7fbf7")]), ("FONTSIZE", (0,0), (-1,-1), 9)]))
    story.append(t)
    story.append(Spacer(1, 12))
    story.append(Paragraph("2. Likely explanation", styles["GreenHeader"]))
    story.append(Paragraph(f"<b>Cost primary cause:</b> {result.get('cost_primary_cause', '')}", styles["BodySmall"]))
    story.append(Paragraph(f"<b>Cost secondary cause:</b> {result.get('cost_secondary_cause', '')}", styles["BodySmall"]))
    story.append(Paragraph(f"<b>Schedule primary cause:</b> {result.get('schedule_primary_cause', '')}", styles["BodySmall"]))
    story.append(Paragraph(f"<b>Schedule secondary cause:</b> {result.get('schedule_secondary_cause', '')}", styles["BodySmall"]))
    story.append(Paragraph(f"<b>Summary:</b> {result.get('result_reason_summary', '')}", styles["BodySmall"]))
    story.append(Spacer(1, 12))
    story.append(Paragraph("3. Graphical dashboard", styles["GreenHeader"]))
    chart_imgs = create_pdf_chart_images(raw_df, result)
    for idx in range(0, len(chart_imgs), 2):
        row = []
        for img_bytes in chart_imgs[idx: idx+2]:
            row.append(Image(io.BytesIO(img_bytes), width=3.0*inch, height=1.75*inch))
        if len(row) == 1:
            row.append(Spacer(1, 1.75*inch))
        grid = Table([row], colWidths=[3.1*inch, 3.1*inch])
        grid.setStyle(TableStyle([("VALIGN", (0,0), (-1,-1), "TOP")]))
        story.append(grid)
        story.append(Spacer(1, 8))
    story.append(Paragraph("4. Input warnings and flags", styles["GreenHeader"]))
    warnings = result.get("input_warnings", [])
    if warnings:
        for item in warnings:
            story.append(Paragraph(f"• {item}", styles["BodySmall"]))
    else:
        story.append(Paragraph("No input warning was generated for this submitted profile.", styles["BodySmall"]))
    for item in result.get("input_driven_flags", []):
        story.append(Paragraph(f"• {item}", styles["BodySmall"]))
    story.append(Spacer(1, 10))
    story.append(Paragraph("5. Project management recommendations", styles["GreenHeader"]))
    for item in recommendations:
        story.append(Paragraph(f"• {item}", styles["BodySmall"]))
    story.append(PageBreak())
    story.append(Paragraph("Appendix A. Submitted project input profile", styles["GreenHeader"]))
    ip = input_profile_table(raw_df)
    rows = [["Input", "Value"]] + ip.astype(str).values.tolist()
    tab = Table(rows, colWidths=[2.75*inch, 3.35*inch])
    tab.setStyle(TableStyle([("BACKGROUND", (0,0), (-1,0), colors.HexColor(DARK)), ("TEXTCOLOR", (0,0), (-1,0), colors.white), ("GRID", (0,0), (-1,-1), 0.25, colors.HexColor("#cbd5e1")), ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#f7fbf7")]), ("FONTSIZE", (0,0), (-1,-1), 8.5), ("VALIGN", (0,0), (-1,-1), "TOP")]))
    story.append(tab)
    story.append(Spacer(1, 10))
    story.append(Paragraph("Methodological note", styles["GreenHeader"]))
    story.append(Paragraph("This report is based on the uploaded BuildingPredictor logic and workbook. The prediction should be interpreted as a decision-support estimate rather than a final contractual or engineering value. Final decisions should consider updated market conditions, site investigation, contract requirements, and engineering judgment.", styles["BodySmall"]))
    doc.build(story)
    return buffer.getvalue()


def render_prediction_results(raw_df: pd.DataFrame, result: Dict[str, Any]) -> None:
    out = result["predicted_outputs"]
    recommendations = build_recommendations(result)
    st.markdown('<div class="section-card"><div class="section-title">Prediction results</div><div class="section-sub">Review the executive summary below, then open the dashboard and PDF report tabs for deeper analysis.</div></div>', unsafe_allow_html=True)
    a, b, c, d = st.columns(4)
    a.markdown(kpi_card("Predicted actual cost", fmt_money(out["actual_cost"]), f"Overrun: {fmt_money(out['cost_overrun'])}"), unsafe_allow_html=True)
    b.markdown(kpi_card("Predicted duration", fmt_days(out["actual_duration"]), f"Deviation: {fmt_days(out['schedule_deviation'])}"), unsafe_allow_html=True)
    c.markdown(f'<div class="stat-card"><div class="kpi-label">Risk level</div><div class="kpi-value" style="color:{risk_color(out["risk_level"])}">{out["risk_level"]}</div><div class="kpi-sub">Risk score: {safe_float(out["risk_score"]):.2f}/100</div></div>', unsafe_allow_html=True)
    d.markdown(kpi_card("Scenarios", f"{out['cost_scenario']} / {out['time_scenario']}", "Cost scenario / Time scenario"), unsafe_allow_html=True)
    tabs = st.tabs(["Dashboard", "Interpretation", "Input profile", "Graphical PDF report"])
    with tabs[0]:
        g1, g2 = st.columns([1,1])
        g1.plotly_chart(make_gauge("Overall risk score", safe_float(out.get("risk_score")), bar_color=GREEN), use_container_width=True)
        g2.plotly_chart(risk_probability_chart(result.get("risk_probabilities", {})), use_container_width=True)
        g3, g4 = st.columns([1,1])
        g3.plotly_chart(planned_vs_predicted_chart(raw_df, out), use_container_width=True)
        g4.plotly_chart(score_bar_chart(out), use_container_width=True)
        st.plotly_chart(overrun_chart(out), use_container_width=True)
    with tabs[1]:
        st.markdown('<div class="section-card"><div class="section-title">Prediction interpretation</div><div class="section-sub">Explanation causes, result summary, and practical recommendations based on the uploaded model output.</div></div>', unsafe_allow_html=True)
        st.markdown(f'<div class="green-callout"><b>Summary:</b> {result.get("result_reason_summary", "")}</div>', unsafe_allow_html=True)
        e1, e2 = st.columns(2)
        with e1:
            st.subheader("Cost explanation")
            st.write(f"**Primary cause:** {result.get('cost_primary_cause', '')}")
            st.write(f"**Secondary cause:** {result.get('cost_secondary_cause', '')}")
        with e2:
            st.subheader("Schedule explanation")
            st.write(f"**Primary cause:** {result.get('schedule_primary_cause', '')}")
            st.write(f"**Secondary cause:** {result.get('schedule_secondary_cause', '')}")
        warnings = result.get("input_warnings", [])
        if warnings:
            st.subheader("Input warnings")
            for item in warnings:
                st.markdown(f'<div class="warn-box">{item}</div>', unsafe_allow_html=True)
        st.subheader("Project management recommendations")
        for rec in recommendations:
            st.markdown(f'<div class="green-callout">{rec}</div>', unsafe_allow_html=True)
    with tabs[2]:
        st.subheader("Submitted project profile")
        st.dataframe(input_profile_table(raw_df), use_container_width=True, hide_index=True)
        st.subheader("Output table")
        st.dataframe(result_table(result), use_container_width=True, hide_index=True)
    with tabs[3]:
        pdf_bytes = generate_pdf(raw_df, result, recommendations)
        st.success("Graphical PDF report generated successfully.")
        st.download_button("Download graphical PDF report", data=pdf_bytes, file_name=f"building_prediction_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf", mime="application/pdf", use_container_width=True)
        st.info("The PDF includes the university logo, green-themed titles, executive summary, explanation, recommendations, and embedded graphs.")


def render_prediction_page(system: BuildingPredictor) -> None:
    st.markdown('<div class="section-card"><div class="section-title">Engineering prediction workspace</div><div class="section-sub">Use this page to enter a new project and generate a professional engineering dashboard.</div></div>', unsafe_allow_html=True)
    raw_df, submitted = build_input_form(system)
    if submitted:
        with st.spinner("Running prediction using the uploaded BuildingPredictor logic..."):
            result = system.predict(raw_df)
        st.session_state.raw_df = raw_df
        st.session_state.prediction_result = result
    if st.session_state.prediction_result is None:
        st.info("Complete the form and click **Run project prediction** to generate the dashboard and graphical PDF report.")
        return
    render_prediction_results(st.session_state.raw_df, st.session_state.prediction_result)


def main() -> None:
    inject_css()
    init_state()
    with st.spinner("Loading prediction engine and workbook..."):
        try:
            system = load_system()
        except Exception:
            st.error("The prediction system could not be loaded. Make sure app.py, the predictor file, the workbook, and the images are all uploaded together.")
            with st.expander("Technical error details"):
                st.code(traceback.format_exc())
            return
    render_sidebar(system)
    if st.session_state.page == "Home":
        render_home_page()
    elif st.session_state.page == "About":
        render_about_page()
    else:
        try:
            render_prediction_page(system)
        except Exception:
            st.error("Prediction failed for the submitted input. Please check the values and try again.")
            with st.expander("Technical error details"):
                st.code(traceback.format_exc())


if __name__ == "__main__":
    main()
