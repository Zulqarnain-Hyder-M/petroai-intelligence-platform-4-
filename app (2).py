"""
PetroAI Intelligence Platform
-----------------------------
Petroleum production surveillance, well performance analytics, water cut
analysis, intelligent alerts, performance scoring and automated reporting.

Run with:  streamlit run app.py
"""

import io
from datetime import datetime
from html import escape
from xml.sax.saxutils import escape as xml_escape

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.platypus import (
        Paragraph,
        SimpleDocTemplate,
        Spacer,
        Table,
        TableStyle,
    )

    REPORTLAB_AVAILABLE = True
except ImportError:  # pragma: no cover
    REPORTLAB_AVAILABLE = False


# =========================================================
# 1. PAGE CONFIGURATION, THEME AND STYLING
# =========================================================
st.set_page_config(
    page_title="PetroAI Intelligence Platform",
    page_icon="🛢️",
    layout="wide",
    initial_sidebar_state="expanded",
)


def _parse_version(version: str) -> tuple:
    parts = []
    for piece in version.split(".")[:2]:
        digits = "".join(ch for ch in piece if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    return tuple(parts)


# Newer Streamlit uses width="stretch"; older uses use_container_width=True
if _parse_version(st.__version__) >= (1, 50):
    STRETCH = {"width": "stretch"}
else:
    STRETCH = {"use_container_width": True}

C_GOOD = "#22c55e"
C_WARN = "#f59e0b"
C_BAD = "#ef4444"
C_BLUE = "#00b4d8"
C_TEAL = "#14b8a6"
C_PURPLE = "#8b5cf6"
C_GREY = "#94a3b8"

PERF_COLORS = {"Good": C_GOOD, "Moderate": C_WARN, "Needs Review": C_BAD}
WC_COLORS = {"Low": C_GOOD, "High": C_WARN, "Critical": C_BAD}
ALERT_COLORS = {"Normal": C_GOOD, "Warning": C_WARN, "Critical": C_BAD}
ALERT_EMOJI = {"Critical": "🔴 Critical", "Warning": "🟡 Warning", "Normal": "🟢 Normal"}
SEVERITY_ORDER = {"Critical": 0, "Warning": 1, "Normal": 2}

OIL_UNIT = "STB/day"
GAS_UNIT = "MMSCF/day"

st.markdown(
    """
<style>
:root {
  color-scheme: dark;
  --petro-bg: #0b1220;
  --petro-panel: #111c2e;
  --petro-panel-2: #17263b;
  --petro-line: rgba(148, 163, 184, .18);
  --petro-cyan: #00b4d8;
  --petro-teal: #14b8a6;
}
html, body, [data-testid="stAppViewContainer"] {
  background: #0b1220;
}
[data-testid="stHeader"] {
  background: rgba(11, 18, 32, .88);
}
.block-container {
  padding-top: 1.45rem;
  padding-bottom: 3.2rem;
  max-width: 1500px;
}
footer { visibility: hidden; }
[data-testid="stSidebar"] {
  background: linear-gradient(180deg, #0d1728 0%, #101d31 100%);
  border-right: 1px solid var(--petro-line);
}
[data-testid="stSidebar"] > div:first-child { padding-top: 1.35rem; }
[data-testid="stSidebar"] .brand {
  font-size: 1.48rem;
  font-weight: 850;
  letter-spacing: -.045em;
  color: #f8fafc;
}
[data-testid="stSidebar"] [data-testid="stFileUploader"] {
  background: rgba(23, 38, 59, .55);
  border: 1px dashed rgba(0, 180, 216, .42);
  border-radius: 13px;
  padding: .55rem;
}
.hero {
  background:
    radial-gradient(circle at 88% 10%, rgba(20,184,166,.22), transparent 27%),
    linear-gradient(118deg, #0b1729 0%, #122b48 58%, #0b5366 100%);
  border: 1px solid rgba(0,180,216,.22);
  border-radius: 20px;
  padding: 27px 31px;
  color: #f8fafc;
  margin-bottom: 20px;
  box-shadow: 0 16px 38px rgba(0,0,0,.20);
}
.hero-title {
  font-size: clamp(1.55rem, 2.8vw, 2.15rem);
  font-weight: 850;
  letter-spacing: -.055em;
  line-height: 1.2;
}
.hero-sub { color: #c4d3e3; font-size: .96rem; margin-top: 7px; }
.pill {
  display: inline-block;
  background: rgba(8, 18, 32, .42);
  border: 1px solid rgba(203, 213, 225, .22);
  border-radius: 999px;
  padding: 5px 12px;
  font-size: .78rem;
  color: #e2e8f0;
  margin: 13px 7px 0 0;
}
.kpi {
  background: linear-gradient(145deg, rgba(23,38,59,.96), rgba(17,28,46,.96));
  border: 1px solid var(--petro-line);
  border-left: 4px solid var(--accent);
  border-radius: 15px;
  padding: 17px 18px;
  transition: transform .16s ease, border-color .16s ease, box-shadow .16s ease;
  height: 100%;
  min-height: 112px;
  box-shadow: 0 8px 22px rgba(0,0,0,.10);
}
.kpi:hover {
  transform: translateY(-2px);
  border-color: color-mix(in srgb, var(--accent) 48%, transparent);
  box-shadow: 0 12px 26px rgba(0,0,0,.20);
}
.kpi-label {
  color: #a9bbcf;
  font-size: .75rem;
  text-transform: uppercase;
  letter-spacing: .075em;
  font-weight: 700;
}
.kpi-value {
  color: #f8fafc;
  font-size: clamp(1.35rem, 2vw, 1.8rem);
  font-weight: 850;
  margin-top: 7px;
  line-height: 1.12;
  overflow-wrap: anywhere;
}
.kpi-unit { color: #a9bbcf; font-size: .78rem; font-weight: 550; margin-left: 6px; }
.kpi-sub { color: #91a4ba; font-size: .78rem; margin-top: 6px; }
.callout {
  background: linear-gradient(135deg, rgba(23,38,59,.88), rgba(17,28,46,.92));
  border: 1px solid var(--petro-line);
  border-left: 4px solid var(--accent);
  border-radius: 13px;
  padding: 14px 17px;
  margin-bottom: 12px;
}
.callout-title { color: #f1f5f9; font-weight: 750; margin-bottom: 5px; }
.callout-body { color: #c3d0df; font-size: .91rem; line-height: 1.55; }
.badge {
  display: inline-block;
  padding: 3px 10px;
  border-radius: 999px;
  color: #fff;
  font-weight: 750;
  font-size: .75rem;
  letter-spacing: .025em;
}
.section-title {
  color: #e8f0f8;
  font-size: 1.2rem;
  font-weight: 780;
  letter-spacing: -.025em;
  margin: 27px 0 3px;
}
.section-sub { color: #91a4ba; font-size: .86rem; margin-bottom: 12px; }
.stTabs [data-baseweb="tab-list"] {
  gap: 5px;
  border-bottom: 1px solid var(--petro-line);
}
.stTabs [data-baseweb="tab"] {
  background: rgba(23,38,59,.52);
  border: 1px solid transparent;
  border-radius: 10px 10px 0 0;
  padding: 10px 14px;
  font-weight: 650;
}
.stTabs [aria-selected="true"] {
  background: rgba(0,180,216,.12) !important;
  border-color: rgba(0,180,216,.28) !important;
}
div[data-testid="stDataFrame"], div[data-testid="stTable"] {
  border: 1px solid var(--petro-line);
  border-radius: 12px;
  overflow: hidden;
}
div[data-testid="stMetric"] {
  background: rgba(23,38,59,.55);
  border: 1px solid var(--petro-line);
  border-radius: 12px;
  padding: 12px 14px;
}
.stButton > button, .stDownloadButton > button {
  border-radius: 10px;
  border: 1px solid rgba(0,180,216,.35);
  font-weight: 700;
  transition: all .15s ease;
}
.stButton > button:hover, .stDownloadButton > button:hover {
  border-color: #00b4d8;
  transform: translateY(-1px);
}
div[data-testid="stAlert"] { border-radius: 12px; }
hr { border-color: var(--petro-line); }
@media (max-width: 760px) {
  .block-container { padding: 1rem 1rem 2rem; }
  .hero { padding: 21px 19px; border-radius: 15px; }
  .pill { margin-top: 8px; }
  .kpi { min-height: 100px; padding: 14px; }
}
@media (prefers-reduced-motion: reduce) {
  *, *::before, *::after { transition-duration: .01ms !important; animation-duration: .01ms !important; }
}
</style>
""",
    unsafe_allow_html=True,
)


def kpi_card(label, value, unit="", icon="", accent=C_BLUE, sub=""):
    return (
        f'<div class="kpi" style="--accent:{accent}">'
        f'<div class="kpi-label">{icon} {escape(str(label))}</div>'
        f'<div class="kpi-value">{value}<span class="kpi-unit">{escape(str(unit))}</span></div>'
        f'<div class="kpi-sub">{sub}</div></div>'
    )


def callout(title, body, accent=C_BLUE, icon=""):
    return (
        f'<div class="callout" style="--accent:{accent}">'
        f'<div class="callout-title">{icon} {title}</div>'
        f'<div class="callout-body">{body}</div></div>'
    )


def badge(text, color):
    return f'<span class="badge" style="background:{color}">{escape(str(text))}</span>'


def section(title, subtitle=""):
    st.markdown(f'<div class="section-title">{title}</div>', unsafe_allow_html=True)
    if subtitle:
        st.markdown(f'<div class="section-sub">{subtitle}</div>', unsafe_allow_html=True)


def kpi_row(cards):
    columns = st.columns(len(cards))
    for column, card in zip(columns, cards):
        column.markdown(card, unsafe_allow_html=True)


def style_fig(fig, height=380, legend=True):
    fig.update_layout(
        height=height,
        margin=dict(l=10, r=10, t=30, b=10),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        showlegend=legend,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, title=None),
        title=None,
    )
    fig.update_xaxes(showgrid=False)
    fig.update_yaxes(gridcolor="rgba(128,128,128,0.2)")
    return fig


def show_fig(fig, key):
    st.plotly_chart(fig, key=key, **STRETCH)


def gauge(value, title, height=250):
    color = C_GOOD if value >= 80 else C_WARN if value >= 60 else C_BAD
    fig = go.Figure(
        go.Indicator(
            mode="gauge+number",
            value=float(value),
            number={"suffix": "/100", "valueformat": ".1f"},
            title={"text": title},
            gauge={
                "axis": {"range": [0, 100]},
                "bar": {"color": color},
                "steps": [
                    {"range": [0, 60], "color": "rgba(239,68,68,0.22)"},
                    {"range": [60, 80], "color": "rgba(245,158,11,0.22)"},
                    {"range": [80, 100], "color": "rgba(16,185,129,0.22)"},
                ],
            },
        )
    )
    fig.update_layout(
        height=height,
        margin=dict(l=20, r=20, t=50, b=10),
        paper_bgcolor="rgba(0,0,0,0)",
    )
    return fig


# =========================================================
# 2. DATA PREPARATION
# =========================================================
SAMPLE_DATA = pd.DataFrame(
    {
        "Well Name": ["Well A", "Well B", "Well C", "Well D", "Well E"],
        "Oil Production": [500, 700, 450, 600, 350],
        "Gas Production": [2.5, 3.2, 1.8, 2.8, 1.5],
        "Water Production": [50, 80, 30, 65, 25],
    }
)

REQUIRED_COLUMNS = ["Well Name", "Oil Production", "Gas Production", "Water Production"]

COLUMN_ALIASES = {
    "well": "Well Name",
    "well name": "Well Name",
    "wellname": "Well Name",
    "oil": "Oil Production",
    "oil production": "Oil Production",
    "oil production (stb/day)": "Oil Production",
    "gas": "Gas Production",
    "gas production": "Gas Production",
    "gas production (mmscf/day)": "Gas Production",
    "water": "Water Production",
    "water production": "Water Production",
    "water production (stb/day)": "Water Production",
}


def prepare_production_data(raw_data: pd.DataFrame) -> pd.DataFrame:
    """Normalise column names, validate values and calculate water cut."""
    data = raw_data.copy()
    data.columns = [str(c).strip() for c in data.columns]
    data = data.rename(
        columns={c: COLUMN_ALIASES[c.lower()] for c in data.columns if c.lower() in COLUMN_ALIASES}
    )

    missing = [c for c in REQUIRED_COLUMNS if c not in data.columns]
    if missing:
        raise ValueError("Missing required column(s): " + ", ".join(missing))

    data = data[REQUIRED_COLUMNS].copy()
    if data.empty:
        raise ValueError("The CSV file does not contain any production records.")

    data["Well Name"] = data["Well Name"].astype(str).str.strip()
    if (data["Well Name"] == "").any() or (data["Well Name"].str.lower() == "nan").any():
        raise ValueError("The Well Name column contains blank values.")

    numeric = ["Oil Production", "Gas Production", "Water Production"]
    for column in numeric:
        data[column] = pd.to_numeric(data[column], errors="coerce")
    if data[numeric].isna().any().any():
        raise ValueError("Oil, Gas and Water Production must be numeric with no blanks.")
    if (data[numeric] < 0).any().any():
        raise ValueError("Production values cannot be negative.")

    liquid = data["Oil Production"] + data["Water Production"]
    data["Water Cut (%)"] = np.where(
        liquid > 0, data["Water Production"] / liquid.where(liquid > 0, 1) * 100, 0.0
    )
    return data.reset_index(drop=True)


def classify_well_performance(oil_rate: float, average_oil: float) -> str:
    if average_oil <= 0:
        return "Needs Review"
    if oil_rate >= average_oil:
        return "Good"
    if oil_rate >= average_oil * 0.75:
        return "Moderate"
    return "Needs Review"


def classify_water_cut(water_cut: float, high: float, critical: float) -> str:
    if water_cut > critical:
        return "Critical"
    if water_cut > high:
        return "High"
    return "Low"


def score_category(score: float) -> str:
    if score >= 80:
        return "Good"
    if score >= 60:
        return "Moderate"
    return "Needs Review"


def auto_thresholds(data: pd.DataFrame) -> dict:
    """Data-driven thresholds derived from the uploaded field statistics."""
    wc = data["Water Cut (%)"]
    mean_wc = float(wc.mean())
    spread = max(float(wc.std(ddof=0)), 0.10 * mean_wc, 1.0)
    high = min(mean_wc + 0.5 * spread, 100.0)
    critical = min(mean_wc + 1.0 * spread, 100.0)
    if critical <= high:
        critical = min(high + 1.0, 100.0)
    low_oil = 0.75 * float(data["Oil Production"].mean())
    return {"high": round(high, 2), "critical": round(critical, 2), "low_oil": round(low_oil, 2)}


# =========================================================
# 3. ALERT ENGINE
# =========================================================
def build_alerts(
    data: pd.DataFrame,
    critical_wc: float,
    high_wc: float,
    low_oil: float,
) -> pd.DataFrame:
    """
    Alert logic (priority order)
      Critical : water cut > critical limit, OR (water cut > high limit AND low oil)
      Warning  : water cut > high limit, OR oil rate < low-oil limit
      Normal   : otherwise
    """
    alerts = data.copy()
    avg_oil = float(data["Oil Production"].mean())
    avg_wc = float(data["Water Cut (%)"].mean())

    status_l, msg_l, rec_l, trig_l = [], [], [], []

    for _, w in alerts.iterrows():
        name = str(w["Well Name"])
        wc = float(w["Water Cut (%)"])
        oil = float(w["Oil Production"])
        wc_crit = wc > critical_wc
        wc_high = wc > high_wc
        oil_low = oil < low_oil

        if wc_crit or (wc_high and oil_low):
            status = "Critical"
        elif wc_high or oil_low:
            status = "Warning"
        else:
            status = "Normal"

        triggers = []
        facts = []
        recs = []

        if wc_crit:
            triggers.append("Water Cut")
            facts.append(
                f"water cut of {wc:.2f}% is {wc - critical_wc:.2f} points above the critical limit "
                f"({critical_wc:.1f}%) and {wc - avg_wc:+.2f} points versus the field average ({avg_wc:.2f}%)"
            )
            recs.append(
                "Prioritise a water-source diagnosis (e.g. breakthrough, coning or channelling indicators), "
                "validate the latest well test, and evaluate water-control options"
            )
        elif wc_high:
            triggers.append("Water Cut")
            facts.append(
                f"water cut of {wc:.2f}% exceeds the high-water-cut limit ({high_wc:.1f}%) "
                f"by {wc - high_wc:.2f} points"
            )
            recs.append(
                "Trend the water cut over recent tests, confirm measurement quality and "
                "watch for an accelerating rise"
            )

        if oil_low:
            triggers.append("Low Oil")
            gap = (low_oil - oil) / low_oil * 100 if low_oil > 0 else 0
            facts.append(
                f"oil rate of {oil:,.0f} {OIL_UNIT} is {gap:.1f}% below the alert level "
                f"({low_oil:,.0f} {OIL_UNIT})"
            )
            recs.append(
                "Check choke / artificial-lift performance, look for wellbore restrictions or declining "
                "reservoir support, and screen the well for optimisation or stimulation"
            )

        if status == "Normal":
            msg = (
                f"{name} is operating within all alert thresholds "
                f"(oil {oil:,.0f} {OIL_UNIT}, water cut {wc:.2f}%)."
            )
            recs.append("Continue routine surveillance and keep monitoring production trends")
            triggers.append("None")
        else:
            msg = f"{name}: " + "; ".join(facts) + "."

        if status == "Critical" and wc_high and oil_low and not wc_crit:
            msg += " Elevated water cut combined with low oil rate escalates this well to Critical."

        status_l.append(status)
        msg_l.append(msg)
        rec_l.append(". ".join(recs) + ".")
        trig_l.append(", ".join(triggers))

    alerts["Alert Status"] = status_l
    alerts["Alert Severity"] = status_l
    alerts["Alert Trigger"] = trig_l
    alerts["Alert Message"] = msg_l
    alerts["Engineering Recommendation"] = rec_l
    alerts["Severity Rank"] = alerts["Alert Status"].map(SEVERITY_ORDER)
    return alerts


# =========================================================
# 4. INSIGHT GENERATION
# =========================================================
def generate_insights(data, ranked, alerts_df, thresholds) -> list:
    n = len(data)
    total_oil = data["Oil Production"].sum()
    total_water = data["Water Production"].sum()
    avg_oil = data["Oil Production"].mean()
    top = ranked.iloc[0]
    low = ranked.iloc[-1]
    items = []

    share = top["Oil Production"] / total_oil * 100 if total_oil > 0 else 0
    items.append(
        (
            "🏆",
            "Top contributor",
            f"<b>{escape(top['Well Name'])}</b> delivers {share:.1f}% of field oil "
            f"({top['Oil Production']:,.0f} {OIL_UNIT}).",
            C_GOOD,
        )
    )
    if n >= 3 and total_oil > 0:
        top3 = ranked.head(3)["Oil Production"].sum() / total_oil * 100
        items.append(
            (
                "🎯",
                "Production concentration",
                f"The top 3 wells account for {top3:.1f}% of total oil production.",
                C_BLUE,
            )
        )
    above = int((data["Oil Production"] >= avg_oil).sum())
    items.append(
        (
            "⚖️",
            "Versus field average",
            f"{above} of {n} wells produce at or above the field average of {avg_oil:,.1f} {OIL_UNIT}; "
            f"{n - above} are below it.",
            C_PURPLE,
        )
    )
    if low["Oil Production"] > 0 and n > 1:
        items.append(
            (
                "📏",
                "Production spread",
                f"The best well produces {top['Oil Production'] / low['Oil Production']:.2f}× the oil of "
                f"the weakest well (<b>{escape(low['Well Name'])}</b>).",
                C_TEAL,
            )
        )
    field_wc = total_water / (total_oil + total_water) * 100 if (total_oil + total_water) > 0 else 0
    items.append(
        (
            "💧",
            "Field water cut",
            f"Field-level water cut is {field_wc:.2f}% (simple well average "
            f"{data['Water Cut (%)'].mean():.2f}%).",
            C_BLUE,
        )
    )
    hi = data.loc[data["Water Cut (%)"].idxmax()]
    items.append(
        (
            "🌊",
            "Water cut hot spot",
            f"<b>{escape(hi['Well Name'])}</b> has the highest water cut at {hi['Water Cut (%)']:.2f}%.",
            C_WARN,
        )
    )
    if n >= 3 and data["Water Cut (%)"].std() > 0 and data["Oil Production"].std() > 0:
        r = float(np.corrcoef(data["Water Cut (%)"], data["Oil Production"])[0, 1])
        if r <= -0.5:
            txt = f"Higher water cut tends to go with lower oil rates in this dataset (r = {r:.2f})."
        elif r >= 0.5:
            txt = (
                f"Higher water cut coincides with higher oil rates in this dataset (r = {r:.2f}); "
                "larger wells may simply be producing more of both fluids."
            )
        else:
            txt = f"No strong linear relationship between water cut and oil rate (r = {r:.2f})."
        items.append(("🔗", "Water cut vs oil", txt, C_PURPLE))
    crit = int((alerts_df["Alert Status"] == "Critical").sum())
    warn = int((alerts_df["Alert Status"] == "Warning").sum())
    items.append(
        (
            "🚨",
            "Alert posture",
            f"{crit} critical and {warn} warning well(s) under the current thresholds "
            f"(high WC {thresholds['high']:.1f}%, critical WC {thresholds['critical']:.1f}%, "
            f"low oil {thresholds['low_oil']:,.0f} {OIL_UNIT}).",
            C_BAD if crit else C_WARN if warn else C_GOOD,
        )
    )
    g = data.loc[data["Gas Production"].idxmax()]
    items.append(
        (
            "🔥",
            "Gas leader",
            f"<b>{escape(g['Well Name'])}</b> has the highest gas rate at {g['Gas Production']:,.2f} {GAS_UNIT}.",
            C_TEAL,
        )
    )
    return items


# =========================================================
# 5. EXCEL REPORT
# =========================================================
STATUS_FILLS = {
    "Critical": "F8D7DA",
    "Warning": "FFF3CD",
    "Normal": "D1E7DD",
    "Good": "D1E7DD",
    "Moderate": "FFF3CD",
    "Needs Review": "F8D7DA",
    "Low": "D1E7DD",
    "High": "FFF3CD",
}


def _format_sheet(ws, filters=True):
    header_fill = PatternFill(fill_type="solid", fgColor="12457A")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.freeze_panes = "A2"
    if filters and ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32

    for col_cells in ws.columns:
        letter = get_column_letter(col_cells[0].column)
        longest = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
        ws.column_dimensions[letter].width = min(max(longest + 3, 13), 60)

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = border
            long_text = isinstance(cell.value, str) and len(cell.value) > 55
            cell.alignment = Alignment(vertical="top", wrap_text=long_text)
            if isinstance(cell.value, float):
                cell.number_format = "#,##0.00"
            if isinstance(cell.value, str) and cell.value in STATUS_FILLS:
                cell.fill = PatternFill(fill_type="solid", fgColor=STATUS_FILLS[cell.value])
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="top")


def create_excel_report(data, scores_df, alerts_df, ranked_wells, water_cut_df, kpis) -> bytes:
    output = io.BytesIO()
    summary_df = pd.DataFrame(kpis, columns=["Metric", "Value"])

    prod_cols = [
        "Well Name",
        "Oil Production",
        "Gas Production",
        "Water Production",
        "Water Cut (%)",
        "Water Cut Category",
        "Performance Classification",
    ]
    alert_cols = [
        "Well Name",
        "Oil Production",
        "Water Cut (%)",
        "Alert Status",
        "Alert Trigger",
        "Alert Message",
        "Engineering Recommendation",
    ]

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        data[prod_cols].to_excel(writer, sheet_name="Production Data", index=False)
        scores_df.to_excel(writer, sheet_name="Performance Scores", index=False)
        water_cut_df.to_excel(writer, sheet_name="Water Cut Analysis", index=False)
        alerts_df.sort_values("Severity Rank")[alert_cols].to_excel(
            writer, sheet_name="Alert Summary", index=False
        )
        ranked_wells.to_excel(writer, sheet_name="Well Ranking", index=False)

        for ws in writer.book.worksheets:
            _format_sheet(ws, filters=(ws.title != "Summary"))

    output.seek(0)
    return output.getvalue()


# =========================================================
# 6. PDF REPORT
# =========================================================
def create_pdf_report(data, ranked_wells, scores_df, alerts_df, kpis, field_status) -> bytes:
    if not REPORTLAB_AVAILABLE:
        raise RuntimeError("PDF generation requires reportlab: pip install reportlab")

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=A4, rightMargin=30, leftMargin=30, topMargin=36, bottomMargin=36,
        title="PetroAI Engineering Report",
    )
    styles = getSampleStyleSheet()
    small = ParagraphStyle("small", parent=styles["BodyText"], fontSize=7, leading=9)
    h2 = ParagraphStyle("h2", parent=styles["Heading2"], textColor=colors.HexColor("#12457A"))
    navy = colors.HexColor("#12457A")
    fills = {
        "Critical": colors.HexColor("#F8D7DA"),
        "Warning": colors.HexColor("#FFF3CD"),
        "Normal": colors.HexColor("#D1E7DD"),
        "Good": colors.HexColor("#D1E7DD"),
        "Moderate": colors.HexColor("#FFF3CD"),
        "Needs Review": colors.HexColor("#F8D7DA"),
    }

    def base_style(font=8, pad=5):
        return [
            ("BACKGROUND", (0, 0), (-1, 0), navy),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F1F5F9")]),
            ("FONTSIZE", (0, 0), (-1, -1), font),
            ("PADDING", (0, 0), (-1, -1), pad),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ]

    def footer(canvas, _doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(colors.grey)
        canvas.drawString(30, 20, "PetroAI Intelligence Platform | Preliminary screening report")
        canvas.drawRightString(565, 20, f"Page {canvas.getPageNumber()}")
        canvas.restoreState()

    now = datetime.now()
    story = [
        Paragraph("PetroAI Intelligence Platform", styles["Title"]),
        Paragraph("Well Production and Performance Engineering Report", styles["Heading3"]),
        Paragraph(
            f"Generated: {now.strftime('%d-%m-%Y')} | {now.strftime('%I:%M %p')} &nbsp;&nbsp; "
            f"Total wells: {len(data)} &nbsp;&nbsp; Field status: <b>{xml_escape(field_status)}</b>",
            styles["Normal"],
        ),
        Spacer(1, 12),
    ]

    # --- KPI summary
    story.append(Paragraph("Production KPI Summary", h2))
    kpi_table = Table([["Metric", "Value"]] + [[k, v] for k, v in kpis], colWidths=[260, 275], repeatRows=1)
    kpi_table.setStyle(TableStyle(base_style(8, 6)))
    story += [kpi_table, Spacer(1, 12)]

    # --- Ranking
    story.append(Paragraph("Well Performance Ranking", h2))
    score_lookup = scores_df.set_index("Well Name")
    rows = [["Rank", "Well Name", f"Oil ({OIL_UNIT})", "Water Cut (%)", "Score", "Category"]]
    for _, w in ranked_wells.iterrows():
        sc = score_lookup.loc[w["Well Name"]]
        rows.append(
            [
                str(int(w["Rank"])),
                str(w["Well Name"]),
                f"{w['Oil Production']:,.2f}",
                f"{w['Water Cut (%)']:.2f}",
                f"{sc['Performance Score']:.2f}",
                str(sc["Performance Category"]),
            ]
        )
    t = Table(rows, colWidths=[40, 120, 105, 90, 70, 110], repeatRows=1)
    style = base_style()
    for i, r in enumerate(rows[1:], start=1):
        style.append(("BACKGROUND", (5, i), (5, i), fills.get(r[5], colors.white)))
    t.setStyle(TableStyle(style))
    story += [t, Spacer(1, 12)]

    # --- Alert summary
    story.append(Paragraph("Engineering Alert Summary", h2))
    counts = alerts_df["Alert Status"].value_counts()
    story.append(
        Paragraph(
            f"Critical: <b>{int(counts.get('Critical', 0))}</b> &nbsp; Warning: "
            f"<b>{int(counts.get('Warning', 0))}</b> &nbsp; Normal: <b>{int(counts.get('Normal', 0))}</b>",
            styles["Normal"],
        )
    )
    story.append(Spacer(1, 6))
    rows = [["Well", "Status", "Engineering Insight", "Recommendation"]]
    ordered = alerts_df.sort_values(["Severity Rank", "Water Cut (%)"], ascending=[True, False])
    for _, w in ordered.iterrows():
        rows.append(
            [
                str(w["Well Name"]),
                str(w["Alert Status"]),
                Paragraph(xml_escape(str(w["Alert Message"])), small),
                Paragraph(xml_escape(str(w["Engineering Recommendation"])), small),
            ]
        )
    t = Table(rows, colWidths=[55, 50, 200, 230], repeatRows=1)
    style = base_style(7, 4)
    style.append(("VALIGN", (0, 1), (-1, -1), "TOP"))
    for i, r in enumerate(rows[1:], start=1):
        style.append(("BACKGROUND", (1, i), (1, i), fills.get(r[1], colors.white)))
    t.setStyle(TableStyle(style))
    story += [t, Spacer(1, 12)]

    # --- Production data
    story.append(Paragraph("Well-wise Production Data", h2))
    rows = [
        [
            "Well Name",
            f"Oil ({OIL_UNIT})",
            f"Gas ({GAS_UNIT})",
            f"Water ({OIL_UNIT})",
            "Water Cut (%)",
            "WC Category",
        ]
    ]
    for _, w in data.iterrows():
        rows.append(
            [
                str(w["Well Name"]),
                f"{w['Oil Production']:,.2f}",
                f"{w['Gas Production']:,.2f}",
                f"{w['Water Production']:,.2f}",
                f"{w['Water Cut (%)']:.2f}",
                str(w["Water Cut Category"]),
            ]
        )
    t = Table(rows, colWidths=[90, 90, 95, 95, 85, 80], repeatRows=1)
    t.setStyle(TableStyle(base_style(7, 4)))
    story += [t, Spacer(1, 10)]

    story.append(
        Paragraph(
            "<i>Note: Alerts, classifications and performance scores are preliminary comparative "
            "screening outputs. They are not validated industry standards and must not replace "
            "qualified engineering review.</i>",
            styles["Normal"],
        )
    )
    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    buffer.seek(0)
    return buffer.getvalue()


# =========================================================
# 7. SIDEBAR: DATA UPLOAD, THRESHOLDS, SCORING
# =========================================================
with st.sidebar:
    st.markdown('<div class="brand">🛢️ PetroAI</div>', unsafe_allow_html=True)
    st.caption("Petroleum Engineering Meets Artificial Intelligence")
    st.markdown("`PRODUCTION INTELLIGENCE` · `v2.0`")
    st.divider()

    st.markdown("#### 📂 Production Data")
    uploaded_file = st.file_uploader("Upload production CSV", type=["csv"])
    st.download_button(
        "⬇️ Download sample CSV",
        data=SAMPLE_DATA.to_csv(index=False),
        file_name="sample_production_data.csv",
        mime="text/csv",
        **STRETCH,
    )

if uploaded_file is not None:
    try:
        try:
            raw = pd.read_csv(uploaded_file)
        except UnicodeDecodeError:
            uploaded_file.seek(0)
            raw = pd.read_csv(uploaded_file, encoding="latin-1")
        data = prepare_production_data(raw)
        data_source = f"Uploaded: {uploaded_file.name}"
        using_sample = False
    except Exception as error:
        st.error(f"Could not process the CSV file: {error}")
        st.info("Required columns: " + ", ".join(REQUIRED_COLUMNS))
        st.stop()
else:
    data = prepare_production_data(SAMPLE_DATA)
    data_source = "Sample dataset"
    using_sample = True

with st.sidebar:
    st.divider()
    st.markdown("#### 🚨 Alert Thresholds")
    threshold_mode = st.radio(
        "Threshold mode",
        ["Manual", "Auto (data-driven)"],
        horizontal=True,
        help="Auto mode derives thresholds from the field statistics of the loaded data.",
    )
    auto = auto_thresholds(data)
    if threshold_mode == "Manual":
        critical_wc = st.number_input("Critical water cut (%)", 0.0, 100.0, 20.0, 1.0)
        high_wc = st.number_input("High water cut (%)", 0.0, 100.0, 10.0, 1.0)
        low_oil = st.number_input(f"Low oil rate ({OIL_UNIT})", 0.0, value=400.0, step=50.0)
    else:
        critical_wc, high_wc, low_oil = auto["critical"], auto["high"], auto["low_oil"]
        st.caption(
            f"High WC = mean + 0.5σ → **{high_wc:.2f}%**  \n"
            f"Critical WC = mean + 1.0σ → **{critical_wc:.2f}%**  \n"
            f"Low oil = 75% of field average → **{low_oil:,.0f} {OIL_UNIT}**"
        )
    if high_wc > critical_wc:
        st.warning("High water cut limit is above the critical limit. Please review.")

    st.divider()
    st.markdown("#### 🏅 Scoring Model")
    oil_weight = st.slider("Oil score weight (%)", 0, 100, 60, 5)
    water_weight = 100 - oil_weight
    st.caption(f"Oil score {oil_weight}% + Water score {water_weight}%")

thresholds = {"high": high_wc, "critical": critical_wc, "low_oil": low_oil, "mode": threshold_mode}


# =========================================================
# 8. CALCULATIONS
# =========================================================
n_wells = int(len(data))
total_oil = float(data["Oil Production"].sum())
total_gas = float(data["Gas Production"].sum())
total_water = float(data["Water Production"].sum())
avg_oil = float(data["Oil Production"].mean())
field_wc = total_water / (total_oil + total_water) * 100 if (total_oil + total_water) > 0 else 0.0

data["Performance Classification"] = data["Oil Production"].apply(
    lambda v: classify_well_performance(v, avg_oil)
)
data["Water Cut Category"] = data["Water Cut (%)"].apply(
    lambda v: classify_water_cut(v, high_wc, critical_wc)
)
data["Oil Share (%)"] = data["Oil Production"] / total_oil * 100 if total_oil > 0 else 0.0

max_oil = float(data["Oil Production"].max())
data["Oil Score"] = data["Oil Production"] / max_oil * 100 if max_oil > 0 else 0.0
data["Water Score"] = (100 - data["Water Cut (%)"]).clip(0, 100)
data["Performance Score"] = (
    oil_weight / 100 * data["Oil Score"] + water_weight / 100 * data["Water Score"]
).round(2)
data["Performance Category"] = data["Performance Score"].apply(score_category)

ranked = data.sort_values("Oil Production", ascending=False).reset_index(drop=True)
ranked.insert(0, "Rank", range(1, n_wells + 1))

wc_ranked = data.sort_values("Water Cut (%)", ascending=False).reset_index(drop=True)
wc_ranked.insert(0, "Water Cut Rank", range(1, n_wells + 1))

score_ranked = data.sort_values("Performance Score", ascending=False).reset_index(drop=True)
score_ranked.insert(0, "Rank", range(1, n_wells + 1))

alerts_df = build_alerts(data, critical_wc, high_wc, low_oil)

highest_well = data.loc[data["Oil Production"].idxmax()]
lowest_well = data.loc[data["Oil Production"].idxmin()]
highest_wc = data.loc[data["Water Cut (%)"].idxmax()]
lowest_wc = data.loc[data["Water Cut (%)"].idxmin()]
best_score = data.loc[data["Performance Score"].idxmax()]
worst_score = data.loc[data["Performance Score"].idxmin()]
avg_score = float(data["Performance Score"].mean())

if avg_score >= 80:
    field_status, field_color = "Excellent", C_GOOD
elif avg_score >= 60:
    field_status, field_color = "Satisfactory", C_WARN
else:
    field_status, field_color = "Needs Improvement", C_BAD

n_crit = int((alerts_df["Alert Status"] == "Critical").sum())
n_warn = int((alerts_df["Alert Status"] == "Warning").sum())
n_norm = int((alerts_df["Alert Status"] == "Normal").sum())

scores_df = data[
    [
        "Well Name",
        "Oil Production",
        "Water Cut (%)",
        "Oil Score",
        "Water Score",
        "Performance Score",
        "Performance Category",
    ]
].sort_values("Performance Score", ascending=False)

water_cut_report_df = wc_ranked[
    [
        "Water Cut Rank",
        "Well Name",
        "Oil Production",
        "Water Production",
        "Water Cut (%)",
        "Water Cut Category",
    ]
]

kpi_pairs = [
    ("Total Wells", str(n_wells)),
    ("Total Oil Production", f"{total_oil:,.2f} {OIL_UNIT}"),
    ("Total Gas Production", f"{total_gas:,.2f} {GAS_UNIT}"),
    ("Total Water Production", f"{total_water:,.2f} {OIL_UNIT}"),
    ("Average Oil per Well", f"{avg_oil:,.2f} {OIL_UNIT}"),
    ("Field Water Cut", f"{field_wc:.2f}%"),
    ("Highest Producing Well", f"{highest_well['Well Name']} ({highest_well['Oil Production']:,.0f})"),
    ("Lowest Producing Well", f"{lowest_well['Well Name']} ({lowest_well['Oil Production']:,.0f})"),
    ("Average Performance Score", f"{avg_score:.2f}/100"),
    ("Field Performance Status", field_status),
    ("Critical / Warning / Normal Wells", f"{n_crit} / {n_warn} / {n_norm}"),
]


# =========================================================
# 9. HEADER
# =========================================================
st.markdown(
    f"""<div class="hero">
<div class="hero-title">🛢️ PetroAI Intelligence Platform</div>
<div class="hero-sub">Production surveillance · Well performance analytics · Intelligent alerts · Engineering reports</div>
<span class="pill">📁 {escape(data_source)}</span>
<span class="pill">🛢️ {n_wells} wells</span>
<span class="pill">🚨 {n_crit} critical · {n_warn} warning</span>
<span class="pill">🏅 Field status: {field_status}</span>
</div>""",
    unsafe_allow_html=True,
)

if using_sample:
    st.info("Showing the built-in sample dataset. Upload your own CSV from the sidebar to analyse your field.")

tabs = st.tabs(
    [
        "📊 Dashboard",
        "📈 Well Performance",
        "💧 Water Cut",
        "🧠 Insights",
        "🚨 Alerts",
        "🏅 Scoring",
        "📑 Reports",
        "ℹ️ About",
    ]
)

# ---------------------------------------------------------
# TAB 1: DASHBOARD
# ---------------------------------------------------------
with tabs[0]:
    section("Production KPIs", "Field-level totals from the loaded production data")
    kpi_row(
        [
            kpi_card("Total Oil", f"{total_oil:,.0f}", OIL_UNIT, "🛢️", C_GOOD),
            kpi_card("Total Gas", f"{total_gas:,.2f}", GAS_UNIT, "🔥", C_WARN),
            kpi_card("Total Water", f"{total_water:,.0f}", OIL_UNIT, "💧", C_BLUE),
            kpi_card("Total Wells", f"{n_wells}", "", "📍", C_PURPLE),
            kpi_card("Avg Oil / Well", f"{avg_oil:,.1f}", OIL_UNIT, "📐", C_TEAL),
        ]
    )

    st.write("")
    c1, c2 = st.columns(2)
    c1.markdown(
        callout(
            "Highest Producing Well",
            f"<b>{escape(highest_well['Well Name'])}</b> — {highest_well['Oil Production']:,.0f} {OIL_UNIT} "
            f"({highest_well['Oil Share (%)']:.1f}% of field oil)",
            C_GOOD,
            "🥇",
        ),
        unsafe_allow_html=True,
    )
    c2.markdown(
        callout(
            "Lowest Producing Well",
            f"<b>{escape(lowest_well['Well Name'])}</b> — {lowest_well['Oil Production']:,.0f} {OIL_UNIT} "
            f"({lowest_well['Oil Share (%)']:.1f}% of field oil)",
            C_BAD,
            "🔻",
        ),
        unsafe_allow_html=True,
    )

    section("Oil Production by Well", "Highest and lowest producers are highlighted; dashed line is the field average")
    left, right = st.columns([3, 2])
    with left:
        plot_df = ranked.copy()
        plot_df["Highlight"] = "Other wells"
        plot_df.loc[plot_df["Well Name"] == highest_well["Well Name"], "Highlight"] = "Highest"
        plot_df.loc[plot_df["Well Name"] == lowest_well["Well Name"], "Highlight"] = "Lowest"
        fig = px.bar(
            plot_df,
            x="Well Name",
            y="Oil Production",
            color="Highlight",
            color_discrete_map={"Highest": C_GOOD, "Lowest": C_BAD, "Other wells": C_BLUE},
            text="Oil Production",
        )
        fig.update_traces(texttemplate="%{text:,.0f}", textposition="outside")
        fig.add_hline(
            y=avg_oil,
            line_dash="dash",
            line_color=C_GREY,
            annotation_text=f"Field avg {avg_oil:,.0f}",
            annotation_position="top left",
        )
        fig.update_yaxes(title=OIL_UNIT)
        fig.update_xaxes(title=None)
        show_fig(style_fig(fig), "dash_oil_bar")
    with right:
        fig = px.pie(data, names="Well Name", values="Oil Production", hole=0.55)
        fig.update_traces(textinfo="percent+label")
        show_fig(style_fig(fig, legend=False), "dash_oil_donut")

    section("Oil, Water and Gas Comparison")
    left, right = st.columns(2)
    with left:
        fig = go.Figure()
        fig.add_bar(x=data["Well Name"], y=data["Oil Production"], name="Oil", marker_color=C_GOOD)
        fig.add_bar(x=data["Well Name"], y=data["Water Production"], name="Water", marker_color=C_BLUE)
        fig.update_layout(barmode="group")
        fig.update_yaxes(title=OIL_UNIT)
        show_fig(style_fig(fig), "dash_oil_water")
    with right:
        fig = px.bar(data, x="Well Name", y="Gas Production", color_discrete_sequence=[C_WARN])
        fig.update_yaxes(title=GAS_UNIT)
        fig.update_xaxes(title=None)
        show_fig(style_fig(fig, legend=False), "dash_gas")

    section("Well Production Ranking", "Ranked by oil production, highest first")
    st.dataframe(
        ranked[["Rank", "Well Name", "Oil Production", "Gas Production", "Water Production", "Oil Share (%)"]],
        hide_index=True,
        column_config={
            "Oil Production": st.column_config.NumberColumn(f"Oil ({OIL_UNIT})", format="%.2f"),
            "Gas Production": st.column_config.NumberColumn(f"Gas ({GAS_UNIT})", format="%.2f"),
            "Water Production": st.column_config.NumberColumn(f"Water ({OIL_UNIT})", format="%.2f"),
            "Oil Share (%)": st.column_config.ProgressColumn(
                "Share of field oil", format="%.1f%%", min_value=0, max_value=100
            ),
        },
        **STRETCH,
    )

    with st.expander("📄 View loaded production data"):
        st.dataframe(
            data[REQUIRED_COLUMNS + ["Water Cut (%)"]],
            hide_index=True,
            **STRETCH,
        )

# ---------------------------------------------------------
# TAB 2: WELL PERFORMANCE
# ---------------------------------------------------------
with tabs[1]:
    section(
        "Well Performance Classification",
        "Compared with the field average oil rate: Good ≥ average · Moderate ≥ 75% of average · Needs Review below that",
    )
    perf_counts = (
        data["Performance Classification"]
        .value_counts()
        .reindex(["Good", "Moderate", "Needs Review"], fill_value=0)
    )
    kpi_row(
        [
            kpi_card("Good wells", f"{perf_counts['Good']}", "", "✅", C_GOOD, f"Oil ≥ {avg_oil:,.0f} {OIL_UNIT}"),
            kpi_card(
                "Moderate wells", f"{perf_counts['Moderate']}", "", "⚠️", C_WARN,
                f"{avg_oil * 0.75:,.0f} – {avg_oil:,.0f} {OIL_UNIT}",
            ),
            kpi_card(
                "Needs Review", f"{perf_counts['Needs Review']}", "", "🔍", C_BAD,
                f"Oil < {avg_oil * 0.75:,.0f} {OIL_UNIT}",
            ),
        ]
    )

    left, right = st.columns([3, 2])
    with left:
        section("Performance Bar Chart")
        fig = px.bar(
            ranked,
            x="Well Name",
            y="Oil Production",
            color="Performance Classification",
            color_discrete_map=PERF_COLORS,
            category_orders={"Performance Classification": ["Good", "Moderate", "Needs Review"]},
            text="Oil Production",
        )
        fig.update_traces(texttemplate="%{text:,.0f}", textposition="outside")
        fig.add_hline(y=avg_oil, line_dash="dash", line_color=C_GREY, annotation_text="Field average")
        fig.add_hline(
            y=avg_oil * 0.75, line_dash="dot", line_color=C_GREY, annotation_text="75% of average"
        )
        fig.update_yaxes(title=OIL_UNIT)
        fig.update_xaxes(title=None)
        show_fig(style_fig(fig, 400), "perf_bar")
    with right:
        section("Performance Summary")
        summary = (
            data.groupby("Performance Classification")
            .agg(Wells=("Well Name", "count"), AvgOil=("Oil Production", "mean"), TotalOil=("Oil Production", "sum"))
            .reindex(["Good", "Moderate", "Needs Review"])
            .fillna(0)
            .reset_index()
            .rename(columns={"Performance Classification": "Category", "AvgOil": "Avg Oil", "TotalOil": "Total Oil"})
        )
        st.dataframe(
            summary,
            hide_index=True,
            column_config={
                "Avg Oil": st.column_config.NumberColumn(format="%.1f"),
                "Total Oil": st.column_config.NumberColumn(format="%.0f"),
            },
            **STRETCH,
        )
        fig = px.pie(
            summary[summary["Wells"] > 0],
            names="Category",
            values="Wells",
            hole=0.55,
            color="Category",
            color_discrete_map=PERF_COLORS,
        )
        fig.update_traces(textinfo="label+value")
        show_fig(style_fig(fig, 260, legend=False), "perf_donut")

    section("Well-wise Classification")
    st.dataframe(
        ranked[["Rank", "Well Name", "Oil Production", "Performance Classification"]].assign(
            **{"vs Average (%)": (ranked["Oil Production"] / avg_oil - 1) * 100 if avg_oil > 0 else 0.0}
        ),
        hide_index=True,
        column_config={
            "Oil Production": st.column_config.NumberColumn(f"Oil ({OIL_UNIT})", format="%.2f"),
            "vs Average (%)": st.column_config.NumberColumn(format="%+.1f%%"),
        },
        **STRETCH,
    )

# ---------------------------------------------------------
# TAB 3: WATER CUT
# ---------------------------------------------------------
with tabs[2]:
    section(
        "Water Cut Analysis",
        f"Water cut = Water ÷ (Oil + Water) × 100 · Low ≤ {high_wc:.1f}% · High ≤ {critical_wc:.1f}% · "
        f"Critical > {critical_wc:.1f}%",
    )
    kpi_row(
        [
            kpi_card("Field Water Cut", f"{field_wc:.2f}", "%", "🌊", C_BLUE, "Total water ÷ total liquid"),
            kpi_card(
                "Highest Water Cut", f"{highest_wc['Water Cut (%)']:.2f}", "%", "📈", C_BAD,
                escape(highest_wc["Well Name"]),
            ),
            kpi_card(
                "Lowest Water Cut", f"{lowest_wc['Water Cut (%)']:.2f}", "%", "📉", C_GOOD,
                escape(lowest_wc["Well Name"]),
            ),
            kpi_card("Average Well WC", f"{data['Water Cut (%)'].mean():.2f}", "%", "📐", C_TEAL, "Simple well average"),
        ]
    )

    section("Water Cut Category Summary")
    wc_cat = (
        data.groupby("Water Cut Category")
        .agg(
            Wells=("Well Name", "count"),
            AvgWC=("Water Cut (%)", "mean"),
            TotalWater=("Water Production", "sum"),
        )
        .reindex(["Low", "High", "Critical"])
        .fillna(0)
        .reset_index()
    )
    wc_cat["Share of Wells (%)"] = wc_cat["Wells"] / n_wells * 100
    wc_cat = wc_cat.rename(
        columns={"Water Cut Category": "Category", "AvgWC": "Avg Water Cut (%)", "TotalWater": "Total Water"}
    )
    kpi_row(
        [
            kpi_card(f"{cat} water cut", f"{int(wc_cat.loc[i, 'Wells'])}", "wells", icon, color)
            for i, (cat, icon, color) in enumerate(
                [("Low", "🟢", C_GOOD), ("High", "🟡", C_WARN), ("Critical", "🔴", C_BAD)]
            )
        ]
    )
    st.write("")
    st.dataframe(
        wc_cat,
        hide_index=True,
        column_config={
            "Avg Water Cut (%)": st.column_config.NumberColumn(format="%.2f"),
            "Total Water": st.column_config.NumberColumn(format="%.0f"),
            "Share of Wells (%)": st.column_config.ProgressColumn(format="%.0f%%", min_value=0, max_value=100),
        },
        **STRETCH,
    )

    left, right = st.columns([3, 2])
    with left:
        section("Well-wise Water Cut")
        fig = px.bar(
            wc_ranked,
            x="Well Name",
            y="Water Cut (%)",
            color="Water Cut Category",
            color_discrete_map=WC_COLORS,
            category_orders={"Water Cut Category": ["Low", "High", "Critical"]},
            text="Water Cut (%)",
        )
        fig.update_traces(texttemplate="%{text:.2f}%", textposition="outside")
        fig.add_hline(y=high_wc, line_dash="dot", line_color=C_WARN, annotation_text="High limit")
        fig.add_hline(y=critical_wc, line_dash="dash", line_color=C_BAD, annotation_text="Critical limit")
        fig.update_xaxes(title=None)
        show_fig(style_fig(fig, 400), "wc_bar")
    with right:
        section("Water Cut Distribution")
        fig = px.histogram(
            data,
            x="Water Cut (%)",
            nbins=min(10, max(n_wells, 3)),
            color="Water Cut Category",
            color_discrete_map=WC_COLORS,
        )
        fig.update_yaxes(title="Number of wells")
        show_fig(style_fig(fig, 200), "wc_hist")
        fig = px.pie(
            data, names="Water Cut Category", hole=0.55, color="Water Cut Category", color_discrete_map=WC_COLORS
        )
        fig.update_traces(textinfo="label+value")
        show_fig(style_fig(fig, 200, legend=False), "wc_donut")

    section("Water Cut Ranking", "Highest water cut first")
    st.dataframe(
        water_cut_report_df,
        hide_index=True,
        column_config={
            "Oil Production": st.column_config.NumberColumn(f"Oil ({OIL_UNIT})", format="%.2f"),
            "Water Production": st.column_config.NumberColumn(f"Water ({OIL_UNIT})", format="%.2f"),
            "Water Cut (%)": st.column_config.ProgressColumn(
                "Water Cut", format="%.2f%%", min_value=0, max_value=max(100.0, 1.0)
            ),
        },
        **STRETCH,
    )

    section("Water Cut vs Oil Production", "Bubble size shows water volume")
    scatter_df = data.copy()
    scatter_df["Bubble"] = scatter_df["Water Production"].clip(lower=1)
    fig = px.scatter(
        scatter_df,
        x="Water Cut (%)",
        y="Oil Production",
        size="Bubble",
        size_max=42,
        color="Water Cut Category",
        color_discrete_map=WC_COLORS,
        text="Well Name",
        hover_data={"Bubble": False, "Water Production": ":.1f"},
    )
    fig.update_traces(textposition="top center")
    fig.update_yaxes(title=OIL_UNIT)
    show_fig(style_fig(fig, 430), "wc_scatter")

# ---------------------------------------------------------
# TAB 4: INSIGHTS
# ---------------------------------------------------------
with tabs[3]:
    section("Automated Production Insights", "Generated automatically from the loaded data and active thresholds")
    insights = generate_insights(data, ranked, alerts_df, thresholds)
    cols = st.columns(2)
    for i, (icon, title, body, color) in enumerate(insights):
        cols[i % 2].markdown(callout(title, body, color, icon), unsafe_allow_html=True)

    section("Intelligent Production Comparison", "How every well compares with the field average")
    comp = ranked[["Well Name", "Oil Production"]].copy()
    comp["Field Average"] = avg_oil
    comp["Deviation"] = comp["Oil Production"] - avg_oil
    comp["Deviation (%)"] = comp["Deviation"] / avg_oil * 100 if avg_oil > 0 else 0.0
    comp["Position"] = np.where(comp["Deviation"] >= 0, "Above average", "Below average")

    left, right = st.columns([2, 3])
    with left:
        st.dataframe(
            comp[["Well Name", "Oil Production", "Deviation (%)", "Position"]],
            hide_index=True,
            column_config={
                "Oil Production": st.column_config.NumberColumn(f"Oil ({OIL_UNIT})", format="%.1f"),
                "Deviation (%)": st.column_config.NumberColumn(format="%+.1f%%"),
            },
            **STRETCH,
        )
    with right:
        fig = px.bar(
            comp,
            x="Well Name",
            y="Deviation (%)",
            color="Position",
            color_discrete_map={"Above average": C_GOOD, "Below average": C_BAD},
            text="Deviation (%)",
        )
        fig.update_traces(texttemplate="%{text:+.1f}%", textposition="outside")
        fig.update_xaxes(title=None)
        show_fig(style_fig(fig, 340), "insight_dev")

    for _, row in comp.iterrows():
        word = "above" if row["Deviation"] >= 0 else "below"
        st.markdown(
            f"- **{row['Well Name']}** produces **{abs(row['Deviation (%)']):.1f}% {word}** the field average "
            f"({avg_oil:,.1f} {OIL_UNIT})."
        )

    if n_wells >= 2:
        section("Head-to-Head Well Comparison")
        names = data["Well Name"].tolist()
        a_col, b_col = st.columns(2)
        well_a = a_col.selectbox("Well A", names, index=0, key="cmp_a")
        well_b = b_col.selectbox("Well B", names, index=1, key="cmp_b")
        ra = data[data["Well Name"] == well_a].iloc[0]
        rb = data[data["Well Name"] == well_b].iloc[0]
        metrics = [
            ("Oil Production", OIL_UNIT, "{:,.1f}"),
            ("Gas Production", GAS_UNIT, "{:,.2f}"),
            ("Water Production", OIL_UNIT, "{:,.1f}"),
            ("Water Cut (%)", "%", "{:.2f}"),
            ("Performance Score", "/100", "{:.1f}"),
        ]
        cols = st.columns(len(metrics))
        for col, (m, unit, fmt) in zip(cols, metrics):
            col.metric(
                f"{m}",
                f"{fmt.format(ra[m])} vs {fmt.format(rb[m])}",
                delta=f"{ra[m] - rb[m]:+,.2f} ({well_a} − {well_b})",
                delta_color="off",
            )
        if well_a == well_b:
            st.info("Select two different wells to compare.")
        elif rb["Oil Production"] > 0:
            diff = (ra["Oil Production"] - rb["Oil Production"]) / rb["Oil Production"] * 100
            verb = "more" if diff >= 0 else "less"
            st.success(
                f"{well_a} produces {abs(diff):.1f}% {verb} oil than {well_b}, with a water cut of "
                f"{ra['Water Cut (%)']:.2f}% versus {rb['Water Cut (%)']:.2f}%."
            )

# ---------------------------------------------------------
# TAB 5: ALERTS
# ---------------------------------------------------------
with tabs[4]:
    section("Severity Summary Dashboard", "Alert severity classification: Critical · Warning · Normal")
    alert_rate = (n_crit + n_warn) / n_wells * 100 if n_wells else 0
    kpi_row(
        [
            kpi_card("Critical", f"{n_crit}", "wells", "🔴", C_BAD, "Immediate engineering review"),
            kpi_card("Warning", f"{n_warn}", "wells", "🟡", C_WARN, "Monitor closely"),
            kpi_card("Normal", f"{n_norm}", "wells", "🟢", C_GOOD, "Routine surveillance"),
            kpi_card("Alert Rate", f"{alert_rate:.0f}", "%", "📡", C_PURPLE, "Wells with Critical or Warning"),
        ]
    )

    section("Dynamic Alert Thresholds", f"Mode: **{threshold_mode}** — adjust in the sidebar")
    kpi_row(
        [
            kpi_card("High water cut", f"{high_wc:.2f}", "%", "🟡", C_WARN, "Warning above this level"),
            kpi_card("Critical water cut", f"{critical_wc:.2f}", "%", "🔴", C_BAD, "Critical above this level"),
            kpi_card("Low oil rate", f"{low_oil:,.0f}", OIL_UNIT, "🛢️", C_BLUE, "Warning below this level"),
        ]
    )

    left, right = st.columns([2, 3])
    with left:
        section("Alert Status Distribution")
        dist = (
            alerts_df["Alert Status"]
            .value_counts()
            .reindex(["Critical", "Warning", "Normal"], fill_value=0)
            .rename_axis("Status")
            .reset_index(name="Wells")
        )
        fig = px.bar(
            dist, x="Status", y="Wells", color="Status", color_discrete_map=ALERT_COLORS, text="Wells"
        )
        fig.update_traces(textposition="outside")
        fig.update_yaxes(dtick=1)
        fig.update_xaxes(title=None)
        show_fig(style_fig(fig, 320, legend=False), "alert_dist")
    with right:
        section("Well-wise Alert Summary")
        choices = st.multiselect(
            "Filter by severity",
            ["Critical", "Warning", "Normal"],
            default=["Critical", "Warning", "Normal"],
            key="alert_filter",
        )
        table = alerts_df[alerts_df["Alert Status"].isin(choices)].sort_values(
            ["Severity Rank", "Water Cut (%)"], ascending=[True, False]
        )
        table = table.assign(Status=table["Alert Status"].map(ALERT_EMOJI))
        st.dataframe(
            table[["Well Name", "Status", "Alert Trigger", "Oil Production", "Water Cut (%)", "Alert Message"]],
            hide_index=True,
            column_config={
                "Oil Production": st.column_config.NumberColumn(f"Oil ({OIL_UNIT})", format="%.1f"),
                "Water Cut (%)": st.column_config.NumberColumn(format="%.2f%%"),
                "Alert Message": st.column_config.TextColumn(width="large"),
            },
            **STRETCH,
        )

    section("Engineering Alerts & Recommendations", "Custom messages with engineering insight for every flagged well")
    flagged = alerts_df[alerts_df["Alert Status"] != "Normal"].sort_values(
        ["Severity Rank", "Water Cut (%)"], ascending=[True, False]
    )
    if flagged.empty:
        st.success("No wells exceed the configured thresholds. All wells are operating normally.")
    else:
        for _, w in flagged.iterrows():
            colr = ALERT_COLORS[w["Alert Status"]]
            st.markdown(
                callout(
                    f"{escape(w['Well Name'])} &nbsp; {badge(w['Alert Status'], colr)}",
                    f"{escape(w['Alert Message'])}<br><b>🛠️ Recommendation:</b> "
                    f"{escape(w['Engineering Recommendation'])}",
                    colr,
                ),
                unsafe_allow_html=True,
            )

    section("Individual Well Alert Details")
    sel = st.selectbox("Select a well", data["Well Name"].tolist(), key="alert_well")
    a = alerts_df[alerts_df["Well Name"] == sel].iloc[0]
    colr = ALERT_COLORS[a["Alert Status"]]
    st.markdown(
        f"### {escape(sel)} &nbsp; {badge(a['Alert Status'], colr)}", unsafe_allow_html=True
    )
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Oil", f"{a['Oil Production']:,.1f} {OIL_UNIT}")
    m2.metric("Gas", f"{a['Gas Production']:,.2f} {GAS_UNIT}")
    m3.metric("Water", f"{a['Water Production']:,.1f} {OIL_UNIT}")
    m4.metric("Water Cut", f"{a['Water Cut (%)']:.2f}%")

    g1, g2 = st.columns(2)
    with g1:
        st.caption(f"Water cut vs critical limit ({critical_wc:.1f}%)")
        st.progress(min(a["Water Cut (%)"] / critical_wc, 1.0) if critical_wc > 0 else 0.0)
    with g2:
        st.caption(f"Oil rate vs low-oil limit ({low_oil:,.0f} {OIL_UNIT})")
        st.progress(min(a["Oil Production"] / low_oil, 1.0) if low_oil > 0 else 1.0)

    st.markdown(callout("Engineering Insight", escape(a["Alert Message"]), colr, "🔎"), unsafe_allow_html=True)
    st.markdown(
        callout("Engineering Recommendation", escape(a["Engineering Recommendation"]), C_BLUE, "🛠️"),
        unsafe_allow_html=True,
    )

# ---------------------------------------------------------
# TAB 6: SCORING
# ---------------------------------------------------------
with tabs[5]:
    section("Individual Well Performance Assessment")
    sel_w = st.selectbox("Select a well", data["Well Name"].tolist(), key="score_well")
    w = data[data["Well Name"] == sel_w].iloc[0]
    w_rank = int(score_ranked.loc[score_ranked["Well Name"] == sel_w, "Rank"].iloc[0])

    g, details = st.columns([2, 3])
    with g:
        show_fig(gauge(w["Performance Score"], f"{sel_w} Performance Score"), "score_gauge")
    with details:
        pc = PERF_COLORS[w["Performance Category"]]
        st.markdown(
            f"**Category:** {badge(w['Performance Category'], pc)} &nbsp; "
            f"**Rank:** #{w_rank} of {n_wells} &nbsp; "
            f"**Alert:** {badge(alerts_df.loc[alerts_df['Well Name'] == sel_w, 'Alert Status'].iloc[0], ALERT_COLORS[alerts_df.loc[alerts_df['Well Name'] == sel_w, 'Alert Status'].iloc[0]])}",
            unsafe_allow_html=True,
        )
        d1, d2, d3 = st.columns(3)
        d1.metric("Oil Score", f"{w['Oil Score']:.1f}", help="Oil rate ÷ best well oil rate × 100")
        d2.metric("Water Score", f"{w['Water Score']:.1f}", help="100 − water cut (%)")
        d3.metric(
            "Oil vs Field Avg",
            f"{(w['Oil Production'] / avg_oil - 1) * 100:+.1f}%" if avg_oil > 0 else "n/a",
        )
        st.caption(
            f"Score = {oil_weight}% × Oil Score + {water_weight}% × Water Score. "
            f"This is a preliminary comparative model, not an industry standard."
        )

    section("Well Performance Score Comparison")
    fig = px.bar(
        score_ranked,
        x="Well Name",
        y="Performance Score",
        color="Performance Category",
        color_discrete_map=PERF_COLORS,
        category_orders={"Performance Category": ["Good", "Moderate", "Needs Review"]},
        text="Performance Score",
    )
    fig.update_traces(texttemplate="%{text:.1f}", textposition="outside")
    fig.add_hline(y=80, line_dash="dash", line_color=C_GOOD, annotation_text="Good ≥ 80")
    fig.add_hline(y=60, line_dash="dash", line_color=C_WARN, annotation_text="Moderate ≥ 60")
    fig.update_yaxes(range=[0, 110])
    fig.update_xaxes(title=None)
    show_fig(style_fig(fig, 400), "score_bar")

    section("Well Performance Ranking Table")
    st.dataframe(
        score_ranked[
            ["Rank", "Well Name", "Oil Production", "Water Cut (%)", "Oil Score", "Water Score",
             "Performance Score", "Performance Category"]
        ],
        hide_index=True,
        column_config={
            "Oil Production": st.column_config.NumberColumn(f"Oil ({OIL_UNIT})", format="%.1f"),
            "Water Cut (%)": st.column_config.NumberColumn(format="%.2f%%"),
            "Oil Score": st.column_config.NumberColumn(format="%.1f"),
            "Water Score": st.column_config.NumberColumn(format="%.1f"),
            "Performance Score": st.column_config.ProgressColumn(
                "Score", format="%.1f", min_value=0, max_value=100
            ),
        },
        **STRETCH,
    )

    section("Performance Category Distribution")
    cat_counts = (
        data["Performance Category"]
        .value_counts()
        .reindex(["Good", "Moderate", "Needs Review"], fill_value=0)
        .rename_axis("Category")
        .reset_index(name="Number of Wells")
    )
    cat_counts["Share (%)"] = cat_counts["Number of Wells"] / n_wells * 100
    left, right = st.columns(2)
    with left:
        fig = px.pie(
            cat_counts[cat_counts["Number of Wells"] > 0],
            names="Category",
            values="Number of Wells",
            hole=0.55,
            color="Category",
            color_discrete_map=PERF_COLORS,
        )
        fig.update_traces(textinfo="label+value")
        show_fig(style_fig(fig, 300, legend=False), "score_donut")
    with right:
        st.dataframe(
            cat_counts,
            hide_index=True,
            column_config={"Share (%)": st.column_config.ProgressColumn(format="%.0f%%", min_value=0, max_value=100)},
            **STRETCH,
        )

    section("Overall Field Performance Summary")
    left, right = st.columns([2, 3])
    with left:
        show_fig(gauge(avg_score, "Average Field Score"), "field_gauge")
    with right:
        kpi_row(
            [
                kpi_card("Average Score", f"{avg_score:.1f}", "/100", "📊", field_color),
                kpi_card("Highest Score", f"{best_score['Performance Score']:.1f}", "", "🥇", C_GOOD, escape(best_score["Well Name"])),
                kpi_card("Lowest Score", f"{worst_score['Performance Score']:.1f}", "", "🔻", C_BAD, escape(worst_score["Well Name"])),
            ]
        )
        st.write("")
        st.markdown(
            f"**Overall Field Performance Status:** {badge(field_status, field_color)}",
            unsafe_allow_html=True,
        )

    section("Field Performance Insights")
    good_n = int(cat_counts.loc[0, "Number of Wells"])
    mod_n = int(cat_counts.loc[1, "Number of Wells"])
    rev_n = int(cat_counts.loc[2, "Number of Wells"])
    spread = best_score["Performance Score"] - worst_score["Performance Score"]
    st.markdown(
        callout(
            "Leaders and laggards",
            f"<b>{escape(best_score['Well Name'])}</b> leads with {best_score['Performance Score']:.1f}/100, "
            f"while <b>{escape(worst_score['Well Name'])}</b> trails with {worst_score['Performance Score']:.1f}/100 "
            f"(spread of {spread:.1f} points).",
            C_BLUE,
            "🏁",
        )
        + callout(
            "Category distribution",
            f"{good_n} Good, {mod_n} Moderate and {rev_n} Needs Review well(s). "
            + (
                "Focus engineering attention on the Needs Review wells first."
                if rev_n
                else "No wells currently fall into the Needs Review category."
            ),
            C_PURPLE,
            "🧩",
        )
        + callout(
            "Field status",
            f"The field is rated <b>{field_status}</b> with an average score of {avg_score:.1f}/100 "
            f"under the {oil_weight}/{water_weight} oil/water weighting.",
            field_color,
            "🏭",
        ),
        unsafe_allow_html=True,
    )

# ---------------------------------------------------------
# TAB 7: REPORTS
# ---------------------------------------------------------
with tabs[6]:
    section("Automated Engineering Reports", "Generated from the currently loaded data, thresholds and scoring weights")

    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    c1, c2 = st.columns(2)

    with c1:
        st.markdown(
            callout(
                "Excel Performance Report",
                "Formatted multi-sheet workbook with filters, frozen headers and colour-coded status:<br>"
                "• Summary KPIs<br>• Production Data<br>• Performance Scores<br>• Water Cut Analysis<br>"
                "• Alert Summary<br>• Well Ranking",
                C_GOOD,
                "📗",
            ),
            unsafe_allow_html=True,
        )
        try:
            excel_bytes = create_excel_report(data, scores_df, alerts_df, ranked, water_cut_report_df, kpi_pairs)
            st.download_button(
                "⬇️ Download Excel Report",
                data=excel_bytes,
                file_name=f"PetroAI_Performance_Report_{stamp}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_excel",
                **STRETCH,
            )
        except Exception as error:
            st.error(f"Could not generate the Excel report: {error}")

    with c2:
        st.markdown(
            callout(
                "PDF Engineering Report",
                "Print-ready engineering report:<br>• Production KPI summary<br>• Well performance ranking<br>"
                "• Engineering alert summary with recommendations<br>• Well-wise production data",
                C_BLUE,
                "📕",
            ),
            unsafe_allow_html=True,
        )
        if REPORTLAB_AVAILABLE:
            try:
                pdf_bytes = create_pdf_report(data, ranked, scores_df, alerts_df, kpi_pairs, field_status)
                st.download_button(
                    "⬇️ Download PDF Report",
                    data=pdf_bytes,
                    file_name=f"PetroAI_Engineering_Report_{stamp}.pdf",
                    mime="application/pdf",
                    key="dl_pdf",
                    **STRETCH,
                )
            except Exception as error:
                st.error(f"Could not generate the PDF report: {error}")
        else:
            st.warning("PDF export needs reportlab. Install it with: pip install reportlab")

    section("Report Preview — Key Figures")
    st.dataframe(pd.DataFrame(kpi_pairs, columns=["Metric", "Value"]), hide_index=True, **STRETCH)

# ---------------------------------------------------------
# TAB 8: ABOUT
# ---------------------------------------------------------
with tabs[7]:
    section("About PetroAI Intelligence Platform")
    st.write(
        "PetroAI is a petroleum engineering analytics prototype for production surveillance, well "
        "performance evaluation, operational screening and automated engineering reporting."
    )
    left, right = st.columns(2)
    with left:
        st.markdown(
            callout(
                "Capabilities",
                "• CSV upload with validation and flexible column names<br>"
                "• Production KPIs, ranking and best/worst wells<br>"
                "• Performance classification and water cut analysis<br>"
                "• Automated insights and well comparison<br>"
                "• Dynamic alerts with engineering recommendations<br>"
                "• Well performance scoring and field status<br>"
                "• Excel and PDF report generation",
                C_BLUE,
                "🧰",
            ),
            unsafe_allow_html=True,
        )
    with right:
        st.markdown(
            callout(
                "CSV format",
                "Required columns: <b>Well Name, Oil Production, Gas Production, Water Production</b>.<br>"
                f"Units: oil and water in {OIL_UNIT}, gas in {GAS_UNIT}.<br>"
                "Water cut is calculated automatically. Use the sidebar to download a sample file.",
                C_TEAL,
                "📋",
            ),
            unsafe_allow_html=True,
        )
    st.warning(
        "PetroAI is a developing prototype. Alert thresholds and performance scores are configurable or "
        "preliminary comparative screening tools. They are not validated industry standards and must not be "
        "the sole basis for operational, safety, production or investment decisions. All findings require "
        "review by qualified personnel."
    )
