import os
from io import BytesIO

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from dash import Dash, dcc, html, Input, Output, State, dash_table, no_update, ctx
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
DATA_FILE = "data set.xlsx"
SHEET_NAME = "Group 4 Environment"

# Load dataset
df_raw = pd.read_excel(DATA_FILE, sheet_name=SHEET_NAME)

# Normalize flexible column headers (supports both space-separated and underscore-separated names)
COLUMN_ALIASES = {
    "record id": "Record_ID",
    "record_id": "Record_ID",
    "date": "Date",
    "monitoring site": "Monitoring_Site",
    "monitoring_site": "Monitoring_Site",
    "temperature c": "Temperature_C",
    "temperature_c": "Temperature_C",
    "humidity percent": "Humidity_Percent",
    "humidity_percent": "Humidity_Percent",
    "pm25 ug m3": "PM25_ug_m3",
    "pm25_ug_m3": "PM25_ug_m3",
    "noise level db": "Noise_Level_dB",
    "noise_level_db": "Noise_Level_dB",
    "water ph": "Water_pH",
    "water_ph": "Water_pH",
    "waste collected kg": "Waste_Collected_kg",
    "waste_collected_kg": "Waste_Collected_kg",
    "air quality category": "Air_Quality_Category",
    "air_quality_category": "Air_Quality_Category",
}

df_raw = df_raw.rename(
    columns={c: COLUMN_ALIASES.get(str(c).strip().lower(), str(c).strip()) for c in df_raw.columns}
)

required_columns = [
    "Record_ID", "Date", "Monitoring_Site", "Temperature_C",
    "Humidity_Percent", "PM25_ug_m3", "Noise_Level_dB",
    "Water_pH", "Waste_Collected_kg", "Air_Quality_Category"
]
missing_columns = [c for c in required_columns if c not in df_raw.columns]
if missing_columns:
    raise ValueError(f"Missing required columns in Excel worksheet: {missing_columns}")

# Audit raw data quality (matches report verification checks)
raw_row_count = len(df_raw)
raw_missing_count = int(df_raw[required_columns].isna().sum().sum())
raw_duplicate_count = int(df_raw.duplicated().sum())

df_clean = df_raw.copy()
df_clean["Date"] = pd.to_datetime(df_clean["Date"], errors="coerce")
invalid_date_count = int(df_clean["Date"].isna().sum())

numeric_columns = [
    "Temperature_C", "Humidity_Percent", "PM25_ug_m3",
    "Noise_Level_dB", "Water_pH", "Waste_Collected_kg"
]
for col in numeric_columns:
    df_clean[col] = pd.to_numeric(df_clean[col], errors="coerce")

df_clean["Monitoring_Site"] = df_clean["Monitoring_Site"].astype(str).str.strip()
df_clean["Air_Quality_Category"] = df_clean["Air_Quality_Category"].astype(str).str.strip()

df_clean = df_clean.drop_duplicates().dropna(subset=["Date"]).copy()
if df_clean.empty:
    raise ValueError("No usable records were found in the worksheet.")

DATA_QUALITY_AUDIT = {
    "raw_rows": raw_row_count,
    "retained_rows": len(df_clean),
    "missing_values": raw_missing_count,
    "duplicate_rows": raw_duplicate_count,
    "invalid_dates": invalid_date_count,
}

site_options = sorted(df_clean["Monitoring_Site"].dropna().unique().tolist())
category_options = sorted(df_clean["Air_Quality_Category"].dropna().unique().tolist())
min_date = df_clean["Date"].min().date()
max_date = df_clean["Date"].max().date()

print(
    f"Loaded {len(df_clean):,} of {raw_row_count:,} records across {len(site_options)} sites "
    f"({min_date} to {max_date}) | Missing values: {raw_missing_count}, Duplicates: {raw_duplicate_count}."
)
# Palette & Okabe-Ito colorblind-safe colors
NAVY = "#071E3D"
DARK_BLUE = "#163A5F"
BLUE = "#0072B2"
PALE_BLUE = "#EFF6FF"
BG_LIGHT = "#F5F8FC"
WHITE = "#FFFFFF"
BORDER = "#DCE3EC"
TEXT = "#1E293B"
MUTED = "#64748B"

OKABE_ITO = [
    "#0072B2",  # Blue
    "#009E73",  # Bluish green
    "#E69F00",  # Orange
    "#56B4E9",  # Sky blue
    "#CC79A7",  # Reddish purple
    "#D55E00",  # Vermillion
    "#F0E442",  # Yellow
    "#000000",  # Black
]

SITE_COLOR_MAP = {s: OKABE_ITO[i % len(OKABE_ITO)] for i, s in enumerate(site_options)}
CATEGORY_COLOR_MAP = {c: OKABE_ITO[i % len(OKABE_ITO)] for i, c in enumerate(category_options)}

DEFAULT_PM25_TARGET = 35.0
DEFAULT_NOISE_TARGET = 70.0
PH_LOW = 6.5
PH_HIGH = 8.5

NUMERIC_META = [
    ("Temperature_C", "Temperature (°C)"),
    ("Humidity_Percent", "Humidity (%)"),
    ("PM25_ug_m3", "PM2.5 (µg/m³)"),
    ("Noise_Level_dB", "Noise (dB)"),
    ("Water_pH", "Water pH"),
    ("Waste_Collected_kg", "Waste (kg)"),
]

TOP_TABS = [
    ("tab-overview", "Overview"),
    ("tab-dashboard", "Dashboard"),
    ("tab-findings", "Findings"),
    ("tab-dataset", "Dataset"),
]


def filter_environmental_data(data, sites=None, categories=None, start_date=None, end_date=None):
    result = data.copy()
    if sites:
        result = result[result["Monitoring_Site"].isin(sites)]
    elif sites is not None and len(sites) == 0:
        return result.iloc[0:0]

    if categories:
        result = result[result["Air_Quality_Category"].isin(categories)]
    elif categories is not None and len(categories) == 0:
        return result.iloc[0:0]

    if start_date is not None:
        result = result[result["Date"] >= pd.to_datetime(start_date)]
    if end_date is not None:
        result = result[result["Date"] < pd.to_datetime(end_date) + pd.Timedelta(days=1)]
    return result


def compute_descriptive_stats(df):
    rows = []
    for col, label in NUMERIC_META:
        s = df[col].dropna()
        if s.empty:
            rows.append({
                "Variable": label,
                "Mean": "—",
                "Median": "—",
                "Minimum": "—",
                "Maximum": "—",
                "Std. dev.": "—",
            })
        else:
            rows.append({
                "Variable": label,
                "Mean": f"{s.mean():.2f}",
                "Median": f"{s.median():.2f}",
                "Minimum": f"{s.min():.2f}",
                "Maximum": f"{s.max():.2f}",
                "Std. dev.": f"{s.std(ddof=1):.2f}" if len(s) > 1 else "0.00",
            })
    return pd.DataFrame(rows)


def compute_frequency_table(df, col, label):
    total = len(df)
    if total == 0:
        return pd.DataFrame(columns=[label, "Records", "Percentage"])
    vc = df[col].value_counts()
    freq = pd.DataFrame({
        label: vc.index.tolist(),
        "Records": vc.values.tolist(),
        "Percentage": [f"{(v / total) * 100:.1f}%" for v in vc.values],
    })
    return freq


def generate_automated_insights(df, pm_th, noise_th):
    if df.empty:
        return [
            "No records available in the current filter selection to generate findings.",
        ]
    insights = []
    # Finding 1: Air-quality category distribution
    cat_counts = df["Air_Quality_Category"].value_counts()
    if not cat_counts.empty:
        top_cat = cat_counts.index[0]
        top_n = int(cat_counts.iloc[0])
        top_pct = (top_n / len(df)) * 100
        breakdown = ", ".join(
            f"{k}: {int(v)} ({(v / len(df)) * 100:.0f}%)" for k, v in cat_counts.items()
        )
        insights.append(
            f"Finding 1 — Air-Quality Category: {breakdown}. '{top_cat}' is the largest category ({top_n} records, {top_pct:.0f}%)."
        )

    # Finding 2: PM2.5 by site
    site_pm = df.groupby("Monitoring_Site")["PM25_ug_m3"].mean().dropna().sort_values(ascending=False)
    if len(site_pm) >= 2:
        insights.append(
            f"Finding 2 — PM2.5 by Site: {site_pm.index[0]} recorded the highest site average PM2.5 ({site_pm.iloc[0]:.2f} µg/m³), "
            f"while {site_pm.index[-1]} had the lowest ({site_pm.iloc[-1]:.2f} µg/m³)."
        )
    elif len(site_pm) == 1:
        insights.append(
            f"Finding 2 — PM2.5 by Site: {site_pm.index[0]} average PM2.5 is {site_pm.iloc[0]:.2f} µg/m³."
        )

    # Finding 3: Noise and waste
    site_noise = df.groupby("Monitoring_Site")["Noise_Level_dB"].mean().dropna().sort_values(ascending=False)
    tot_waste = df["Waste_Collected_kg"].sum()
    if len(site_noise) >= 2:
        insights.append(
            f"Finding 3 — Noise & Waste: {site_noise.index[0]} had the highest average noise ({site_noise.iloc[0]:.2f} dB), "
            f"while {site_noise.index[-1]} had the lowest ({site_noise.iloc[-1]:.2f} dB). Total waste collected is {tot_waste:,.2f} kg."
        )
    elif len(site_noise) == 1:
        insights.append(
            f"Finding 3 — Noise & Waste: {site_noise.index[0]} average noise is {site_noise.iloc[0]:.2f} dB, with total waste collected of {tot_waste:,.2f} kg."
        )

    # Recommendation
    focus_site_pm = site_pm.index[0] if not site_pm.empty else "high-PM2.5 sites"
    focus_site_noise = site_noise.index[0] if not site_noise.empty else "high-noise sites"
    insights.append(
        f"Recommendation: Review {focus_site_pm} PM2.5 readings (threshold: {pm_th:g} µg/m³) and {focus_site_noise} noise readings "
        f"(threshold: {noise_th:g} dB) in detail, prioritize follow-up measurements at these locations, and continue tracking air-quality distributions over time."
    )
    return insights


def style_chart(fig, height=350):
    fig.update_layout(
        template="plotly_white",
        font=dict(family="Inter, Arial, sans-serif", color=TEXT, size=12),
        title_font=dict(size=16, color=NAVY),
        margin=dict(l=46, r=24, t=54, b=44),
        hoverlabel=dict(bgcolor=WHITE, bordercolor=BORDER, font=dict(color=TEXT)),
        height=height,
        paper_bgcolor=WHITE,
        plot_bgcolor=WHITE,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
    )
    return fig


def empty_figure(message="No records match the active filter selection", height=320):
    fig = go.Figure()
    fig.add_annotation(text=message, showarrow=False, font=dict(color=MUTED, size=14))
    return style_chart(fig, height=height)


def horizontal_kpi(title, value_id, subtitle_id, accent_color):
    return html.Div(
        className="ov-kpi-card",
        style={"borderLeft": f"4px solid {accent_color}"},
        children=[
            html.Div(id=value_id, className="ov-kpi-val"),
            html.Div(id=subtitle_id, className="ov-kpi-sub", title=title),
        ],
    )


def side_kpi(label, value_id, accent_color):
    return html.Div(
        className="side-kpi-card",
        style={"borderLeft": f"4px solid {accent_color}"},
        children=[
            html.Div(label, className="side-kpi-label"),
            html.Div(id=value_id, className="side-kpi-val"),
        ],
    )


def explore_card(card_id, icon_text, title, description, accent_color):
    return html.Button(
        id=card_id,
        n_clicks=0,
        className="explore-card",
        children=[
            html.Div(icon_text, className="explore-icon", style={"color": accent_color}),
            html.Div(title, className="explore-title"),
            html.Div(description, className="explore-desc"),
        ],
    )



app = Dash(__name__, title="Environmental Monitoring Dashboard")
server = app.server

app.index_string = """
<!DOCTYPE html>
<html>
<head>
    {%metas%}
    <title>{%title%}</title>
    {%favicon%}
    {%css%}
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <style>
      * { box-sizing: border-box; }
      body {
        margin: 0;
        background: #F5F8FC;
        color: #1E293B;
        font-family: Inter, -apple-system, BlinkMacSystemFont, "Segoe UI", Arial, sans-serif;
      }

      /* Top Header & Navigation */
      .topbar {
        background: #FFFFFF;
        border-bottom: 1px solid #E2E8F0;
        padding: 10px 32px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 16px;
        position: sticky;
        top: 0;
        z-index: 1000;
      }
      .brand-lockup {
        display: flex;
        align-items: center;
        gap: 12px;
      }
      .brand-badge {
        width: 44px;
        height: 44px;
        border-radius: 50%;
        border: 2.5px solid #0072B2;
        display: flex;
        align-items: center;
        justify-content: center;
        background: #FFFFFF;
        box-shadow: inset 0 0 0 2.5px #E0F2FE;
        flex-shrink: 0;
      }
      .brand-kicker {
        font-size: 12px;
        color: #475569;
        font-weight: 600;
      }
      .brand-main {
        font-size: 20px;
        font-weight: 800;
        color: #071E3D;
        line-height: 1.1;
      }
      .top-nav {
        display: flex;
        align-items: center;
        gap: 6px;
        flex-wrap: wrap;
      }
      .top-nav-btn {
        background: transparent;
        border: 1px solid transparent;
        border-radius: 10px;
        padding: 9px 15px;
        font-size: 14px;
        font-weight: 650;
        color: #1E293B;
        cursor: pointer;
        transition: all 0.15s ease;
      }
      .top-nav-btn:hover {
        background: #F1F5F9;
      }
      .top-nav-btn.active {
        background: #E8F2FC;
        border-color: #93C5FD;
        color: #071E3D;
        font-weight: 750;
      }

      /* Dark Navy Sub-Banner */
      .sub-banner {
        background: #071E3D;
        color: #FFFFFF;
        padding: 15px 32px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        flex-wrap: wrap;
        gap: 12px;
      }
      .sub-banner-title {
        font-size: 19px;
        font-weight: 800;
        letter-spacing: -0.2px;
      }
      .sub-banner-right {
        font-size: 13px;
        color: #CBD5E1;
        font-weight: 500;
      }

      /* Main Page Container */
      .page-wrap {
        max-width: 1440px;
        margin: 0 auto;
        padding: 22px 32px 36px;
      }

      /* Overview Cards */
      .welcome-card {
        background: #FFFFFF;
        border: 1px solid #DCE3EC;
        border-top: 3px solid #0072B2;
        border-radius: 12px;
        padding: 24px 28px;
        margin-bottom: 18px;
        box-shadow: 0 2px 8px rgba(7, 30, 61, 0.03);
      }
      .welcome-eyebrow {
        font-size: 11px;
        font-weight: 800;
        letter-spacing: 1.4px;
        color: #0072B2;
        text-transform: uppercase;
        margin-bottom: 6px;
      }
      .welcome-title {
        font-size: 28px;
        font-weight: 800;
        color: #071E3D;
        margin: 0 0 8px;
      }
      .welcome-sub {
        font-size: 14px;
        color: #475569;
        margin: 0;
      }

      .ov-kpi-row {
        display: grid;
        grid-template-columns: repeat(5, minmax(160px, 1fr));
        gap: 14px;
        margin-bottom: 24px;
      }
      .ov-kpi-card {
        background: #FFFFFF;
        border: 1px solid #DCE3EC;
        border-radius: 10px;
        padding: 18px 20px;
        box-shadow: 0 2px 6px rgba(7, 30, 61, 0.03);
      }
      .ov-kpi-val {
        font-size: 26px;
        font-weight: 800;
        color: #071E3D;
        line-height: 1.2;
      }
      .ov-kpi-sub {
        font-size: 12px;
        color: #64748B;
        margin-top: 6px;
      }

      .section-heading {
        font-size: 18px;
        font-weight: 800;
        color: #071E3D;
        margin: 0 0 14px;
      }
      .explore-grid {
        display: grid;
        grid-template-columns: repeat(4, minmax(180px, 1fr));
        gap: 14px;
        margin-bottom: 20px;
      }
      .explore-card {
        background: #FFFFFF;
        border: 1px solid #DCE3EC;
        border-radius: 10px;
        padding: 18px 20px;
        text-align: left;
        cursor: pointer;
        transition: transform 0.15s ease, border-color 0.15s ease, box-shadow 0.15s ease;
        box-shadow: 0 2px 6px rgba(7, 30, 61, 0.03);
      }
      .explore-card:hover {
        transform: translateY(-2px);
        border-color: #0072B2;
        box-shadow: 0 6px 16px rgba(0, 114, 178, 0.1);
      }
      .explore-icon {
        font-size: 18px;
        font-weight: 800;
        margin-bottom: 10px;
      }
      .explore-title {
        font-size: 16px;
        font-weight: 800;
        color: #071E3D;
        margin-bottom: 6px;
      }
      .explore-desc {
        font-size: 13px;
        color: #475569;
        line-height: 1.45;
      }

      /* Dashboard Workspace Top Filter Bar */
      .filter-bar {
        background: #FFFFFF;
        border: 1px solid #DCE3EC;
        border-radius: 10px;
        padding: 14px 18px;
        display: grid;
        grid-template-columns: repeat(4, minmax(160px, 1fr)) auto;
        gap: 14px;
        align-items: end;
        margin-bottom: 10px;
      }
      .filter-field label {
        display: block;
        font-size: 12px;
        font-weight: 700;
        color: #1E293B;
        margin-bottom: 5px;
      }
      .reset-btn {
        background: #071E3D;
        color: #FFFFFF;
        border: none;
        border-radius: 8px;
        padding: 10px 16px;
        font-size: 13px;
        font-weight: 700;
        cursor: pointer;
        height: 38px;
        white-space: nowrap;
      }
      .reset-btn:hover {
        background: #0F2F5C;
      }
      .scope-caption {
        font-size: 13px;
        color: #475569;
        margin-bottom: 14px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 8px;
      }
      .crossfilter-pill {
        background: #FEF3C7;
        color: #92400E;
        border: 1px solid #F59E0B;
        border-radius: 999px;
        padding: 3px 11px;
        font-size: 12px;
        font-weight: 700;
      }

      /* Dashboard Main Split: Left KPI Column + Right Charts */
      .dash-main-grid {
        display: grid;
        grid-template-columns: 230px minmax(0, 1fr);
        gap: 16px;
        align-items: start;
      }
      .side-kpi-stack {
        display: flex;
        flex-direction: column;
        gap: 12px;
      }
      .side-kpi-card {
        background: #FFFFFF;
        border: 1px solid #DCE3EC;
        border-radius: 10px;
        padding: 14px 16px;
      }
      .side-kpi-label {
        font-size: 12px;
        color: #475569;
        font-weight: 600;
        margin-bottom: 4px;
      }
      .side-kpi-val {
        font-size: 24px;
        font-weight: 800;
        color: #071E3D;
      }

      .charts-two-col {
        display: grid;
        grid-template-columns: repeat(2, minmax(0, 1fr));
        gap: 16px;
      }
      .chart-card {
        background: #FFFFFF;
        border: 1px solid #DCE3EC;
        border-radius: 10px;
        padding: 12px 14px;
      }
      .chart-card-wide {
        grid-column: 1 / -1;
      }

      .secondary-grid {
        display: grid;
        grid-template-columns: repeat(2, minmax(0, 1fr));
        gap: 16px;
        margin-top: 16px;
      }

      /* Findings & Dataset Panels */
      .panel-card {
        background: #FFFFFF;
        border: 1px solid #DCE3EC;
        border-radius: 10px;
        padding: 20px 24px;
        margin-bottom: 16px;
      }
      .alert-box {
        padding: 11px 14px;
        border-radius: 8px;
        margin: 8px 0;
        font-size: 13.5px;
        background: #FFFBEB;
        border-left: 4px solid #E69F00;
      }
      .alert-ok {
        background: #ECFDF5;
        border-left-color: #009E73;
      }
      .insight-item {
        padding: 10px 14px;
        border-radius: 8px;
        margin: 8px 0;
        font-size: 13.5px;
        background: #F8FAFC;
        border-left: 4px solid #0072B2;
        color: #1E293B;
        line-height: 1.5;
      }
      .audit-badge-row {
        display: flex;
        flex-wrap: wrap;
        gap: 10px;
        margin-top: 10px;
      }
      .audit-pill {
        background: #EFF6FF;
        color: #071E3D;
        border: 1px solid #BFDBFE;
        border-radius: 8px;
        padding: 6px 12px;
        font-size: 12.5px;
        font-weight: 600;
      }
      .btn-action {
        background: #0072B2;
        color: #FFFFFF;
        border: none;
        border-radius: 8px;
        padding: 10px 16px;
        font-size: 13px;
        font-weight: 700;
        cursor: pointer;
      }
      .btn-green {
        background: #009E73;
      }
      .toolbar-row {
        display: flex;
        gap: 10px;
        flex-wrap: wrap;
        align-items: center;
      }

      @media (max-width: 1100px) {
        .ov-kpi-row { grid-template-columns: repeat(3, minmax(150px, 1fr)); }
        .explore-grid { grid-template-columns: repeat(2, minmax(160px, 1fr)); }
        .filter-bar { grid-template-columns: repeat(2, minmax(160px, 1fr)); }
        .dash-main-grid { grid-template-columns: 1fr; }
        .side-kpi-stack { display: grid; grid-template-columns: repeat(2, minmax(140px, 1fr)); }
      }
      @media (max-width: 720px) {
        .topbar { padding: 10px 16px; }
        .sub-banner, .page-wrap { padding: 14px 16px; }
        .ov-kpi-row, .explore-grid, .filter-bar, .charts-two-col, .secondary-grid, .side-kpi-stack {
          grid-template-columns: 1fr;
        }
      }
    </style>
</head>
<body>
    {%app_entry%}
    <footer>
      {%config%}
      {%scripts%}
      {%renderer%}
    </footer>
</body>
</html>
"""

app.layout = html.Div([
    dcc.Store(id="active-tab-store", data="tab-overview"),
    dcc.Store(id="clicked-site-store", data=None),
    dcc.Store(id="pm25-threshold-store", data=DEFAULT_PM25_TARGET),
    dcc.Store(id="noise-threshold-store", data=DEFAULT_NOISE_TARGET),

    # Top Header Bar with Navigation Tabs
    html.Header(className="topbar", children=[
        html.Div(className="brand-lockup", children=[
            html.Div(
                className="brand-badge",
                children=[
                    html.Img(
                        src=(
                            "data:image/svg+xml;utf8,"
                            "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 40'>"
                            "<circle cx='20' cy='20' r='16' fill='none' stroke='%230072B2' stroke-width='2.2'/>"
                            "<path d='M20 9 C13 13, 12 21, 18 25 C22 27.5, 28 24, 28 16 C28 12, 24 9.5, 20 9 Z' fill='%23009E73'/>"
                            "<path d='M16 26 Q20 20 25 14' fill='none' stroke='%23FFFFFF' stroke-width='1.8' stroke-linecap='round'/>"
                            "<path d='M11 29 Q15.5 26.5 20 29 T29 29' fill='none' stroke='%230072B2' stroke-width='2' stroke-linecap='round'/>"
                            "</svg>"
                        ),
                        alt="Environmental Monitoring Logo",
                        style={"width": "34px", "height": "34px", "display": "block"},
                    )
                ],
            ),
            html.Div([
                html.Div("Environmental Monitoring", className="brand-kicker"),
                html.Div("Debre Berhan University • Group 4 Data Science", className="brand-main"),
            ]),
        ]),
        html.Nav(className="top-nav", children=[
            html.Button(label, id=tab_id, n_clicks=0, className="top-nav-btn")
            for tab_id, label in TOP_TABS
        ]),
    ]),

    # Dark Navy Sub-Header Banner
    html.Div(className="sub-banner", children=[
        html.Div("Environmental Monitoring Performance", className="sub-banner-title"),
        html.Div("Okabe–Ito accessible palette • Interactive site cross-filtering", className="sub-banner-right"),
    ]),

    html.Main(className="page-wrap", children=[

        # ==================== VIEW 1: OVERVIEW ====================
        html.Div(id="view-overview", children=[
            html.Div(className="welcome-card", children=[
                html.Div("WELCOME", className="welcome-eyebrow"),
                html.H1("Environmental Monitoring Overview", className="welcome-title"),
                html.P(
                    "Interactive summary of environmental monitoring records, site coverage, PM2.5, noise, and observation period. Use the menu above or cards below to move between pages.",
                    className="welcome-sub",
                ),
            ]),

            html.Div(className="ov-kpi-row", children=[
                horizontal_kpi("Total records", "ov-kpi-records", "ov-kpi-records-sub", OKABE_ITO[0]),
                horizontal_kpi("Monitoring sites", "ov-kpi-sites", "ov-kpi-sites-sub", OKABE_ITO[3]),
                horizontal_kpi("Average PM2.5", "ov-kpi-pm25", "ov-kpi-pm25-sub", OKABE_ITO[2]),
                horizontal_kpi("Average noise", "ov-kpi-noise", "ov-kpi-noise-sub", OKABE_ITO[1]),
                horizontal_kpi("Observation period", "ov-kpi-period", "ov-kpi-period-sub", OKABE_ITO[4]),
            ]),

            html.H2("Explore the dashboard", className="section-heading"),
            html.Div(className="explore-grid", children=[
                explore_card(
                    "card-go-dashboard", "▦", "Dashboard",
                    "KPIs, interactive filters, click-to-filter charts and targets.",
                    OKABE_ITO[0]
                ),
                explore_card(
                    "card-go-findings", "✦", "Findings",
                    "Descriptive statistics, frequency tables, screening alerts and recommendations.",
                    OKABE_ITO[4]
                ),
                explore_card(
                    "card-go-dataset", "☰", "Dataset",
                    "Filterable records table, CSV download and full PDF report export.",
                    OKABE_ITO[1]
                ),
                explore_card(
                    "card-go-about", "ⓘ", "About & Quality Audit",
                    "Data quality verification, Okabe–Ito colorblind-safe design and methodology.",
                    OKABE_ITO[3]
                ),
            ]),

            html.Div(id="about-panel", className="panel-card", style={"display": "none"}, children=[
                html.H3("About, Data Quality Audit & Accessibility Design", style={"marginTop": 0, "color": NAVY}),
                html.P(
                    "Charts use the Okabe–Ito color-vision-accessible palette paired with direct labels, distinct markers, and legends so categories remain distinguishable without relying on color alone.",
                    style={"fontSize": "13.5px", "color": "#475569", "marginBottom": "8px"},
                ),
                html.P(
                    "Tip: On the Dashboard tab, click any bar in 'Records by monitoring site' or any bubble in 'Sites: PM2.5 vs noise level' to cross-filter the workspace to that site.",
                    style={"fontSize": "13.5px", "color": "#475569", "marginBottom": "10px"},
                ),
                html.Div(className="audit-badge-row", children=[
                    html.Span(f"Raw rows: {DATA_QUALITY_AUDIT['raw_rows']:,}", className="audit-pill"),
                    html.Span(f"Retained rows: {DATA_QUALITY_AUDIT['retained_rows']:,}", className="audit-pill"),
                    html.Span(f"Missing values: {DATA_QUALITY_AUDIT['missing_values']:,}", className="audit-pill"),
                    html.Span(f"Duplicate rows: {DATA_QUALITY_AUDIT['duplicate_rows']:,}", className="audit-pill"),
                    html.Span(f"Invalid dates: {DATA_QUALITY_AUDIT['invalid_dates']:,}", className="audit-pill"),
                ]),
            ]),
        ]),

        # ==================== VIEW 2: DASHBOARD ====================
        html.Div(id="view-dashboard", style={"display": "none"}, children=[
            # Top Horizontal Filter Bar + Reset Button
            html.Div(className="filter-bar", children=[
                html.Div(className="filter-field", children=[
                    html.Label("Monitoring site"),
                    dcc.Dropdown(
                        id="site-filter",
                        options=[{"label": s, "value": s} for s in site_options],
                        value=site_options,
                        multi=True,
                        placeholder="Choose sites",
                    ),
                ]),
                html.Div(className="filter-field", children=[
                    html.Label("Air quality category"),
                    dcc.Dropdown(
                        id="quality-filter",
                        options=[{"label": c, "value": c} for c in category_options],
                        value=category_options,
                        multi=True,
                        placeholder="Choose categories",
                    ),
                ]),
                html.Div(className="filter-field", children=[
                    html.Label("Date range"),
                    dcc.DatePickerRange(
                        id="date-filter",
                        min_date_allowed=min_date,
                        max_date_allowed=max_date,
                        start_date=min_date,
                        end_date=max_date,
                        display_format="DD MMM YYYY",
                        minimum_nights=0,
                    ),
                ]),
                html.Div(className="filter-field", children=[
                    html.Label(id="pm25-slider-label"),
                    dcc.Slider(
                        id="pm25-target-slider",
                        min=10,
                        max=100,
                        step=5,
                        value=DEFAULT_PM25_TARGET,
                        marks={15: "15", 35: "35", 65: "65", 100: "100"},
                    ),
                ]),
                html.Button("Reset filters", id="reset-filters-btn", n_clicks=0, className="reset-btn"),
            ]),

            html.Div(className="scope-caption", children=[
                html.Span(id="showing-records-text"),
                html.Div(style={"display": "flex", "gap": "8px", "alignItems": "center"}, children=[
                    html.Span(id="crossfilter-badge", className="crossfilter-pill", style={"display": "none"}),
                    html.Button(
                        "Clear site click",
                        id="clear-crossfilter-btn",
                        n_clicks=0,
                        style={"display": "none", "border": "1px solid #CBD5E1", "background": WHITE,
                               "borderRadius": "6px", "padding": "3px 9px", "fontSize": "11.5px",
                               "fontWeight": "700", "cursor": "pointer"},
                    ),
                ]),
            ]),

            # Left KPI Stack + Main Two-Chart Stage
            html.Div(className="dash-main-grid", children=[
                html.Div(className="side-kpi-stack", children=[
                    side_kpi("Total records", "dash-kpi-records", OKABE_ITO[0]),
                    side_kpi("Average PM2.5 (µg/m³)", "dash-kpi-pm25", OKABE_ITO[2]),
                    side_kpi("Average noise (dB)", "dash-kpi-noise", OKABE_ITO[1]),
                    side_kpi("Average temperature (°C)", "dash-kpi-temp", OKABE_ITO[3]),
                    side_kpi("Total waste (kg)", "dash-kpi-waste", OKABE_ITO[4]),
                ]),

                html.Div(className="charts-two-col", children=[
                    html.Div(className="chart-card", children=[
                        dcc.Graph(id="site-scatter-chart", config={"displaylogo": False}),
                    ]),
                    html.Div(className="chart-card", children=[
                        dcc.Graph(id="records-by-site-chart", config={"displaylogo": False}),
                    ]),
                    html.Div(className="chart-card chart-card-wide", children=[
                        dcc.Graph(id="trend-pm25-chart", config={"displaylogo": False}),
                    ]),
                ]),
            ]),

            # Additional Interactive Analytics Below Fold
            html.Div(className="secondary-grid", children=[
                html.Div(className="chart-card", children=[
                    dcc.Graph(id="air-category-chart", config={"displaylogo": False}),
                ]),
                html.Div(className="chart-card", children=[
                    dcc.Graph(id="ph-boxplot-chart", config={"displaylogo": False}),
                ]),
                html.Div(className="chart-card", children=[
                    dcc.Graph(id="humidity-trend-chart", config={"displaylogo": False}),
                ]),
                html.Div(className="chart-card", children=[
                    dcc.Graph(id="correlation-heatmap-chart", config={"displaylogo": False}),
                ]),
            ]),
        ]),

        # ==================== VIEW 3: FINDINGS ====================
        html.Div(id="view-findings", style={"display": "none"}, children=[
            html.Div(className="panel-card", children=[
                html.H2("Screening Alerts & Thresholds", style={"marginTop": 0, "color": NAVY}),
                html.P(
                    "Configurable screening indicators for review only—not official regulatory limits. PM2.5 threshold stays synced with the Dashboard slider.",
                    style={"fontSize": "13px", "color": MUTED},
                ),
                html.Div(className="toolbar-row", style={"marginBottom": "14px"}, children=[
                    html.Div([
                        html.Label("PM2.5 alert threshold (µg/m³)", style={"display": "block", "fontSize": "12px", "fontWeight": "700"}),
                        dcc.Input(id="pm25-threshold-input", type="number", min=0, step=1,
                                  value=DEFAULT_PM25_TARGET, style={"padding": "8px 10px", "width": "150px", "borderRadius": "8px", "border": f"1px solid {BORDER}"}),
                    ]),
                    html.Div([
                        html.Label("Noise alert threshold (dB)", style={"display": "block", "fontSize": "12px", "fontWeight": "700"}),
                        dcc.Input(id="noise-threshold-input", type="number", min=0, step=1,
                                  value=DEFAULT_NOISE_TARGET, style={"padding": "8px 10px", "width": "150px", "borderRadius": "8px", "border": f"1px solid {BORDER}"}),
                    ]),
                ]),
                html.Div(id="findings-alerts-container"),
            ]),

            html.Div(className="panel-card", children=[
                html.H2("Key Findings & Recommendations", style={"marginTop": 0, "color": NAVY}),
                html.Div(id="findings-summary-container"),
            ]),

            html.Div(className="panel-card", children=[
                html.H2("Descriptive Statistics (Active Filter Scope)", style={"marginTop": 0, "color": NAVY}),
                dash_table.DataTable(
                    id="descriptive-stats-table",
                    columns=[{"name": c, "id": c} for c in ["Variable", "Mean", "Median", "Minimum", "Maximum", "Std. dev."]],
                    data=[],
                    style_table={"overflowX": "auto"},
                    style_header={"backgroundColor": NAVY, "color": WHITE, "fontWeight": "700", "border": "none"},
                    style_cell={"padding": "10px", "textAlign": "left", "fontSize": "12.5px", "border": f"1px solid {BORDER}"},
                    style_data_conditional=[{"if": {"row_index": "odd"}, "backgroundColor": PALE_BLUE}],
                ),
            ]),

            html.Div(className="secondary-grid", children=[
                html.Div(className="panel-card", style={"marginBottom": 0}, children=[
                    html.H3("Monitoring Site Frequency", style={"marginTop": 0, "color": NAVY}),
                    dash_table.DataTable(
                        id="site-frequency-table",
                        columns=[{"name": c, "id": c} for c in ["Monitoring site", "Records", "Percentage"]],
                        data=[],
                        style_table={"overflowX": "auto"},
                        style_header={"backgroundColor": NAVY, "color": WHITE, "fontWeight": "700", "border": "none"},
                        style_cell={"padding": "10px", "textAlign": "left", "fontSize": "12.5px", "border": f"1px solid {BORDER}"},
                        style_data_conditional=[{"if": {"row_index": "odd"}, "backgroundColor": PALE_BLUE}],
                    ),
                ]),
                html.Div(className="panel-card", style={"marginBottom": 0}, children=[
                    html.H3("Air-Quality Category Frequency", style={"marginTop": 0, "color": NAVY}),
                    dash_table.DataTable(
                        id="category-frequency-table",
                        columns=[{"name": c, "id": c} for c in ["Air-quality category", "Records", "Percentage"]],
                        data=[],
                        style_table={"overflowX": "auto"},
                        style_header={"backgroundColor": NAVY, "color": WHITE, "fontWeight": "700", "border": "none"},
                        style_cell={"padding": "10px", "textAlign": "left", "fontSize": "12.5px", "border": f"1px solid {BORDER}"},
                        style_data_conditional=[{"if": {"row_index": "odd"}, "backgroundColor": PALE_BLUE}],
                    ),
                ]),
            ]),
        ]),

        # ==================== VIEW 4: DATASET ====================
        html.Div(id="view-dataset", style={"display": "none"}, children=[
            html.Div(className="panel-card", children=[
                html.Div(style={"display": "flex", "justifyContent": "space-between", "alignItems": "center", "flexWrap": "wrap", "gap": "12px", "marginBottom": "14px"}, children=[
                    html.H2("Filtered Environmental Records & Exports", style={"margin": 0, "color": NAVY}),
                    html.Div(className="toolbar-row", children=[
                        html.Button("Download filtered CSV", id="btn-export-csv", n_clicks=0, className="btn-action btn-green"),
                        html.Button("Generate full PDF report", id="btn-export-pdf", n_clicks=0, className="btn-action"),
                        dcc.Download(id="download-csv"),
                        dcc.Download(id="download-pdf"),
                    ]),
                ]),
                dash_table.DataTable(
                    id="records-table",
                    columns=[{"name": c, "id": c} for c in df_clean.columns],
                    data=[],
                    page_size=12,
                    page_action="native",
                    sort_action="native",
                    filter_action="native",
                    style_table={"overflowX": "auto"},
                    style_header={"backgroundColor": NAVY, "color": WHITE, "fontWeight": "700", "border": "none"},
                    style_cell={"padding": "10px", "textAlign": "left", "minWidth": "105px",
                                "fontSize": "12.5px", "border": f"1px solid {BORDER}"},
                    style_data_conditional=[
                        {"if": {"row_index": "odd"}, "backgroundColor": PALE_BLUE},
                    ],
                ),
            ]),
        ]),
    ]),
])

# --- TOP TAB & EXPLORE CARD NAVIGATION ---
@app.callback(
    Output("active-tab-store", "data"),
    [Input(t_id, "n_clicks") for t_id, _ in TOP_TABS],
    Input("card-go-dashboard", "n_clicks"),
    Input("card-go-findings", "n_clicks"),
    Input("card-go-dataset", "n_clicks"),
    Input("card-go-about", "n_clicks"),
    State("active-tab-store", "data"),
    prevent_initial_call=True,
)
def handle_navigation(*args):
    trig = ctx.triggered_id
    mapping = {
        "tab-overview": "tab-overview",
        "tab-dashboard": "tab-dashboard",
        "tab-findings": "tab-findings",
        "tab-dataset": "tab-dataset",
        "card-go-dashboard": "tab-dashboard",
        "card-go-findings": "tab-findings",
        "card-go-dataset": "tab-dataset",
        "card-go-about": "tab-overview",
    }
    return mapping.get(trig, args[-1])


@app.callback(
    Output("view-overview", "style"),
    Output("view-dashboard", "style"),
    Output("view-findings", "style"),
    Output("view-dataset", "style"),
    Output("about-panel", "style"),
    [Output(t_id, "className") for t_id, _ in TOP_TABS],
    Input("active-tab-store", "data"),
    Input("card-go-about", "n_clicks"),
)
def render_views(active_tab, about_clicks):
    trig = ctx.triggered_id
    show_about = {"display": "block"} if (trig == "card-go-about" and (about_clicks or 0) % 2 == 1) else {"display": "none"}
    if trig != "card-go-about":
        show_about = {"display": "none"}

    view_styles = [
        {"display": "block"} if active_tab == "tab-overview" else {"display": "none"},
        {"display": "block"} if active_tab == "tab-dashboard" else {"display": "none"},
        {"display": "block"} if active_tab == "tab-findings" else {"display": "none"},
        {"display": "block"} if active_tab == "tab-dataset" else {"display": "none"},
        show_about,
    ]
    nav_classes = [
        "top-nav-btn active" if t_id == active_tab else "top-nav-btn"
        for t_id, _ in TOP_TABS
    ]
    return (*view_styles, *nav_classes)


# --- SYNCHRONIZE PM2.5 TARGET SLIDER & FINDINGS INPUT ---
@app.callback(
    Output("pm25-threshold-store", "data"),
    Output("pm25-target-slider", "value"),
    Output("pm25-threshold-input", "value"),
    Input("pm25-target-slider", "value"),
    Input("pm25-threshold-input", "value"),
    Input("reset-filters-btn", "n_clicks"),
    State("pm25-threshold-store", "data"),
    prevent_initial_call=True,
)
def sync_pm25_threshold(slider_val, input_val, reset_clicks, current_val):
    trig = ctx.triggered_id
    if trig == "reset-filters-btn":
        val = DEFAULT_PM25_TARGET
    elif trig == "pm25-target-slider" and slider_val is not None:
        val = float(slider_val)
    elif trig == "pm25-threshold-input" and input_val is not None:
        val = float(input_val)
    else:
        return no_update, no_update, no_update

    slider_pos = min(100, max(10, val))
    return val, slider_pos, val


# --- CHART CLICK CROSS-FILTERING BY SITE ---
@app.callback(
    Output("clicked-site-store", "data"),
    Input("records-by-site-chart", "clickData"),
    Input("site-scatter-chart", "clickData"),
    Input("clear-crossfilter-btn", "n_clicks"),
    Input("reset-filters-btn", "n_clicks"),
    State("clicked-site-store", "data"),
    prevent_initial_call=True,
)
def update_clicked_site(bar_click, scatter_click, clear_clicks, reset_clicks, current_site):
    trig = ctx.triggered_id
    if trig in ("clear-crossfilter-btn", "reset-filters-btn"):
        return None
    click_obj = bar_click if trig == "records-by-site-chart" else scatter_click
    if click_obj and "points" in click_obj and click_obj["points"]:
        clicked_val = (
            click_obj["points"][0].get("y")
            if trig == "records-by-site-chart"
            else click_obj["points"][0].get("customdata", [None])[0]
        )
        if not clicked_val or clicked_val == current_site:
            return None
        return clicked_val
    return current_site


# --- RESET FILTERS ---
@app.callback(
    Output("site-filter", "value"),
    Output("quality-filter", "value"),
    Output("date-filter", "start_date"),
    Output("date-filter", "end_date"),
    Output("noise-threshold-input", "value"),
    Input("reset-filters-btn", "n_clicks"),
    prevent_initial_call=True,
)
def reset_all_filters(_):
    return site_options, category_options, min_date, max_date, DEFAULT_NOISE_TARGET


# --- MAIN DATA & VISUALIZATION UPDATE ---
@app.callback(
    Output("ov-kpi-records", "children"),
    Output("ov-kpi-records-sub", "children"),
    Output("ov-kpi-sites", "children"),
    Output("ov-kpi-sites-sub", "children"),
    Output("ov-kpi-pm25", "children"),
    Output("ov-kpi-pm25-sub", "children"),
    Output("ov-kpi-noise", "children"),
    Output("ov-kpi-noise-sub", "children"),
    Output("ov-kpi-period", "children"),
    Output("ov-kpi-period-sub", "children"),
    Output("pm25-slider-label", "children"),
    Output("showing-records-text", "children"),
    Output("crossfilter-badge", "children"),
    Output("crossfilter-badge", "style"),
    Output("clear-crossfilter-btn", "style"),
    Output("dash-kpi-records", "children"),
    Output("dash-kpi-pm25", "children"),
    Output("dash-kpi-noise", "children"),
    Output("dash-kpi-temp", "children"),
    Output("dash-kpi-waste", "children"),
    Output("site-scatter-chart", "figure"),
    Output("records-by-site-chart", "figure"),
    Output("trend-pm25-chart", "figure"),
    Output("air-category-chart", "figure"),
    Output("ph-boxplot-chart", "figure"),
    Output("humidity-trend-chart", "figure"),
    Output("correlation-heatmap-chart", "figure"),
    Output("records-table", "data"),
    Output("findings-alerts-container", "children"),
    Output("findings-summary-container", "children"),
    Output("descriptive-stats-table", "data"),
    Output("site-frequency-table", "data"),
    Output("category-frequency-table", "data"),
    Input("site-filter", "value"),
    Input("quality-filter", "value"),
    Input("date-filter", "start_date"),
    Input("date-filter", "end_date"),
    Input("pm25-threshold-store", "data"),
    Input("clicked-site-store", "data"),
    Input("noise-threshold-input", "value"),
)
def update_all(sites, categories, start_date, end_date, pm_target, clicked_site, noise_alert_th):
    base_df = filter_environmental_data(df_clean, sites, categories, start_date, end_date)
    work_df = base_df[base_df["Monitoring_Site"] == clicked_site] if clicked_site else base_df

    pm_target_val = float(pm_target if pm_target is not None else DEFAULT_PM25_TARGET)
    noise_target_val = float(noise_alert_th if noise_alert_th is not None else DEFAULT_NOISE_TARGET)
    slider_lbl = f"Parameter: PM2.5 target ({pm_target_val:g} µg/m³)"

    d_start_str = pd.to_datetime(start_date).strftime("%b %Y") if start_date else min_date.strftime("%b %Y")
    d_end_str = pd.to_datetime(end_date).strftime("%b %Y") if end_date else max_date.strftime("%b %Y")
    period_label = d_start_str if d_start_str == d_end_str else f"{d_start_str} - {d_end_str}"

    badge_style = {"display": "inline-block"} if clicked_site else {"display": "none"}
    clear_btn_style = {"display": "inline-block"} if clicked_site else {"display": "none"}
    badge_text = f"Site focus: {clicked_site}" if clicked_site else ""

    if work_df.empty:
        emp = empty_figure()
        empty_insights = [html.Div("No records match the active filter selection.", className="insight-item")]
        return (
            "0", "Total records",
            "0", "Monitoring sites",
            "—", "Average PM2.5 (µg/m³)",
            "—", "Average noise (dB)",
            period_label, "Observation period",
            slider_lbl,
            f"Showing 0 of {len(df_clean):,} records.",
            badge_text, badge_style, clear_btn_style,
            "0", "—", "—", "—", "—",
            emp, emp, emp, emp, emp, emp, emp,
            [],
            [html.Div("No records available for alert screening.", className="alert-box")],
            empty_insights,
            [], [], [],
        )

    n_rec = len(work_df)
    n_sites = work_df["Monitoring_Site"].nunique()
    avg_pm = work_df["PM25_ug_m3"].mean()
    avg_noise = work_df["Noise_Level_dB"].mean()
    avg_temp = work_df["Temperature_C"].mean()
    tot_waste = work_df["Waste_Collected_kg"].sum()

    # 1. Bubble / Scatter: Site PM2.5 vs Noise (bubble size = total waste)
    site_agg = work_df.groupby("Monitoring_Site", as_index=False).agg(
        PM25=("PM25_ug_m3", "mean"),
        Noise=("Noise_Level_dB", "mean"),
        Waste=("Waste_Collected_kg", "sum"),
        Records=("Record_ID", "count"),
    )
    fig_scatter = go.Figure()
    for _, r in site_agg.iterrows():
        s_name = r["Monitoring_Site"]
        fig_scatter.add_trace(go.Scatter(
            x=[r["PM25"]],
            y=[r["Noise"]],
            mode="markers+text",
            name=s_name,
            text=[s_name],
            textposition="top center",
            customdata=[[s_name]],
            marker=dict(
                size=max(18, min(52, float(r["Waste"]) / max(1.0, float(site_agg["Waste"].max())) * 48)),
                color=SITE_COLOR_MAP.get(s_name, OKABE_ITO[0]),
                opacity=0.85,
                line=dict(color=WHITE, width=1.5),
            ),
            hovertemplate=(
                f"<b>{s_name}</b><br>"
                f"Avg PM2.5: {r['PM25']:.1f} µg/m³<br>"
                f"Avg Noise: {r['Noise']:.1f} dB<br>"
                f"Waste: {r['Waste']:.1f} kg<br>"
                f"Records: {int(r['Records'])}"
                "<extra></extra>"
            ),
        ))
    fig_scatter.add_vline(
        x=pm_target_val, line_dash="dash", line_color="#64748B",
        annotation_text=f"target {pm_target_val:g} µg/m³", annotation_position="top right"
    )
    fig_scatter.update_layout(
        title="Sites: PM2.5 vs noise level (click point to filter)",
        xaxis_title="Average PM2.5 (µg/m³)",
        yaxis_title="Average noise (dB)",
        showlegend=False,
    )
    style_chart(fig_scatter, height=340)

    # 2. Horizontal Bar: Records by Site (Okabe-Ito colors + direct count labels)
    site_counts = work_df.groupby("Monitoring_Site", as_index=False)["Record_ID"].count().sort_values("Record_ID", ascending=True)
    bar_colors = [SITE_COLOR_MAP.get(s, OKABE_ITO[0]) for s in site_counts["Monitoring_Site"]]
    fig_hbar = go.Figure(go.Bar(
        x=site_counts["Record_ID"],
        y=site_counts["Monitoring_Site"],
        orientation="h",
        marker=dict(color=bar_colors),
        text=site_counts["Record_ID"],
        textposition="outside",
        hovertemplate="<b>%{y}</b><br>Records: %{x}<extra></extra>",
    ))
    fig_hbar.update_layout(
        title="Records by monitoring site (click bar to filter)",
        xaxis_title="Records",
        yaxis_title="",
    )
    style_chart(fig_hbar, height=340)

    # 3. Wide Trend Line: Daily PM2.5 vs Target Line
    daily_pm = work_df.groupby("Date", as_index=False)["PM25_ug_m3"].mean().sort_values("Date")
    fig_trend = go.Figure()
    fig_trend.add_trace(go.Scatter(
        x=daily_pm["Date"],
        y=daily_pm["PM25_ug_m3"],
        mode="lines+markers",
        name="Average PM2.5 (µg/m³)",
        line=dict(color=OKABE_ITO[0], width=2.8),
        marker=dict(size=6, color=OKABE_ITO[0]),
    ))
    fig_trend.add_hline(
        y=pm_target_val,
        line_dash="dash",
        line_color=OKABE_ITO[5],
        annotation_text=f"Target: {pm_target_val:g} µg/m³",
        annotation_position="top left",
    )
    fig_trend.update_layout(
        title="PM2.5 trend over time vs target threshold",
        xaxis_title="Date",
        yaxis_title="PM2.5 (µg/m³)",
    )
    style_chart(fig_trend, height=310)

    # 4. Air Quality Category Distribution
    cat_df = work_df["Air_Quality_Category"].value_counts().rename_axis("Category").reset_index(name="Records")
    fig_cat = px.bar(
        cat_df, x="Category", y="Records", color="Category",
        color_discrete_map=CATEGORY_COLOR_MAP, text_auto=True,
        title="Air quality category breakdown",
    )
    style_chart(fig_cat, height=310)

    # 5. Water pH by Site
    fig_ph = px.box(
        work_df, x="Monitoring_Site", y="Water_pH", color="Monitoring_Site",
        color_discrete_map=SITE_COLOR_MAP,
        title="Water pH distribution by site",
        labels={"Water_pH": "Water pH", "Monitoring_Site": "Site"},
    )
    fig_ph.update_layout(showlegend=False)
    style_chart(fig_ph, height=310)

    # 6. Humidity Trend
    daily_hum = work_df.groupby("Date", as_index=False)["Humidity_Percent"].mean().sort_values("Date")
    fig_hum = px.line(
        daily_hum, x="Date", y="Humidity_Percent", markers=True,
        title="Humidity trend over time (%)",
        labels={"Humidity_Percent": "Humidity (%)"},
    )
    fig_hum.update_traces(line=dict(color=OKABE_ITO[1], width=2.5))
    style_chart(fig_hum, height=310)

    # 7. Correlation Heatmap
    corr_cols = ["Temperature_C", "Humidity_Percent", "PM25_ug_m3", "Noise_Level_dB", "Water_pH", "Waste_Collected_kg"]
    fig_corr = px.imshow(
        work_df[corr_cols].corr(), text_auto=".2f",
        color_continuous_scale="RdBu", zmin=-1, zmax=1, aspect="auto",
        title="Environmental variable correlations",
    )
    style_chart(fig_corr, height=310)

    # Table rows
    tbl_df = work_df.copy()
    tbl_df["Date"] = tbl_df["Date"].dt.strftime("%Y-%m-%d")
    tbl_df = tbl_df.astype(object).where(pd.notna(tbl_df), None)

    # Alerts for Findings tab
    alerts = []
    hit_pm = work_df[work_df["PM25_ug_m3"] > pm_target_val]
    if not hit_pm.empty:
        alerts.append(html.Div(
            f"PM2.5 flag: {len(hit_pm)} record(s) exceed {pm_target_val:g} µg/m³ (peak: {hit_pm['PM25_ug_m3'].max():.1f} µg/m³).",
            className="alert-box",
        ))
    hit_n = work_df[work_df["Noise_Level_dB"] > noise_target_val]
    if not hit_n.empty:
        alerts.append(html.Div(
            f"Noise flag: {len(hit_n)} record(s) exceed {noise_target_val:g} dB (peak: {hit_n['Noise_Level_dB'].max():.1f} dB).",
            className="alert-box",
        ))
    ph_flag = work_df[(work_df["Water_pH"] < PH_LOW) | (work_df["Water_pH"] > PH_HIGH)]
    if not ph_flag.empty:
        alerts.append(html.Div(
            f"Water pH flag: {len(ph_flag)} record(s) outside {PH_LOW:g}–{PH_HIGH:g}.",
            className="alert-box",
        ))
    if not alerts:
        alerts.append(html.Div(
            "All records in the current view are within configured screening thresholds.",
            className="alert-box alert-ok",
        ))

    # Automated Insights, Descriptive Stats & Frequency Tables
    insights_ui = [
        html.Div(txt, className="insight-item")
        for txt in generate_automated_insights(work_df, pm_target_val, noise_target_val)
    ]
    desc_df = compute_descriptive_stats(work_df)
    site_freq_df = compute_frequency_table(work_df, "Monitoring_Site", "Monitoring site")
    cat_freq_df = compute_frequency_table(work_df, "Air_Quality_Category", "Air-quality category")

    return (
        f"{n_rec:,}", "Total records",
        f"{n_sites:,}", "Monitoring sites",
        f"{avg_pm:.2f}", "Average PM2.5 (µg/m³)",
        f"{avg_noise:.2f}", "Average noise (dB)",
        period_label, "Observation period",
        slider_lbl,
        f"Showing {n_rec:,} of {len(df_clean):,} records.",
        badge_text, badge_style, clear_btn_style,
        f"{n_rec:,}",
        f"{avg_pm:.2f}",
        f"{avg_noise:.2f}",
        f"{avg_temp:.2f}",
        f"{tot_waste:,.2f}",
        fig_scatter, fig_hbar, fig_trend, fig_cat, fig_ph, fig_hum, fig_corr,
        tbl_df.to_dict("records"),
        alerts,
        insights_ui,
        desc_df.to_dict("records"),
        site_freq_df.to_dict("records"),
        cat_freq_df.to_dict("records"),
    )


# --- CSV EXPORT ---
@app.callback(
    Output("download-csv", "data"),
    Input("btn-export-csv", "n_clicks"),
    State("site-filter", "value"),
    State("quality-filter", "value"),
    State("date-filter", "start_date"),
    State("date-filter", "end_date"),
    State("clicked-site-store", "data"),
    prevent_initial_call=True,
)
def export_csv(_, sites, categories, start_date, end_date, clicked_site):
    df_out = filter_environmental_data(df_clean, sites, categories, start_date, end_date)
    if clicked_site:
        df_out = df_out[df_out["Monitoring_Site"] == clicked_site]
    return dcc.send_data_frame(df_out.to_csv, "Filtered_Environmental_Data.csv", index=False)


# --- FULL ANALYTICAL PDF REPORT EXPORT (ALIGNED WITH GROUP 4 REPORT) ---
@app.callback(
    Output("download-pdf", "data"),
    Input("btn-export-pdf", "n_clicks"),
    State("site-filter", "value"),
    State("quality-filter", "value"),
    State("date-filter", "start_date"),
    State("date-filter", "end_date"),
    State("clicked-site-store", "data"),
    State("pm25-threshold-store", "data"),
    State("noise-threshold-input", "value"),
    prevent_initial_call=True,
)
def export_pdf(_, sites, categories, start_date, end_date, clicked_site, pm_target, noise_th):
    df_out = filter_environmental_data(df_clean, sites, categories, start_date, end_date)
    if clicked_site:
        df_out = df_out[df_out["Monitoring_Site"] == clicked_site]
    if df_out.empty:
        return no_update

    pm_val = float(pm_target if pm_target is not None else DEFAULT_PM25_TARGET)
    noise_val = float(noise_th if noise_th is not None else DEFAULT_NOISE_TARGET)

    buf = BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), rightMargin=28, leftMargin=28, topMargin=28, bottomMargin=28)
    styles = getSampleStyleSheet()

    def styled_table(data_rows, col_widths):
        t = Table(data_rows, colWidths=col_widths)
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor(BORDER)),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor(PALE_BLUE)]),
            ("PADDING", (0, 0), (-1, -1), 6),
            ("FONTSIZE", (0, 0), (-1, -1), 9.5),
        ]))
        return t

    d_min = df_out["Date"].min().strftime("%d %b %Y")
    d_max = df_out["Date"].max().strftime("%d %b %Y")
    scope_note = f"Site focus: {clicked_site}" if clicked_site else "All selected sites"

    story = [
        Paragraph("Debre Berhan University • Department of Data Science (DaSc-3031)", styles["Normal"]),
        Paragraph("Environmental Monitoring Performance Report — Group 4", styles["Title"]),
        Spacer(1, 6),
        Paragraph(
            f"<b>Scope:</b> {len(df_out):,} records across {df_out['Monitoring_Site'].nunique()} monitoring sites "
            f"({d_min} to {d_max}) | {scope_note}",
            styles["Normal"],
        ),
        Paragraph(
            f"<b>Data Quality Check:</b> Raw rows: {DATA_QUALITY_AUDIT['raw_rows']:,} | "
            f"Missing values: {DATA_QUALITY_AUDIT['missing_values']:,} | "
            f"Duplicate rows: {DATA_QUALITY_AUDIT['duplicate_rows']:,} | "
            f"Invalid dates: {DATA_QUALITY_AUDIT['invalid_dates']:,}",
            styles["Normal"],
        ),
        Spacer(1, 12),
        Paragraph("1. Key Performance Indicators (KPIs)", styles["Heading2"]),
    ]

    kpi_rows = [
        ["KPI", "Result", "Purpose"],
        ["Average PM2.5", f"{df_out['PM25_ug_m3'].mean():.2f} µg/m³", "Summarizes average fine-particle measurement."],
        ["Average Temperature", f"{df_out['Temperature_C'].mean():.2f} °C", "Shows average recorded temperature."],
        ["Average Noise", f"{df_out['Noise_Level_dB'].mean():.2f} dB", "Summarizes average recorded acoustic level."],
        ["Average Water pH", f"{df_out['Water_pH'].mean():.2f}", "Summarizes average water acidity/alkalinity."],
        ["Total Waste Collected", f"{df_out['Waste_Collected_kg'].sum():,.2f} kg", "Shows total waste across active records."],
    ]
    story.append(styled_table(kpi_rows, [160, 140, 420]))
    story.append(Spacer(1, 12))

    story.append(Paragraph("2. Descriptive Statistics", styles["Heading2"]))
    desc_df = compute_descriptive_stats(df_out)
    desc_rows = [desc_df.columns.tolist()] + desc_df.values.tolist()
    story.append(styled_table(desc_rows, [150, 110, 110, 110, 110, 130]))
    story.append(Spacer(1, 12))

    story.append(Paragraph("3. Monitoring Site & Air-Quality Category Frequencies", styles["Heading2"]))
    site_freq = compute_frequency_table(df_out, "Monitoring_Site", "Monitoring site")
    cat_freq = compute_frequency_table(df_out, "Air_Quality_Category", "Air-quality category")
    story.append(styled_table([site_freq.columns.tolist()] + site_freq.values.tolist(), [240, 140, 140]))
    story.append(Spacer(1, 8))
    story.append(styled_table([cat_freq.columns.tolist()] + cat_freq.values.tolist(), [240, 140, 140]))
    story.append(Spacer(1, 12))

    story.append(Paragraph("4. Key Findings & Recommendations", styles["Heading2"]))
    for line in generate_automated_insights(df_out, pm_val, noise_val):
        story.append(Paragraph(f"• {line}", styles["Normal"]))
        story.append(Spacer(1, 4))

    doc.build(story)
    buf.seek(0)
    return dcc.send_bytes(buf.getvalue(), "Environmental_Monitoring_Report.pdf")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8050))
    app.run(host="127.0.0.1", port=port, debug=False, jupyter_mode="external")
