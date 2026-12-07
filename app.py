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


def generate_automated_insights(df, pm_th=DEFAULT_PM25_TARGET, noise_th=DEFAULT_NOISE_TARGET):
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

      /* Dashboard Workspace Top Filter Bar (Parameter filter removed -> 3 filter columns + Reset) */
      .filter-bar {
        background: #FFFFFF;
        border: 1px solid #DCE3EC;
        border-radius: 10px;
        padding: 14px 18px;
        display: grid;
        grid-template-columns: repeat(3, minmax(180px, 1fr)) auto;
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
        grid-template-columns: 1fr;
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
                html.Div("Debre Berhan University ", className="brand-main"),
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
            # Top Horizontal Filter Bar + Reset Button (Parameter filter removed)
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

            # Additional Interactive Analytics Below Fold (Correlation matrix removed)
            html.Div(className="secondary-grid", children=[
                # Add remaining secondary chart(s) here; correlation matrix removed
            ]),
        ]),

        # ==================== VIEW 3: FINDINGS ====================
        html.Div(id="view-findings", style={"display": "none"}, children=[]),

        # ==================== VIEW 4: DATASET ====================
        html.Div(id="view-dataset", style={"display": "none"}, children=[]),
    ]),
])

