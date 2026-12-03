"""
Environmental Monitoring Dashboard
Professional blue-and-white Dash application 
Adds KPI cards, site comparison, configurable alerts, PDF reports, and a map panel.
"""
import os
from io import BytesIO

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from dash import Dash, dcc, html, Input, Output, State, dash_table, no_update
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
)

DATA_FILE = "data set.xlsx"
SHEET_NAME = "Group 4 Environment"

# Add verified coordinates here when they become available.
# Format: "Site name": (latitude, longitude)
# Do not use guessed coordinates: the map remains in setup mode until these
# are supplied.
SITE_COORDINATES = {}

# Load and prepare data
df_raw = pd.read_excel(DATA_FILE, sheet_name=SHEET_NAME)
required_columns = [
    "Record_ID", "Date", "Monitoring_Site", "Temperature_C",
    "Humidity_Percent", "PM25_ug_m3", "Noise_Level_dB",
    "Water_pH", "Waste_Collected_kg", "Air_Quality_Category"
]
missing_columns = [c for c in required_columns if c not in df_raw.columns]
if missing_columns:
    raise ValueError(f"Missing required columns in Excel worksheet: {missing_columns}")

df_clean = df_raw.copy()
df_clean["Date"] = pd.to_datetime(df_clean["Date"], errors="coerce")
numeric_columns = [
    "Temperature_C", "Humidity_Percent", "PM25_ug_m3",
    "Noise_Level_dB", "Water_pH", "Waste_Collected_kg"
]
for col in numeric_columns:
    df_clean[col] = pd.to_numeric(df_clean[col], errors="coerce")

df_clean = df_clean.drop_duplicates().dropna(subset=["Date"]).copy()
if df_clean.empty:
    raise ValueError("No usable records were found in the worksheet.")

site_options = sorted(df_clean["Monitoring_Site"].dropna().unique().tolist())
category_options = sorted(df_clean["Air_Quality_Category"].dropna().unique().tolist())
min_date = df_clean["Date"].min().date()
max_date = df_clean["Date"].max().date()

# Visual style
BLUE = "#1D4ED8"
DARK_BLUE = "#163A5F"
PALE_BLUE = "#EFF6FF"
BACKGROUND = "#F4F7FC"
WHITE = "#FFFFFF"
TEXT = "#334155"
MUTED = "#64748B"
GREEN = "#15803D"
AMBER = "#B45309"
RED = "#B91C1C"

# These are dashboard screening thresholds, not official legal or medical limits.
DEFAULT_PM25_ALERT = 35.0
DEFAULT_NOISE_ALERT = 70.0
PH_LOW = 6.5
PH_HIGH = 8.5

def filter_environmental_data(data, sites=None, categories=None,
                              start_date=None, end_date=None):
    result = data.copy()
    if sites is not None:
        result = result[result["Monitoring_Site"].isin(sites)]
    if categories is not None:
        result = result[result["Air_Quality_Category"].isin(categories)]
    if start_date is not None:
        result = result[result["Date"] >= pd.to_datetime(start_date)]
    if end_date is not None:
        result = result[result["Date"] < pd.to_datetime(end_date) + pd.Timedelta(days=1)]
    return result

def style_chart(fig, height=340):
    fig.update_layout(
        template="plotly_white",
        font=dict(family="Arial, sans-serif", color=TEXT, size=12),
        title_font=dict(size=16, color=DARK_BLUE),
        margin=dict(l=38, r=24, t=58, b=45),
        hoverlabel=dict(bgcolor=WHITE),
        height=height,
        paper_bgcolor=WHITE,
        plot_bgcolor=WHITE,
        legend=dict(orientation="h", yanchor="bottom", y=1.02,
                    xanchor="right", x=1)
    )
    return fig

def empty_figure(message="No data for this filter selection"):
    fig = go.Figure()
    fig.add_annotation(text=message, showarrow=False, font=dict(color=MUTED, size=14))
    return style_chart(fig)

def metric_card(label, component_id, unit, accent=BLUE):
    return html.Div(
        [
            html.Div(label.upper(), className="metric-label"),
            html.Div(id=component_id, className="metric-value",
                     style={"color": accent}),
            html.Div(unit, className="metric-unit")
        ],
        className="metric-card"
    )

def panel(children, extra_class=""):
    return html.Div(children, className=f"panel {extra_class}".strip())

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
      body { margin: 0; background: #F4F7FC; color: #334155;
             font-family: Inter, Arial, sans-serif; }
      .app-shell { max-width: 1500px; margin: auto; padding: 26px; }
      .hero { background: linear-gradient(120deg,#163A5F,#1D4ED8);
              color: white; padding: 28px 32px; border-radius: 18px;
              box-shadow: 0 8px 24px rgba(29,78,216,.16); }
      .hero h1 { margin: 0 0 8px; font-size: clamp(24px,3vw,34px); }
      .hero p { margin: 0; color: #DBEAFE; letter-spacing: 1.5px;
                font-size: 12px; font-weight: 700; }
      .section-title { color: #163A5F; margin: 28px 0 14px;
                       font-size: 20px; }
      .filter-grid { display: grid; grid-template-columns: repeat(3,minmax(220px,1fr));
                     gap: 14px; }
      .filter-card, .panel { background: white; border: 1px solid #E5EAF2;
                             border-radius: 15px; padding: 17px;
                             box-shadow: 0 3px 13px rgba(15,23,42,.045); }
      .filter-card label { display:block; font-size: 13px; font-weight: 700;
                           color: #334155; margin-bottom: 9px; }
      .metric-grid { display:grid; grid-template-columns: repeat(5,minmax(150px,1fr));
                     gap: 14px; }
      .metric-card { background:white; border:1px solid #E5EAF2; border-radius:15px;
                     padding:18px; min-height:122px;
                     box-shadow:0 3px 13px rgba(15,23,42,.045); }
      .metric-label { color:#64748B; font-size:10px; letter-spacing:.8px;
                      font-weight:800; line-height:1.5; }
      .metric-value { font-size:27px; font-weight:800; margin:9px 0 2px; }
      .metric-unit { color:#94A3B8; font-size:11px; }
      .chart-grid { display:grid; grid-template-columns:repeat(2,minmax(0,1fr));
                    gap:15px; margin-top:14px; }
      .wide { grid-column:1 / -1; }
      .toolbar { display:flex; align-items:center; flex-wrap:wrap; gap:12px; }
      .btn { border:0; border-radius:9px; padding:11px 17px; color:white;
             background:#1D4ED8; font-weight:700; cursor:pointer; }
      .btn:hover { filter:brightness(.94); }
      .btn-green { background:#15803D; }
      .btn-light { background:#E8F0FF; color:#1D4ED8; }
      .hint { color:#64748B; font-size:12px; }
      .alert-item { padding:11px 13px; margin:8px 0; border-radius:9px;
                    background:#FFF7ED; border-left:4px solid #D97706; }
      .alert-ok { background:#F0FDF4; border-left-color:#16A34A; }
      .footer { text-align:center; color:#94A3B8; font-size:12px; padding:24px; }
      @media(max-width:1000px) {
        .metric-grid { grid-template-columns:repeat(3,minmax(140px,1fr)); }
        .filter-grid { grid-template-columns:1fr 1fr; }
      }
      @media(max-width:650px) {
        .app-shell { padding:13px; }
        .metric-grid { grid-template-columns:repeat(2,minmax(130px,1fr)); }
        .filter-grid, .chart-grid { grid-template-columns:1fr; }
        .wide { grid-column:auto; }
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

app.layout = html.Div(className="app-shell", children=[
    html.Div(className="hero", children=[
        html.H1("Environmental Monitoring Dashboard"),
        html.P("GROUP 4  •  ENVIRONMENTAL DATA INTELLIGENCE"),
        html.Div("Explore monitoring trends, compare sites and review screening alerts.",
                 style={"marginTop": "13px", "color": "#EFF6FF", "fontSize": "14px"})
    ]),

    html.H2("Dashboard filters", className="section-title"),
    html.Div(className="filter-grid", children=[
        html.Div(className="filter-card", children=[
            html.Label("Monitoring sites"),
            dcc.Dropdown(id="site-filter",
                options=[{"label": s, "value": s} for s in site_options],
                value=site_options, multi=True, placeholder="Choose sites")
        ]),
        html.Div(className="filter-card", children=[
            html.Label("Air quality category"),
            dcc.Dropdown(id="quality-filter",
                options=[{"label": c, "value": c} for c in category_options],
                value=category_options, multi=True, placeholder="Choose categories")
        ]),
        html.Div(className="filter-card", children=[
            html.Label("Date range"),
            dcc.DatePickerRange(id="date-filter",
                min_date_allowed=min_date, max_date_allowed=max_date,
                start_date=min_date, end_date=max_date,
                display_format="DD/MM/YYYY", minimum_nights=0)
        ])
    ]),
    html.Div(className="toolbar", style={"marginTop":"15px"}, children=[
        html.Button("Reset filters", id="reset-button", n_clicks=0, className="btn"),
        html.Span(id="active-filter-text", className="hint")
    ]),

    html.H2("Key performance indicators", className="section-title"),
    html.Div(className="metric-grid", children=[
        metric_card("Average PM2.5", "kpi-pm25", "µg/m³"),
        metric_card("Average temperature", "kpi-temperature", "°C"),
        metric_card("Total waste collected", "kpi-waste", "kg"),
        metric_card("Total records", "kpi-records", "observations"),
        metric_card("Average humidity", "kpi-humidity", "%"),
        metric_card("Average noise", "kpi-noise", "dB"),
        metric_card("Average water pH", "kpi-ph", "pH units"),
        metric_card("Monitoring sites", "kpi-sites", "selected sites"),
        metric_card("High-category records", "kpi-high", "records", RED),
        metric_card("Median PM2.5", "kpi-median", "µg/m³")
    ]),
    html.Div(id="record-summary", className="hint", style={"marginTop":"12px"}),

    html.H2("Environmental alerts", className="section-title"),
    panel([
        html.Div("Adjust screening thresholds below. These are configurable dashboard flags, not official regulatory limits.",
                 className="hint", style={"marginBottom":"12px"}),
        html.Div(className="toolbar", children=[
            html.Div([
                html.Label("PM2.5 alert threshold (µg/m³)", style={"fontWeight":"700","fontSize":"12px"}),
                dcc.Input(id="pm25-threshold", type="number", min=0, step=1,
                          value=DEFAULT_PM25_ALERT, style={"padding":"9px","width":"145px","border":"1px solid #CBD5E1","borderRadius":"8px"})
            ]),
            html.Div([
                html.Label("Noise alert threshold (dB)", style={"fontWeight":"700","fontSize":"12px"}),
                dcc.Input(id="noise-threshold", type="number", min=0, step=1,
                          value=DEFAULT_NOISE_ALERT, style={"padding":"9px","width":"145px","border":"1px solid #CBD5E1","borderRadius":"8px"})
            ])
        ]),
        html.Div(id="alert-panel", style={"marginTop":"12px"})
    ]),

    html.H2("Environmental visualizations", className="section-title"),
    html.Div(className="chart-grid", children=[
        panel(dcc.Graph(id="pm25-chart", config={"displaylogo":False})),
        panel(dcc.Graph(id="temperature-chart", config={"displaylogo":False})),
        panel(dcc.Graph(id="air-quality-chart", config={"displaylogo":False}), "wide"),
        panel(dcc.Graph(id="noise-chart", config={"displaylogo":False})),
        panel(dcc.Graph(id="humidity-chart", config={"displaylogo":False})),
        panel(dcc.Graph(id="ph-chart", config={"displaylogo":False})),
        panel(dcc.Graph(id="correlation-chart", config={"displaylogo":False})),
        panel(dcc.Graph(id="site-comparison-chart", config={"displaylogo":False})),
        panel(dcc.Graph(id="waste-chart", config={"displaylogo":False}))
    ]),

    html.H2("Monitoring-site map", className="section-title"),
    panel([
        html.Div(id="map-status", className="hint", style={"marginBottom":"8px"}),
        dcc.Graph(id="site-map", config={"displaylogo":False})
    ]),

    html.H2("Environmental records", className="section-title"),
    panel(dash_table.DataTable(
        id="environment-table",
        columns=[{"name": c, "id": c} for c in df_clean.columns],
        data=[], page_size=12, page_action="native",
        sort_action="native", filter_action="native",
        style_table={"overflowX":"auto"},
        style_header={"backgroundColor":DARK_BLUE,"color":WHITE,
                      "fontWeight":"bold","border":"none"},
        style_cell={"padding":"10px","textAlign":"left","minWidth":"105px",
                    "fontSize":"12px","border":"1px solid #E5EAF2",
                    "whiteSpace":"normal","height":"auto"},
        style_data_conditional=[
            {"if":{"row_index":"odd"},"backgroundColor":PALE_BLUE},
            {"if":{"filter_query":"{Air_Quality_Category} = High",
                   "column_id":"Air_Quality_Category"},
             "color":RED,"fontWeight":"bold"}
        ]
    )),
    html.Div(className="toolbar", style={"marginTop":"16px"}, children=[
        html.Button("Download filtered CSV", id="download-button", n_clicks=0,
                    className="btn btn-green"),
        html.Button("Generate PDF report", id="pdf-button", n_clicks=0,
                    className="btn"),
        dcc.Download(id="download-data"),
        dcc.Download(id="download-pdf")
    ]),
    html.Div("ENVIRONMENTAL MONITORING PROJECT • GROUP 4", className="footer")
])

def get_filtered(sites, categories, start_date, end_date):
    return filter_environmental_data(df_clean, sites, categories, start_date, end_date)

@app.callback(
    Output("kpi-pm25","children"),
    Output("kpi-temperature","children"),
    Output("kpi-waste","children"),
    Output("kpi-records","children"),
    Output("kpi-humidity","children"),
    Output("kpi-noise","children"),
    Output("kpi-ph","children"),
    Output("kpi-sites","children"),
    Output("kpi-high","children"),
    Output("kpi-median","children"),
    Output("record-summary","children"),
    Output("active-filter-text","children"),
    Output("pm25-chart","figure"),
    Output("temperature-chart","figure"),
    Output("air-quality-chart","figure"),
    Output("noise-chart","figure"),
    Output("humidity-chart","figure"),
    Output("ph-chart","figure"),
    Output("correlation-chart","figure"),
    Output("site-comparison-chart","figure"),
    Output("waste-chart","figure"),
    Output("environment-table","data"),
    Output("alert-panel","children"),
    Output("site-map","figure"),
    Output("map-status","children"),
    Input("site-filter","value"),
    Input("quality-filter","value"),
    Input("date-filter","start_date"),
    Input("date-filter","end_date"),
    Input("pm25-threshold","value"),
    Input("noise-threshold","value")
)
def update_dashboard(sites, categories, start_date, end_date, pm_threshold, noise_threshold):
    filtered = get_filtered(sites, categories, start_date, end_date)
    if filtered.empty:
        empty = empty_figure()
        return (
            "—","—","—","0","—","—","—","0","0","—",
            "No records found. Adjust the filters.",
            "No matching selection",
            empty,empty,empty,empty,empty,empty,empty,empty,empty,[],
            html.Div("No records are available for alert analysis.", className="alert-item"),
            empty, "No locations to display for the current selection."
        )

    def mean_text(column, digits=2):
        value = filtered[column].mean()
        return f"{value:,.{digits}f}" if pd.notna(value) else "—"

    kpi_values = [
        mean_text("PM25_ug_m3"), mean_text("Temperature_C"),
        f'{filtered["Waste_Collected_kg"].sum():,.1f}',
        f"{len(filtered):,}", mean_text("Humidity_Percent"),
        mean_text("Noise_Level_dB"), mean_text("Water_pH"),
        f'{filtered["Monitoring_Site"].nunique():,}',
        f'{(filtered["Air_Quality_Category"].astype(str).str.lower()=="high").sum():,}',
        f'{filtered["PM25_ug_m3"].median():,.2f}'
    ]

    pm_site = filtered.groupby("Monitoring_Site",as_index=False)["PM25_ug_m3"].mean()
    fig1 = px.bar(pm_site,x="Monitoring_Site",y="PM25_ug_m3",color="PM25_ug_m3",
                  color_continuous_scale="Blues",text_auto=".1f",
                  title="Average PM2.5 by monitoring site",
                  labels={"PM25_ug_m3":"PM2.5 (µg/m³)","Monitoring_Site":"Site"})
    style_chart(fig1)

    temp = filtered.groupby("Date",as_index=False)["Temperature_C"].mean()
    fig2 = px.line(temp,x="Date",y="Temperature_C",markers=True,
                   title="Temperature trend over time",
                   labels={"Temperature_C":"Temperature (°C)"})
    fig2.update_traces(line=dict(color=BLUE,width=3),marker=dict(size=6))
    style_chart(fig2)

    quality = filtered["Air_Quality_Category"].value_counts().rename_axis(
        "Category").reset_index(name="Records")
    fig3 = px.pie(quality,names="Category",values="Records",hole=.48,
                  title="Air-quality category distribution",
                  color_discrete_sequence=["#1D4ED8","#60A5FA","#93C5FD","#BFDBFE"])
    fig3.update_traces(textinfo="label+percent")
    style_chart(fig3)

    noise = filtered.groupby("Monitoring_Site",as_index=False)["Noise_Level_dB"].mean()
    fig4 = px.bar(noise,x="Monitoring_Site",y="Noise_Level_dB",
                  color="Noise_Level_dB",color_continuous_scale="Blues",
                  title="Average noise level by site",
                  labels={"Noise_Level_dB":"Noise (dB)","Monitoring_Site":"Site"})
    style_chart(fig4)

    humidity = filtered.groupby("Date",as_index=False)["Humidity_Percent"].mean()
    fig5 = px.line(humidity,x="Date",y="Humidity_Percent",markers=True,
                   title="Humidity trend over time",
                   labels={"Humidity_Percent":"Humidity (%)"})
    fig5.update_traces(line=dict(color="#2563EB",width=3))
    style_chart(fig5)

    fig6 = px.box(filtered,x="Monitoring_Site",y="Water_pH",color="Monitoring_Site",
                  title="Water pH distribution by site",
                  labels={"Water_pH":"Water pH","Monitoring_Site":"Site"})
    fig6.update_layout(showlegend=False)
    style_chart(fig6)

    corr_cols = ["Temperature_C","Humidity_Percent","PM25_ug_m3",
                 "Noise_Level_dB","Water_pH","Waste_Collected_kg"]
    fig7 = px.imshow(filtered[corr_cols].corr(),text_auto=".2f",
                     color_continuous_scale="Blues",zmin=-1,zmax=1,
                     aspect="auto",title="Environmental-variable correlation")
    style_chart(fig7)

    comparison = filtered.groupby("Monitoring_Site",as_index=False).agg(
        PM25=("PM25_ug_m3","mean"),
        Noise=("Noise_Level_dB","mean"),
        Temperature=("Temperature_C","mean")
    )
    fig8 = go.Figure()
    fig8.add_trace(go.Bar(name="PM2.5 (µg/m³)",x=comparison["Monitoring_Site"],
                          y=comparison["PM25"],marker_color="#1D4ED8"))
    fig8.add_trace(go.Bar(name="Noise (dB)",x=comparison["Monitoring_Site"],
                          y=comparison["Noise"],marker_color="#93C5FD"))
    fig8.update_layout(barmode="group",title="Site comparison: PM2.5 and noise",
                       yaxis_title="Measured value")
    style_chart(fig8)

    waste = filtered.groupby("Monitoring_Site",as_index=False)["Waste_Collected_kg"].sum()
    fig9 = px.bar(waste,x="Monitoring_Site",y="Waste_Collected_kg",
                  color="Waste_Collected_kg",color_continuous_scale="Blues",
                  title="Total waste collected by site",
                  labels={"Waste_Collected_kg":"Waste (kg)","Monitoring_Site":"Site"})
    style_chart(fig9)

    # Configurable screening alerts; do not present as official compliance determinations.
    alerts = []
    if pm_threshold is not None:
        high_pm = filtered[filtered["PM25_ug_m3"] > float(pm_threshold)]
        if not high_pm.empty:
            alerts.append(html.Div(
                f"PM2.5 screening flag: {len(high_pm)} record(s) exceed {pm_threshold:g} µg/m³. "
                f"Highest observed: {high_pm['PM25_ug_m3'].max():.1f} µg/m³.",
                className="alert-item"))
    if noise_threshold is not None:
        high_noise = filtered[filtered["Noise_Level_dB"] > float(noise_threshold)]
        if not high_noise.empty:
            alerts.append(html.Div(
                f"Noise screening flag: {len(high_noise)} record(s) exceed {noise_threshold:g} dB. "
                f"Highest observed: {high_noise['Noise_Level_dB'].max():.1f} dB.",
                className="alert-item"))
    unusual_ph = filtered[(filtered["Water_pH"] < PH_LOW) | (filtered["Water_pH"] > PH_HIGH)]
    if not unusual_ph.empty:
        alerts.append(html.Div(
            f"Water pH screening flag: {len(unusual_ph)} record(s) fall outside the dashboard's "
            f"illustrative {PH_LOW:g}–{PH_HIGH:g} range.",
            className="alert-item"))
    if not alerts:
        alerts.append(html.Div(
            "No records crossed the currently configured dashboard screening thresholds.",
            className="alert-item alert-ok"))

    # Real map only when verified coordinates are supplied.
    map_rows = []
    for site, (lat, lon) in SITE_COORDINATES.items():
        if site in filtered["Monitoring_Site"].unique():
            site_data = filtered[filtered["Monitoring_Site"] == site]
            map_rows.append({
                "Site": site, "Latitude": lat, "Longitude": lon,
                "Average PM2.5": site_data["PM25_ug_m3"].mean(),
                "Records": len(site_data)
            })
    if map_rows:
        map_df = pd.DataFrame(map_rows)
        map_fig = px.scatter_mapbox(
            map_df,lat="Latitude",lon="Longitude",hover_name="Site",
            hover_data={"Average PM2.5":":.1f","Records":True,
                        "Latitude":False,"Longitude":False},
            size="Records",color="Average PM2.5",color_continuous_scale="Blues",
            zoom=12,height=430,title="Verified monitoring-site locations"
        )
        map_fig.update_layout(mapbox_style="open-street-map",
                              margin=dict(l=0,r=0,t=45,b=0))
        map_status = "Map uses coordinates entered in SITE_COORDINATES in app.py."
        style_chart(map_fig,430)
    else:
        map_fig = go.Figure()
        map_fig.add_annotation(
            text="Site coordinates have not been provided yet.<br>"
                 "Add verified latitude and longitude values in SITE_COORDINATES in app.py.",
            showarrow=False,font=dict(size=15,color=MUTED))
        map_fig.update_xaxes(visible=False).update_yaxes(visible=False)
        style_chart(map_fig,350)
        map_status = (
            "Your dataset has site names but no latitude/longitude columns. "
            "The map is ready, but accurate pins require verified coordinates for each site."
        )

    table_df = filtered.copy()
    table_df["Date"] = table_df["Date"].dt.strftime("%Y-%m-%d")
    table_df = table_df.astype(object).where(pd.notna(table_df),None)
    summary = f"Displaying {len(filtered):,} of {len(df_clean):,} records across {filtered['Monitoring_Site'].nunique()} site(s)."
    active = (f"Sites: {len(sites or [])} | Categories: {len(categories or [])} | "
              f"Date range: {start_date or '—'} to {end_date or '—'}")

    return (
        *kpi_values, summary, active, fig1,fig2,fig3,fig4,fig5,fig6,fig7,
        fig8,fig9,table_df.to_dict("records"),alerts,map_fig,map_status
    )

@app.callback(
    Output("site-filter","value"),
    Output("quality-filter","value"),
    Output("date-filter","start_date"),
    Output("date-filter","end_date"),
    Input("reset-button","n_clicks"),
    prevent_initial_call=True
)
def reset_filters(n_clicks):
    return site_options, category_options, min_date, max_date

@app.callback(
    Output("download-data","data"),
    Input("download-button","n_clicks"),
    State("site-filter","value"),
    State("quality-filter","value"),
    State("date-filter","start_date"),
    State("date-filter","end_date"),
    prevent_initial_call=True
)
def download_csv(n_clicks, sites, categories, start_date, end_date):
    export_df = get_filtered(sites,categories,start_date,end_date)
    return dcc.send_data_frame(export_df.to_csv,"Filtered_Environmental_Data.csv",index=False)

@app.callback(
    Output("download-pdf","data"),
    Input("pdf-button","n_clicks"),
    State("site-filter","value"),
    State("quality-filter","value"),
    State("date-filter","start_date"),
    State("date-filter","end_date"),
    prevent_initial_call=True
)
def download_pdf(n_clicks, sites, categories, start_date, end_date):
    report_df = get_filtered(sites,categories,start_date,end_date)
    if report_df.empty:
        return no_update

    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer,pagesize=landscape(A4),
                            rightMargin=32,leftMargin=32,topMargin=32,bottomMargin=32)
    styles = getSampleStyleSheet()
    story = [
        Paragraph("Environmental Monitoring Report",styles["Title"]),
        Paragraph("Group 4 • Filtered environmental monitoring dataset",styles["Normal"]),
        Spacer(1,12),
        Paragraph(
            f"Reporting period: {report_df['Date'].min():%Y-%m-%d} to "
            f"{report_df['Date'].max():%Y-%m-%d} | "
            f"Records: {len(report_df)} | "
            f"Sites: {report_df['Monitoring_Site'].nunique()}",
            styles["Normal"]),
        Spacer(1,14),
        Paragraph("Key indicators",styles["Heading2"])
    ]
    summary_rows = [["Indicator","Average / Total"]]
    for col,label,fmt in [
        ("PM25_ug_m3","Average PM2.5","mean"),
        ("Temperature_C","Average temperature","mean"),
        ("Humidity_Percent","Average humidity","mean"),
        ("Noise_Level_dB","Average noise","mean"),
        ("Water_pH","Average water pH","mean"),
        ("Waste_Collected_kg","Total waste collected","sum")
    ]:
        value = report_df[col].mean() if fmt=="mean" else report_df[col].sum()
        summary_rows.append([label,f"{value:,.2f}"])
    summary_table = Table(summary_rows,colWidths=[250,180])
    summary_table.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0),colors.HexColor(DARK_BLUE)),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("GRID",(0,0),(-1,-1),.4,colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#EFF6FF")]),
        ("PADDING",(0,0),(-1,-1),7)
    ]))
    story += [summary_table,Spacer(1,16),Paragraph("Site comparison",styles["Heading2"])]
    site_summary = report_df.groupby("Monitoring_Site").agg(
        Records=("Record_ID","count"),
        Average_PM25=("PM25_ug_m3","mean"),
        Average_Noise=("Noise_Level_dB","mean"),
        Waste_kg=("Waste_Collected_kg","sum")
    ).reset_index()
    site_rows = [["Monitoring site","Records","Avg PM2.5","Avg noise","Waste (kg)"]]
    for _,row in site_summary.iterrows():
        site_rows.append([
            str(row["Monitoring_Site"]),str(int(row["Records"])),
            f"{row['Average_PM25']:.2f}",f"{row['Average_Noise']:.2f}",
            f"{row['Waste_kg']:.1f}"
        ])
    site_table = Table(site_rows,repeatRows=1,
                       colWidths=[180,75,100,100,100])
    site_table.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0),colors.HexColor(DARK_BLUE)),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("GRID",(0,0),(-1,-1),.4,colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#EFF6FF")]),
        ("PADDING",(0,0),(-1,-1),6)
    ]))
    story += [site_table,Spacer(1,14),
              Paragraph("Interpretation note",styles["Heading2"]),
              Paragraph(
                  "Alert flags in the dashboard are configurable screening indicators "
                  "for review. They are not, by themselves, proof of regulatory non-compliance "
                  "or a health diagnosis. Interpret measurements using the applicable local "
                  "standards, measurement methods and sampling context.",
                  styles["BodyText"])]
    doc.build(story)
    buffer.seek(0)
    return dcc.send_bytes(buffer.getvalue(),"Environmental_Monitoring_Report.pdf")

if __name__ == "__main__":
    port = int(os.environ.get("PORT",8050))
    app.run(host="0.0.0.0",port=port,debug=False)
