# 2. Imports and configuration
from pathlib import Path
from io import BytesIO
import base64
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

from dash import Dash, dcc, html, Input, Output, State, dash_table, no_update
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet

DATA_FILE = Path("data set.xlsx")
SHEET_NAME = "Group 4 Environment"

# Okabe–Ito palette: designed to be distinguishable for many forms of color-vision deficiency.
OKABE_ITO = {
    "orange": "#E69F00",
    "sky_blue": "#56B4E9",
    "bluish_green": "#009E73",
    "yellow": "#F0E442",
    "blue": "#0072B2",
    "vermillion": "#D55E00",
    "reddish_purple": "#CC79A7",
    "black": "#000000",
}
CHART_SEQUENCE = [
    OKABE_ITO["blue"], OKABE_ITO["orange"], OKABE_ITO["bluish_green"],
    OKABE_ITO["vermillion"], OKABE_ITO["sky_blue"], OKABE_ITO["reddish_purple"]
]

REQUIRED_COLUMNS = [
    "Record_ID", "Date", "Monitoring_Site", "Temperature_C",
    "Humidity_Percent", "PM25_ug_m3", "Noise_Level_dB",
    "Water_pH", "Waste_Collected_kg", "Air_Quality_Category"
]



# 3. Load and validate the Excel data
if not DATA_FILE.exists():
    raise FileNotFoundError(
        f"Could not find {DATA_FILE.resolve()}. Place 'data set.xlsx' beside this notebook."
    )

df = pd.read_excel(DATA_FILE, sheet_name=SHEET_NAME)
missing = [col for col in REQUIRED_COLUMNS if col not in df.columns]
if missing:
    raise ValueError(f"The worksheet is missing these required columns: {missing}")

df = df[REQUIRED_COLUMNS].copy()
df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
numeric_cols = [
    "Temperature_C", "Humidity_Percent", "PM25_ug_m3",
    "Noise_Level_dB", "Water_pH", "Waste_Collected_kg"
]
for col in numeric_cols:
    df[col] = pd.to_numeric(df[col], errors="coerce")

df = df.dropna(subset=["Date", "Monitoring_Site"])
df["Air_Quality_Category"] = df["Air_Quality_Category"].fillna("Unknown").astype(str)

SITES = sorted(df["Monitoring_Site"].dropna().unique().tolist())
CATEGORIES = sorted(df["Air_Quality_Category"].dropna().unique().tolist())
DATE_MIN = df["Date"].min().date()
DATE_MAX = df["Date"].max().date()

print(f"Loaded {len(df)} records from {len(SITES)} monitoring sites.")
display(df.head())


# 4. Shared helpers, visual theme, and page layout
app = Dash(__name__, suppress_callback_exceptions=True)
server = app.server  # Required by common Render/Gunicorn deployment commands.

BG = "#F3F7FC"
NAVY = "#12345A"
BLUE = "#1769AA"
TEXT = "#18324B"
MUTED = "#61758A"
WHITE = "#FFFFFF"

app.index_string = '''
<!DOCTYPE html>
<html>
  <head>
    {%metas%}
    <title>Group 4 Environmental Dashboard</title>
    {%favicon%}
    {%css%}
    <style>
      * { box-sizing: border-box; }
      body { margin: 0; font-family: Inter, Arial, sans-serif; background: #F3F7FC; color: #18324B; }
      .sidebar { position: fixed; inset: 0 auto 0 0; width: 245px; background: #12345A; padding: 25px 16px; color: white; z-index: 10; }
      .brand { font-size: 19px; font-weight: 800; line-height: 1.35; padding: 4px 12px 24px; }
      .navlink { display: block; color: #EAF3FC; text-decoration: none; padding: 12px 14px; margin: 5px 0; border-radius: 9px; font-weight: 600; }
      .navlink:hover, .navlink:focus { background: #245581; color: white; outline: 3px solid #F0E442; outline-offset: 2px; }
      .main { margin-left: 245px; padding: 30px; max-width: 1600px; }
      .page-title { margin: 0 0 8px; color: #12345A; font-size: 28px; }
      .subtitle { color: #61758A; margin: 0 0 24px; }
      .card { background: white; border: 1px solid #E2EAF3; border-radius: 14px; padding: 18px; box-shadow: 0 3px 12px rgba(18,52,90,.045); }
      .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit,minmax(165px,1fr)); gap: 14px; margin: 18px 0; }
      .kpi-label { color: #61758A; font-size: 13px; font-weight: 600; }
      .kpi-value { color: #12345A; font-size: 25px; font-weight: 800; margin-top: 8px; }
      .chart-grid { display: grid; grid-template-columns: repeat(2,minmax(0,1fr)); gap: 16px; }
      .field { margin: 12px 0 18px; }
      label { display: block; font-weight: 700; margin-bottom: 7px; }
      button, .export-link { background: #1769AA; color: white; border: 0; border-radius: 8px; padding: 10px 16px; font-weight: 700; cursor: pointer; }
      button:focus, input:focus, select:focus { outline: 3px solid #E69F00 !important; outline-offset: 2px; }
      @media(max-width: 850px) {
        .sidebar { position: relative; width: 100%; padding: 12px; }
        .brand { padding: 8px 10px; }
        .navlink { display: inline-block; margin: 3px; padding: 9px 10px; }
        .main { margin-left: 0; padding: 18px; }
        .chart-grid { grid-template-columns: 1fr; }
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
'''

NAV_ITEMS = [
    ("Overview", "/"),
    ("Filters", "/filters"),
    ("Key Indicators", "/indicators"),
    ("Alerts", "/alerts"),
    ("Analytics", "/analytics"),
    ("Records", "/records"),
    ("Reports", "/reports"),
]

def card(children, className="card"):
    return html.Div(children, className=className)

def heading(title, subtitle):
    return html.Div([
        html.H1(title, className="page-title"),
        html.P(subtitle, className="subtitle")
    ])

def kpi(label, value):
    return card([html.Div(label, className="kpi-label"),
                 html.Div(value, className="kpi-value")])

def make_fig(fig):
    fig.update_layout(
        template="plotly_white",
        paper_bgcolor="white",
        plot_bgcolor="white",
        font=dict(family="Arial", color=TEXT),
        margin=dict(l=35, r=20, t=55, b=45),
        legend_title_text="Category"
    )
    return fig

def filtered_data(sites=None, categories=None, start_date=None, end_date=None):
    data = df.copy()
    if sites:
        data = data[data["Monitoring_Site"].isin(sites)]
    if categories:
        data = data[data["Air_Quality_Category"].isin(categories)]
    if start_date:
        data = data[data["Date"] >= pd.to_datetime(start_date)]
    if end_date:
        data = data[data["Date"] <= pd.to_datetime(end_date)]
    return data

# 5. Navigation shell and page content
sidebar = html.Aside([
    html.Div("GROUP 4\\nENVIRONMENTAL MONITORING", className="brand"),
    *[dcc.Link(label, href=path, className="navlink") for label, path in NAV_ITEMS]
], className="sidebar")

app.layout = html.Div([
    dcc.Location(id="url", refresh=False),
    dcc.Store(id="filter-store", data={
        "sites": SITES, "categories": CATEGORIES,
        "start": str(DATE_MIN), "end": str(DATE_MAX)
    }),
    sidebar,
    html.Main(id="page-content", className="main")
])

def page_overview(data):
    avg_pm = data["PM25_ug_m3"].mean()
    avg_temp = data["Temperature_C"].mean()
    total_waste = data["Waste_Collected_kg"].sum()
    return html.Div([
        heading("Environmental Overview", "A concise snapshot of the selected monitoring records."),
        html.Div([
            kpi("Total records", f"{len(data):,}"),
            kpi("Average PM2.5", f"{avg_pm:.1f} µg/m³" if pd.notna(avg_pm) else "—"),
            kpi("Average temperature", f"{avg_temp:.1f} °C" if pd.notna(avg_temp) else "—"),
            kpi("Waste collected", f"{total_waste:,.1f} kg" if pd.notna(total_waste) else "—"),
        ], className="kpi-grid"),
        card(dcc.Graph(figure=make_fig(px.line(
            data.sort_values("Date"), x="Date", y="PM25_ug_m3",
            color="Monitoring_Site", markers=True,
            color_discrete_sequence=CHART_SEQUENCE,
            title="PM2.5 readings over time"
        )))),
        html.P("Use the sidebar to open each dashboard page separately.", style={"color": MUTED})
    ])

def page_filters():
    return html.Div([
        heading("Filters", "Choose the monitoring sites, air-quality categories, and date range used across dashboard pages."),
        card([
            html.Div([html.Label("Monitoring sites"),
                dcc.Dropdown(id="site-filter", options=[{"label":s,"value":s} for s in SITES],
                             value=SITES, multi=True, clearable=True)], className="field"),
            html.Div([html.Label("Air-quality categories"),
                dcc.Dropdown(id="category-filter", options=[{"label":c,"value":c} for c in CATEGORIES],
                             value=CATEGORIES, multi=True, clearable=True)], className="field"),
            html.Div([html.Label("Date range"),
                dcc.DatePickerRange(id="date-filter", min_date_allowed=DATE_MIN,
                    max_date_allowed=DATE_MAX, start_date=DATE_MIN, end_date=DATE_MAX,
                    display_format="YYYY-MM-DD")], className="field"),
            html.Button("Apply filters", id="apply-filters", n_clicks=0),
            html.Div(id="filter-confirmation", style={"marginTop":"12px","color":MUTED})
        ])
    ])

def page_indicators(data):
    metrics = [
        ("Average humidity", f"{data['Humidity_Percent'].mean():.1f}%" ),
        ("Average noise", f"{data['Noise_Level_dB'].mean():.1f} dB"),
        ("Average water pH", f"{data['Water_pH'].mean():.2f}"),
        ("Median PM2.5", f"{data['PM25_ug_m3'].median():.1f} µg/m³"),
        ("Monitoring sites", f"{data['Monitoring_Site'].nunique()}"),
        ("High-category records", f"{data['Air_Quality_Category'].astype(str).str.contains('high|poor|unhealthy', case=False, regex=True).sum()}"),
    ]
    return html.Div([
        heading("Key Indicators", "Summary measurements for the currently selected data."),
        html.Div([kpi(a,b) for a,b in metrics], className="kpi-grid"),
        card(dcc.Graph(figure=make_fig(px.bar(
            data.groupby("Monitoring_Site", as_index=False)["Waste_Collected_kg"].sum(),
            x="Monitoring_Site", y="Waste_Collected_kg",
            title="Total waste collected by monitoring site",
            color="Monitoring_Site", color_discrete_sequence=CHART_SEQUENCE
        ))))
    ])

def page_alerts(data):
    return html.Div([
        heading("Environmental Alerts", "Adjust the screening thresholds and review records that exceed them."),
        card([
            html.Div([html.Label("PM2.5 screening threshold (µg/m³)"),
                dcc.Input(id="pm-threshold", type="number", min=0, value=35, step=1)], className="field"),
            html.Div([html.Label("Noise screening threshold (dB)"),
                dcc.Input(id="noise-threshold", type="number", min=0, value=70, step=1)], className="field"),
            html.Button("Check alerts", id="check-alerts", n_clicks=0),
            html.Div(id="alert-results", style={"marginTop":"16px"})
        ]),
        html.P("These are configurable dashboard screening thresholds, not a statement of official legal, medical, or regulatory limits.",
               style={"color":MUTED, "fontSize":"13px", "marginTop":"14px"})
    ])

def page_analytics(data):
    site_pm = data.groupby("Monitoring_Site", as_index=False)["PM25_ug_m3"].mean()
    site_noise = data.groupby("Monitoring_Site", as_index=False)["Noise_Level_dB"].mean()
    figs = [
        px.bar(site_pm, x="Monitoring_Site", y="PM25_ug_m3", color="Monitoring_Site",
               color_discrete_sequence=CHART_SEQUENCE, title="Average PM2.5 by site"),
        px.bar(site_noise, x="Monitoring_Site", y="Noise_Level_dB", color="Monitoring_Site",
               color_discrete_sequence=CHART_SEQUENCE, title="Average noise by site"),
        px.histogram(data, x="Air_Quality_Category", color="Air_Quality_Category",
                     color_discrete_sequence=CHART_SEQUENCE, title="Air-quality category distribution"),
        px.line(data.sort_values("Date"), x="Date", y="Temperature_C", color="Monitoring_Site",
                color_discrete_sequence=CHART_SEQUENCE, markers=True, title="Temperature trends"),
        px.line(data.sort_values("Date"), x="Date", y="Humidity_Percent", color="Monitoring_Site",
                color_discrete_sequence=CHART_SEQUENCE, markers=True, title="Humidity trends"),
        px.box(data, x="Monitoring_Site", y="Water_pH", color="Monitoring_Site",
               color_discrete_sequence=CHART_SEQUENCE, title="Water pH by site"),
    ]
    return html.Div([
        heading("Analytics", "Explore site comparisons and environmental patterns."),
        html.Div([card(dcc.Graph(figure=make_fig(fig))) for fig in figs], className="chart-grid")
    ])

def page_records(data):
    return html.Div([
        heading("Records", "Search, sort, and inspect the selected monitoring records."),
        card(dash_table.DataTable(
            data=data.to_dict("records"),
            columns=[{"name":c,"id":c} for c in data.columns],
            page_size=15, sort_action="native", filter_action="native",
            style_table={"overflowX":"auto"},
            style_header={"backgroundColor":"#EAF2FA","fontWeight":"bold","color":NAVY},
            style_cell={"padding":"9px","textAlign":"left","minWidth":"100px","maxWidth":"220px","whiteSpace":"normal"},
            style_data_conditional=[{"if":{"row_index":"odd"},"backgroundColor":"#F8FBFE"}]
        ))
    ])

def page_reports(data):
    csv_data = data.to_csv(index=False)
    encoded = base64.b64encode(csv_data.encode("utf-8")).decode("ascii")
    return html.Div([
        heading("Reports & Downloads", "Export the currently selected records for further analysis."),
        card([
            html.P(f"{len(data)} records are currently selected."),
            html.A("Download filtered CSV", href="data:text/csv;base64,"+encoded,
                   download="environmental_monitoring_filtered.csv", className="export-link"),
            html.P("For a PDF summary, use the PDF report button below."),
            html.Button("Generate PDF report", id="generate-pdf", n_clicks=0),
            dcc.Download(id="pdf-download"),
            html.Div("The PDF contains a KPI summary and a site comparison table.", style={"color":MUTED,"marginTop":"12px"})
        ])
    ])

def build_pdf(data):
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(A4))
    styles = getSampleStyleSheet()
    story = [Paragraph("Group 4 Environmental Monitoring Report", styles["Title"]),
             Spacer(1, 12),
             Paragraph(f"Records included: {len(data)}", styles["BodyText"]),
             Spacer(1, 12)]
    summary = [
        ["Indicator", "Average / Total"],
        ["PM2.5 (µg/m³)", f"{data['PM25_ug_m3'].mean():.2f}"],
        ["Temperature (°C)", f"{data['Temperature_C'].mean():.2f}"],
        ["Humidity (%)", f"{data['Humidity_Percent'].mean():.2f}"],
        ["Noise (dB)", f"{data['Noise_Level_dB'].mean():.2f}"],
        ["Water pH", f"{data['Water_pH'].mean():.2f}"],
        ["Waste collected (kg)", f"{data['Waste_Collected_kg'].sum():.2f}"],
    ]
    t = Table(summary, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0),colors.HexColor("#12345A")),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("GRID",(0,0),(-1,-1),0.5,colors.HexColor("#CBD7E4")),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F3F7FC")]),
        ("PADDING",(0,0),(-1,-1),7)
    ]))
    story.append(t)
    story.append(Spacer(1, 14))
    site = data.groupby("Monitoring_Site", as_index=False).agg(
        Records=("Record_ID","count"), Mean_PM25=("PM25_ug_m3","mean"),
        Mean_Noise=("Noise_Level_dB","mean"), Waste_kg=("Waste_Collected_kg","sum")
    )
    site_rows = [["Monitoring site","Records","Mean PM2.5","Mean noise","Waste (kg)"]]
    for _, row in site.iterrows():
        site_rows.append([str(row["Monitoring_Site"]), str(int(row["Records"])),
                          f"{row['Mean_PM25']:.2f}", f"{row['Mean_Noise']:.2f}", f"{row['Waste_kg']:.2f}"])
    st = Table(site_rows, repeatRows=1)
    st.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0),colors.HexColor("#1769AA")),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("GRID",(0,0),(-1,-1),0.5,colors.HexColor("#CBD7E4")),
        ("PADDING",(0,0),(-1,-1),6)
    ]))
    story.append(st)
    story.append(Spacer(1, 10))
    story.append(Paragraph("Thresholds and flags in this dashboard are configurable screening indicators, not official limits.",
                           styles["Italic"]))
    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()
# 6. Page routing and filter state callbacks
@app.callback(Output("page-content", "children"), Input("url", "pathname"),
              Input("filter-store", "data"))
def render_page(pathname, filter_data):
    filter_data = filter_data or {}
    data = filtered_data(
        filter_data.get("sites", SITES),
        filter_data.get("categories", CATEGORIES),
        filter_data.get("start", str(DATE_MIN)),
        filter_data.get("end", str(DATE_MAX))
    )
    pathname = pathname or "/"
    if pathname == "/filters":
        return page_filters()
    if pathname == "/indicators":
        return page_indicators(data)
    if pathname == "/alerts":
        return page_alerts(data)
    if pathname == "/analytics":
        return page_analytics(data)
    if pathname == "/records":
        return page_records(data)
    if pathname == "/reports":
        return page_reports(data)
    return page_overview(data)

@app.callback(
    Output("filter-store", "data"),
    Output("filter-confirmation", "children"),
    Input("apply-filters", "n_clicks"),
    State("site-filter", "value"),
    State("category-filter", "value"),
    State("date-filter", "start_date"),
    State("date-filter", "end_date"),
    prevent_initial_call=True
)
def apply_filters(n_clicks, sites, categories, start_date, end_date):
    state = {
        "sites": sites or [],
        "categories": categories or [],
        "start": start_date or str(DATE_MIN),
        "end": end_date or str(DATE_MAX)
    }
    return state, "Filters applied. Open another page using the sidebar to view the filtered results."

@app.callback(
    Output("alert-results", "children"),
    Input("check-alerts", "n_clicks"),
    State("pm-threshold", "value"),
    State("noise-threshold", "value"),
    State("filter-store", "data"),
    prevent_initial_call=True
)
def show_alerts(n_clicks, pm_limit, noise_limit, filter_data):
    filter_data = filter_data or {}
    data = filtered_data(filter_data.get("sites", SITES), filter_data.get("categories", CATEGORIES),
                         filter_data.get("start", str(DATE_MIN)), filter_data.get("end", str(DATE_MAX)))
    pm_limit = 35 if pm_limit is None else pm_limit
    noise_limit = 70 if noise_limit is None else noise_limit
    pm_alerts = data[data["PM25_ug_m3"] > pm_limit]
    noise_alerts = data[data["Noise_Level_dB"] > noise_limit]
    return html.Div([
        html.H4(f"PM2.5 records above {pm_limit}: {len(pm_alerts)}"),
        html.H4(f"Noise records above {noise_limit}: {len(noise_alerts)}"),
        html.P("These flags identify records for review; they do not establish a health diagnosis or regulatory violation.")
    ])

@app.callback(
    Output("pdf-download", "data"),
    Input("generate-pdf", "n_clicks"),
    State("filter-store", "data"),
    prevent_initial_call=True
)
def download_pdf(n_clicks, filter_data):
    filter_data = filter_data or {}
    data = filtered_data(filter_data.get("sites", SITES), filter_data.get("categories", CATEGORIES),
                         filter_data.get("start", str(DATE_MIN)), filter_data.get("end", str(DATE_MAX)))
    return dcc.send_bytes(build_pdf(data), "environmental_monitoring_report.pdf")
# 7. Run the dashboard
# Open the local URL printed below (usually http://127.0.0.1:8050).
# Stop the server with Kernel -> Interrupt when finished.
app.run(debug=False, host="127.0.0.1", port=8050)
