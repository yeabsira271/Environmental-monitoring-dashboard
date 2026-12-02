"""
Group 4 Environmental Monitoring Dashboard
Standalone Dash application for Render deployment.
"""
import os
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from dash import Dash, dcc, html, Input, Output, State, dash_table

DATA_FILE = "data set.xlsx"
SHEET_NAME = "Group 4 Environment"

# Load and prepare the supplied Group 4 worksheet.
df_raw = pd.read_excel(DATA_FILE, sheet_name=SHEET_NAME)
df_clean = df_raw.copy()
df_clean["Date"] = pd.to_datetime(df_clean["Date"], errors="coerce")

numeric_columns = [
    "Temperature_C", "Humidity_Percent", "PM25_ug_m3",
    "Noise_Level_dB", "Water_pH", "Waste_Collected_kg"
]
for col in numeric_columns:
    df_clean[col] = pd.to_numeric(df_clean[col], errors="coerce")

df_clean = df_clean.drop_duplicates().copy()
df_clean = df_clean.dropna(subset=["Date"]).copy()

site_options = sorted(df_clean["Monitoring_Site"].dropna().unique().tolist())
category_options = sorted(df_clean["Air_Quality_Category"].dropna().unique().tolist())
min_date = df_clean["Date"].min().date()
max_date = df_clean["Date"].max().date()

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
        end_exclusive = pd.to_datetime(end_date) + pd.Timedelta(days=1)
        result = result[result["Date"] < end_exclusive]
    return result

# Blue-and-white theme
BLUE = "#1D4ED8"
DARK_BLUE = "#163A5F"
LIGHT_BLUE = "#EFF6FF"
BACKGROUND = "#F4F7FC"
WHITE = "#FFFFFF"
TEXT = "#334155"

app = Dash(__name__)
app.title = "Group 4 | Environmental Monitoring"

card_style = {
    "backgroundColor": WHITE, "padding": "20px",
    "borderRadius": "14px", "boxShadow": "0 3px 12px rgba(0,0,0,0.06)",
    "flex": "1", "minWidth": "175px", "textAlign": "center"
}
panel_style = {
    "backgroundColor": WHITE, "padding": "10px",
    "borderRadius": "14px", "boxShadow": "0 3px 12px rgba(0,0,0,0.05)",
    "flex": "1", "minWidth": "340px"
}
filter_style = {
    "backgroundColor": WHITE, "padding": "16px",
    "borderRadius": "12px", "flex": "1", "minWidth": "210px"
}

def style_chart(fig):
    fig.update_layout(
        template="plotly_white",
        font=dict(family="Arial", color=TEXT),
        title_font=dict(size=17, color=DARK_BLUE),
        margin=dict(l=40, r=25, t=60, b=45),
        hoverlabel=dict(bgcolor=WHITE)
    )
    return fig

app.layout = html.Div(
    style={
        "backgroundColor": BACKGROUND, "minHeight": "100vh",
        "padding": "24px", "fontFamily": "Arial, sans-serif",
        "color": TEXT
    },
    children=[
        html.Div([
            html.H1("Environmental Monitoring Dashboard",
                    style={"color": DARK_BLUE, "marginBottom": "4px"}),
            html.P("GROUP 4 | ENVIRONMENTAL ANALYSIS",
                   style={"color": "#64748B", "letterSpacing": "1px"})
        ]),
        html.Hr(style={"borderColor": "#DCE5F1"}),

        html.H2("Dashboard Filters", style={"color": DARK_BLUE}),
        html.Div([
            html.Div([
                html.Label("Monitoring Site"),
                dcc.Dropdown(
                    id="site-filter",
                    options=[{"label": s, "value": s} for s in site_options],
                    value=site_options, multi=True,
                    placeholder="Select monitoring site"
                )
            ], style=filter_style),
            html.Div([
                html.Label("Air Quality Category"),
                dcc.Dropdown(
                    id="quality-filter",
                    options=[{"label": c, "value": c} for c in category_options],
                    value=category_options, multi=True,
                    placeholder="Select category"
                )
            ], style=filter_style),
            html.Div([
                html.Label("Date Range"),
                dcc.DatePickerRange(
                    id="date-filter",
                    min_date_allowed=min_date, max_date_allowed=max_date,
                    start_date=min_date, end_date=max_date,
                    display_format="DD/MM/YYYY"
                )
            ], style=filter_style)
        ], style={"display": "flex", "gap": "14px", "flexWrap": "wrap"}),

        html.Br(),
        html.Div([
            html.Button(
                "Reset Filters", id="reset-button", n_clicks=0,
                style={"backgroundColor": BLUE, "color": WHITE,
                       "padding": "10px 20px", "border": "none",
                       "borderRadius": "7px", "cursor": "pointer",
                       "fontWeight": "bold"}
            ),
            html.Span(id="active-filter-text",
                      style={"marginLeft": "16px", "color": "#64748B"})
        ]),
        html.Br(),

        html.H2("Key Performance Indicators", style={"color": DARK_BLUE}),
        html.Div([
            html.Div([html.P("AVERAGE PM2.5"), html.H2(id="kpi-pm25", style={"color": BLUE}), html.Small("µg/m³")], style=card_style),
            html.Div([html.P("AVERAGE TEMPERATURE"), html.H2(id="kpi-temperature", style={"color": BLUE}), html.Small("°C")], style=card_style),
            html.Div([html.P("TOTAL WASTE COLLECTED"), html.H2(id="kpi-waste", style={"color": BLUE}), html.Small("kg")], style=card_style),
            html.Div([html.P("TOTAL RECORDS"), html.H2(id="kpi-records", style={"color": BLUE}), html.Small("observations")], style=card_style)
        ], style={"display": "flex", "gap": "14px", "flexWrap": "wrap"}),

        html.Br(),
        html.Div(id="record-summary", style={"color": "#64748B", "fontWeight": "bold"}),

        html.H2("Required Environmental Visualizations", style={"color": DARK_BLUE}),
        html.Div([
            html.Div(dcc.Graph(id="pm25-chart", config={"displaylogo": False, "modeBarButtonsToRemove": ["toggleSpikelines"]}), style=panel_style),
            html.Div(dcc.Graph(id="temperature-chart", config={"displaylogo": False, "modeBarButtonsToRemove": ["toggleSpikelines"]}), style=panel_style)
        ], style={"display": "flex", "gap": "14px", "flexWrap": "wrap"}),
        html.Div(dcc.Graph(id="air-quality-chart", config={"displaylogo": False}), style=panel_style),

        html.H2("Additional Environmental Analysis", style={"color": DARK_BLUE}),
        html.Div([
            html.Div(dcc.Graph(id="noise-chart", config={"displaylogo": False}), style=panel_style),
            html.Div(dcc.Graph(id="humidity-chart", config={"displaylogo": False}), style=panel_style)
        ], style={"display": "flex", "gap": "14px", "flexWrap": "wrap"}),
        html.Div([
            html.Div(dcc.Graph(id="ph-chart", config={"displaylogo": False}), style=panel_style),
            html.Div(dcc.Graph(id="correlation-chart", config={"displaylogo": False}), style=panel_style)
        ], style={"display": "flex", "gap": "14px", "flexWrap": "wrap"}),

        html.H2("Environmental Records", style={"color": DARK_BLUE}),
        html.Div([
            dash_table.DataTable(
                id="environment-table",
                columns=[{"name": c, "id": c} for c in df_clean.columns],
                data=[], page_size=10, sort_action="native",
                filter_action="native",
                style_table={"overflowX": "auto"},
                style_header={"backgroundColor": DARK_BLUE, "color": WHITE, "fontWeight": "bold"},
                style_cell={"padding": "9px", "textAlign": "left", "minWidth": "100px", "fontSize": "12px"},
                style_data_conditional=[{"if": {"row_index": "odd"}, "backgroundColor": LIGHT_BLUE}]
            )
        ], style=panel_style),

        html.Br(),
        html.Button(
            "Download Filtered Data (CSV)", id="download-button", n_clicks=0,
            style={"backgroundColor": "#15803D", "color": WHITE,
                   "padding": "12px 20px", "border": "none",
                   "borderRadius": "8px", "cursor": "pointer",
                   "fontWeight": "bold"}
        ),
        dcc.Download(id="download-data"),
        html.Hr(),
        html.P("GROUP 4 | ENVIRONMENTAL MONITORING PROJECT",
               style={"textAlign": "center", "color": "#64748B", "fontSize": "13px"})
    ]
)

print("Dashboard layout is ready.")

def get_dashboard_filtered_data(sites, categories, start_date, end_date):
    # An empty selection means no records; None means no restriction.
    return filter_environmental_data(
        df_clean,
        sites=sites,
        categories=categories,
        start_date=start_date,
        end_date=end_date
    )

@app.callback(
    Output("kpi-pm25", "children"),
    Output("kpi-temperature", "children"),
    Output("kpi-waste", "children"),
    Output("kpi-records", "children"),
    Output("record-summary", "children"),
    Output("active-filter-text", "children"),
    Output("pm25-chart", "figure"),
    Output("temperature-chart", "figure"),
    Output("air-quality-chart", "figure"),
    Output("noise-chart", "figure"),
    Output("humidity-chart", "figure"),
    Output("ph-chart", "figure"),
    Output("correlation-chart", "figure"),
    Output("environment-table", "data"),
    Input("site-filter", "value"),
    Input("quality-filter", "value"),
    Input("date-filter", "start_date"),
    Input("date-filter", "end_date")
)
def update_dashboard(sites, categories, start_date, end_date):
    filtered = get_dashboard_filtered_data(
        sites, categories, start_date, end_date
    )

    if filtered.empty:
        empty_fig = go.Figure()
        empty_fig.add_annotation(
            text="No data for this filter selection", showarrow=False
        )
        style_chart(empty_fig)
        return (
            "—", "—", "—", "0",
            "No records found. Change the filters.",
            "No matching selection",
            empty_fig, empty_fig, empty_fig, empty_fig,
            empty_fig, empty_fig, empty_fig, []
        )

    # KPIs
    kpi_pm25 = f'{filtered["PM25_ug_m3"].mean():.2f}'
    kpi_temp = f'{filtered["Temperature_C"].mean():.2f}'
    kpi_waste = f'{filtered["Waste_Collected_kg"].sum():,.2f}'
    kpi_records = f"{len(filtered):,}"

    # 1. PM2.5 by site
    pm25_data = filtered.groupby("Monitoring_Site", as_index=False)["PM25_ug_m3"].mean()
    fig1 = px.bar(
        pm25_data, x="Monitoring_Site", y="PM25_ug_m3",
        color="PM25_ug_m3", color_continuous_scale="Blues",
        text_auto=".2f", title="Average PM2.5 by Monitoring Site",
        labels={"Monitoring_Site": "Monitoring Site", "PM25_ug_m3": "PM2.5 (µg/m³)"}
    )
    style_chart(fig1)

    # 2. Temperature over time
    temp_data = filtered.groupby("Date", as_index=False)["Temperature_C"].mean()
    fig2 = px.line(
        temp_data, x="Date", y="Temperature_C", markers=True,
        title="Temperature Changes Over Time",
        labels={"Date": "Date", "Temperature_C": "Temperature (°C)"}
    )
    fig2.update_traces(line=dict(color=BLUE, width=2.5), marker=dict(size=6))
    style_chart(fig2)

    # 3. Air-quality category distribution
    quality_data = filtered["Air_Quality_Category"].value_counts().rename_axis(
        "Air Quality Category"
    ).reset_index(name="Frequency")
    fig3 = px.pie(
        quality_data, names="Air Quality Category", values="Frequency",
        hole=0.4, title="Air Quality Category Distribution",
        color_discrete_sequence=["#1D4ED8", "#60A5FA", "#BFDBFE", "#93C5FD"]
    )
    fig3.update_traces(textinfo="label+percent")
    style_chart(fig3)

    # 4. Average noise by site
    noise_data = filtered.groupby("Monitoring_Site", as_index=False)["Noise_Level_dB"].mean()
    fig4 = px.bar(
        noise_data, x="Monitoring_Site", y="Noise_Level_dB",
        color="Noise_Level_dB", color_continuous_scale="Blues",
        title="Average Noise Level by Site",
        labels={"Monitoring_Site": "Monitoring Site", "Noise_Level_dB": "Noise Level (dB)"}
    )
    style_chart(fig4)

    # 5. Humidity over time
    humidity_data = filtered.groupby("Date", as_index=False)["Humidity_Percent"].mean()
    fig5 = px.line(
        humidity_data, x="Date", y="Humidity_Percent", markers=True,
        title="Humidity Trends Over Time",
        labels={"Date": "Date", "Humidity_Percent": "Humidity (%)"}
    )
    fig5.update_traces(line=dict(color="#2563EB", width=2.5))
    style_chart(fig5)

    # 6. Water pH distribution by site
    fig6 = px.box(
        filtered, x="Monitoring_Site", y="Water_pH",
        color="Monitoring_Site", title="Water pH Distribution by Site",
        labels={"Monitoring_Site": "Monitoring Site", "Water_pH": "Water pH"}
    )
    fig6.update_layout(showlegend=False)
    style_chart(fig6)

    # 7. Correlation heatmap
    corr_cols = [
        "Temperature_C", "Humidity_Percent", "PM25_ug_m3",
        "Noise_Level_dB", "Water_pH", "Waste_Collected_kg"
    ]
    corr = filtered[corr_cols].corr()
    fig7 = px.imshow(
        corr, text_auto=".2f", color_continuous_scale="Blues",
        zmin=-1, zmax=1, aspect="auto",
        title="Correlation Between Environmental Variables"
    )
    style_chart(fig7)

    # Table dates and missing values prepared for JSON serialization
    table_df = filtered.copy()
    table_df["Date"] = table_df["Date"].dt.strftime("%Y-%m-%d")
    table_df = table_df.astype(object).where(pd.notna(table_df), None)

    site_count = len(sites) if sites is not None else len(site_options)
    category_count = len(categories) if categories is not None else len(category_options)
    summary = f"Displaying {len(filtered):,} of {len(df_clean):,} environmental records."
    active = (
        f"Selected sites: {site_count} | Categories: {category_count} | "
        f"Dates: {start_date or 'Not set'} to {end_date or 'Not set'}"
    )

    return (
        kpi_pm25, kpi_temp, kpi_waste, kpi_records,
        summary, active,
        fig1, fig2, fig3, fig4, fig5, fig6, fig7,
        table_df.to_dict("records")
    )

print("Dashboard callback created.")

@app.callback(
    Output("site-filter", "value"),
    Output("quality-filter", "value"),
    Output("date-filter", "start_date"),
    Output("date-filter", "end_date"),
    Input("reset-button", "n_clicks"),
    prevent_initial_call=True
)
def reset_dashboard_filters(n_clicks):
    return site_options, category_options, min_date, max_date


@app.callback(
    Output("download-data", "data"),
    Input("download-button", "n_clicks"),
    State("site-filter", "value"),
    State("quality-filter", "value"),
    State("date-filter", "start_date"),
    State("date-filter", "end_date"),
    prevent_initial_call=True
)
def download_dashboard_data(n_clicks, sites, categories, start_date, end_date):
    export_df = get_dashboard_filtered_data(
        sites, categories, start_date, end_date
    )
    return dcc.send_data_frame(
        export_df.to_csv,
        "Group4_Filtered_Environmental_Data.csv",
        index=False
    )

print("Reset and CSV export callbacks created.")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8050))
    app.run(host="0.0.0.0", port=port, debug=False)
server = app.server
