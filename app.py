import io
import base64
import pathlib

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

import dash
from dash import dcc, html, Input, Output, State
import dash_bootstrap_components as dbc

# ── Embedded demo Excel (base64) ─────────────────────────────────────────────
DEMO_EXCEL_B64 = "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"
DEMO_DATA_URI  = f"data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{DEMO_EXCEL_B64}"

# ── App setup ────────────────────────────────────────────────────────────────
app = dash.Dash(
    __name__,
    external_stylesheets=[
        dbc.themes.BOOTSTRAP,
        "https://fonts.googleapis.com/css2?family=Space+Mono:wght@400;700&family=DM+Sans:wght@300;400;600&display=swap",
    ],
    title="Speed Tracker",
    meta_tags=[
        {"name": "viewport", "content": "width=device-width, initial-scale=1.0"}
    ],
)
server = app.server

# ── Colour palette ───────────────────────────────────────────────────────────
CLR_BG      = "#0d0f14"
CLR_SURFACE = "#161922"
CLR_BORDER  = "#242736"
CLR_ACCENT  = "#f5c518"
CLR_RED     = "#e84040"
CLR_BLUE    = "#3d9aff"
CLR_TEXT    = "#e8eaf0"
CLR_MUTED   = "#6b7280"

CARD_STYLE = {
    "background": CLR_SURFACE,
    "border": f"1px solid {CLR_BORDER}",
    "borderRadius": "12px",
    "padding": "20px",
    "marginBottom": "16px",
}

LABEL_STYLE = {
    "color": CLR_MUTED,
    "fontSize": "11px",
    "fontFamily": "Space Mono, monospace",
    "fontWeight": "700",
    "letterSpacing": "1.5px",
    "textTransform": "uppercase",
    "marginBottom": "8px",
    "display": "block",
}

# ── Layout ────────────────────────────
app.layout = html.Div(
    className="app-root",
    style={"background": CLR_BG, "minHeight": "100vh", "fontFamily": "DM Sans, sans-serif"},
    children=[

        # ── Top bar ──────────────────────────────────────────────────────────
        html.Div(
            className="topbar",
            style={
                "background": CLR_SURFACE,
                "borderBottom": f"1px solid {CLR_BORDER}",
                "padding": "16px 32px",
                "display": "flex",
                "alignItems": "center",
                "gap": "16px",
                "position": "relative",
            },
            children=[
                # Hamburger (mobile only — shown via CSS)
                html.Button(
                    "☰",
                    id="sidebar-toggle",
                    className="sidebar-toggle",
                    style={
                        "background": "none",
                        "border": f"1px solid {CLR_BORDER}",
                        "borderRadius": "6px",
                        "color": CLR_ACCENT,
                        "fontSize": "18px",
                        "padding": "4px 10px",
                        "cursor": "pointer",
                        "display": "none",   # hidden on desktop; shown in CSS media query
                    },
                ),
                html.Div("⬡", style={"color": CLR_ACCENT, "fontSize": "24px"}),
                html.Div([
                    html.Span("SPEED",  style={"color": CLR_ACCENT,  "fontFamily": "Space Mono, monospace", "fontWeight": "700", "fontSize": "20px"}),
                    html.Span(" TRACKER", style={"color": CLR_TEXT, "fontFamily": "Space Mono, monospace", "fontWeight": "700", "fontSize": "20px"}),
                ]),
                html.Div("GPS Fleet Visualisation", style={"color": CLR_MUTED, "fontSize": "13px", "marginLeft": "8px"}),
            ],
        ),

        # ── Body (sidebar + main) ─────────────────────────────────────────────
        html.Div(
            className="body-wrapper",
            style={"display": "flex", "height": "calc(100vh - 61px)", "position": "relative"},
            children=[

                # Overlay for mobile (click to close sidebar)
                html.Div(id="sidebar-overlay", className="sidebar-overlay"),

                # ── LEFT PANEL (filters) ──────────────────────────────────────
                html.Div(
                    id="left-panel",
                    className="left-panel",
                    style={
                        "width": "320px",
                        "minWidth": "320px",
                        "background": CLR_SURFACE,
                        "borderRight": f"1px solid {CLR_BORDER}",
                        "padding": "24px 20px",
                        "overflowY": "auto",
                    },
                    children=[

                        # Upload
                        html.Div(
                            style=CARD_STYLE | {"background": CLR_BG, "borderStyle": "dashed", "textAlign": "center", "cursor": "pointer"},
                            children=dcc.Upload(
                                id="upload-data",
                                children=html.Div([
                                    html.Div("↑", style={"fontSize": "32px", "color": CLR_ACCENT}),
                                    html.Div("Upload Excel File", style={"color": CLR_TEXT, "fontWeight": "600", "marginTop": "6px"}),
                                    html.Div(".xlsx · .xls", style={"color": CLR_MUTED, "fontSize": "12px", "marginTop": "4px"}),
                                ]),
                                accept=".xlsx,.xls",
                                style={"width": "100%"},
                            ),
                        ),

                        html.Div([
                            html.P(
                                "Download 'ALL REPORTS' from the Tramigo Cloud in the Excel Format",
                                style={**LABEL_STYLE, "color": CLR_ACCENT},
                            ),
                            html.P(
                                "REPORTS >> TRIP >> ALL REPORTS >> DOWNLOAD",
                                style={**LABEL_STYLE, "color": CLR_ACCENT, "fontSize": "9px"},
                            ),
                            html.P([
                                "If you are unable to access the Tramigo Cloud, ",
                                html.A(
                                    "download a demonstrative excel file here",
                                    href=DEMO_DATA_URI,
                                    download="demo_tramigo_report.xlsx",
                                    style={
                                        "color": CLR_BLUE,
                                        "textDecoration": "underline",
                                        "cursor": "pointer",
                                    },
                                ),
                            ],
                            style={**LABEL_STYLE, "color": CLR_MUTED, "fontSize": "9px", "lineHeight": "1.6"}),
                        ]),

                        html.Div(id="upload-status", style={"marginBottom": "16px"}),

                        # Device filter
                        html.Div(
                            style=CARD_STYLE,
                            children=[
                                html.Label("Device", style=LABEL_STYLE),
                                dcc.Dropdown(id="device-filter", multi=True, placeholder="All devices…", style={"fontSize": "13px"}),
                            ],
                        ),

                        # Date range
                        html.Div(
                            style=CARD_STYLE,
                            children=[
                                html.Label("Date Range", style=LABEL_STYLE),
                                dcc.DatePickerRange(
                                    id="date-range",
                                    display_format="DD MMM YYYY",
                                    style={"width": "100%"},
                                ),
                            ],
                        ),

                        # Time range
                        html.Div(
                            style=CARD_STYLE,
                            children=[
                                html.Label("Time of Day (Hour)", style=LABEL_STYLE),
                                dcc.RangeSlider(
                                    id="time-range",
                                    min=0, max=23, step=1,
                                    value=[0, 23],
                                    marks={h: {"label": str(h), "style": {"color": CLR_MUTED, "fontSize": "10px"}} for h in range(0, 24, 3)},
                                    tooltip={"placement": "bottom", "always_visible": True},
                                ),
                            ],
                        ),

                        # Speed limit
                        html.Div(
                            style=CARD_STYLE,
                            children=[
                                html.Label("Speed Limit (km/h)", style=LABEL_STYLE),
                                html.Div(
                                    style={"display": "flex", "alignItems": "center", "gap": "12px"},
                                    children=[
                                        dcc.Input(
                                            id="speed-limit",
                                            type="number",
                                            value=50,
                                            min=0, max=300, step=5,
                                            style={
                                                "background": CLR_BG,
                                                "color": CLR_ACCENT,
                                                "border": f"1px solid {CLR_BORDER}",
                                                "borderRadius": "8px",
                                                "padding": "8px 12px",
                                                "fontFamily": "Space Mono, monospace",
                                                "fontWeight": "700",
                                                "fontSize": "18px",
                                                "width": "100px",
                                            },
                                        ),
                                        html.Div("km/h", style={"color": CLR_MUTED, "fontSize": "12px"}),
                                    ],
                                ),
                            ],
                        ),

                        # Visualisation type
                        html.Div(
                            style=CARD_STYLE,
                            children=[
                                html.Label("Visualisation", style=LABEL_STYLE),
                                dcc.RadioItems(
                                    id="viz-type",
                                    options=[
                                        {"label": " Speed Heatmap",   "value": "heatmap"},
                                        {"label": " Speed vs Limit",  "value": "limit"},
                                        {"label": " Violations Only", "value": "violations"},
                                    ],
                                    value="heatmap",
                                    labelStyle={
                                        "display": "flex",
                                        "alignItems": "center",
                                        "gap": "8px",
                                        "color": CLR_TEXT,
                                        "fontSize": "13px",
                                        "padding": "8px 12px",
                                        "borderRadius": "6px",
                                        "cursor": "pointer",
                                        "marginBottom": "4px",
                                    },
                                    inputStyle={"accentColor": CLR_ACCENT},
                                ),
                            ],
                        ),

                        # Apply button
                        html.Button(
                            "UPDATE MAP",
                            id="apply-btn",
                            style={
                                "width": "100%",
                                "background": CLR_ACCENT,
                                "color": "#0d0f14",
                                "border": "none",
                                "borderRadius": "8px",
                                "padding": "12px",
                                "fontFamily": "Space Mono, monospace",
                                "fontWeight": "700",
                                "fontSize": "13px",
                                "letterSpacing": "1px",
                                "cursor": "pointer",
                            },
                        ),

                        # Close button (mobile only — shown via CSS)
                        html.Button(
                            "✕ Close Filters",
                            id="sidebar-close",
                            className="sidebar-close",
                            style={
                                "width": "100%",
                                "background": "transparent",
                                "color": CLR_MUTED,
                                "border": f"1px solid {CLR_BORDER}",
                                "borderRadius": "8px",
                                "padding": "10px",
                                "fontFamily": "Space Mono, monospace",
                                "fontSize": "12px",
                                "cursor": "pointer",
                                "marginTop": "12px",
                                "display": "none",   # hidden on desktop; shown in CSS
                            },
                        ),
                    ],
                ),

                # ── RIGHT PANEL ───────────────────────────────────────────────
                html.Div(
                    className="right-panel",
                    style={"flex": "1", "display": "flex", "flexDirection": "column", "overflow": "hidden"},
                    children=[
                        # KPI row
                        html.Div(
                            id="kpi-row",
                            className="kpi-row",
                            style={
                                "display": "flex",
                                "flexWrap": "wrap",
                                "gap": "1px",
                                "background": CLR_BORDER,
                                "borderBottom": f"1px solid {CLR_BORDER}",
                            },
                        ),

                        # Map
                        dcc.Graph(
                            id="map-graph",
                            className="map-graph",
                            style={"flex": "1"},
                            config={"scrollZoom": True, "displayModeBar": True},
                        ),

                        # Hidden store
                        dcc.Store(id="stored-data"),
                        dcc.Store(id="sidebar-open", data=False),
                    ],
                ),
            ],
        ),
    ],
)

# ── Helpers ───────────────────────────────────────────────────────────────────

MAP_STYLE = "open-street-map"

BASE_LAYOUT = dict(
    margin={"r": 0, "t": 40, "l": 0, "b": 0},
    paper_bgcolor=CLR_BG,
    plot_bgcolor=CLR_BG,
    font={"color": CLR_TEXT, "family": "DM Sans, sans-serif"},
    legend=dict(bgcolor=CLR_SURFACE, bordercolor=CLR_BORDER, borderwidth=1),
    coloraxis_colorbar=dict(bgcolor=CLR_SURFACE, tickcolor=CLR_TEXT),
)

def parse_contents(contents):
    content_type, content_string = contents.split(",")
    decoded = base64.b64decode(content_string)
    try:
        df = pd.read_excel(io.BytesIO(decoded))
        return df, None
    except Exception as e:
        return None, str(e)

def clean_and_prepare_df(df, speed_limit):
    df = df.copy()
    required_cols = ["Device Name", "Date and Time (UTC)", "Latitude", "Longitude", "Moving speed"]
    for col in required_cols:
        if col not in df.columns:
            raise ValueError(f"Missing required column: {col}")

    df["Date and Time (UTC)"] = pd.to_datetime(df["Date and Time (UTC)"], errors="coerce")

    if pd.api.types.is_string_dtype(df["Moving speed"]):
        df["Moving speed"] = df["Moving speed"].str.extract(r"([\d.]+)")[0].astype(float)
    else:
        df["Moving speed"] = pd.to_numeric(df["Moving speed"], errors="coerce")

    df.dropna(subset=required_cols, inplace=True)
    df = df.reset_index(drop=True)
    df["speeding"] = df["Moving speed"] >= speed_limit
    df["color"] = df["Moving speed"].apply(lambda x: "Speeding" if x >= speed_limit else "Within Limit")
    return df

def make_figure(df, viz_type, speed_limit, center):
    common = dict(
        lat="Latitude", lon="Longitude",
        size="Moving speed", size_max=18,
        hover_name="Device Name",
        hover_data={
            "Latitude": ":.6f",
            "Longitude": ":.6f",
            "Moving speed": ":.1f",
            "Date and Time (UTC)": True,
            "color": False,
        },
        map_style=MAP_STYLE,
        zoom=9,
        center=center,
    )

    if viz_type == "heatmap":
        fig = px.scatter_map(df, color="Moving speed", color_continuous_scale="Plasma",
                             title="Speed Heatmap — Moving Speed per Record", **common)
    elif viz_type == "limit":
        fig = px.scatter_map(df, color="color",
                             color_discrete_map={"Speeding": "red", "Within Limit": "blue"},
                             title=f"Speed vs Limit ({speed_limit} km/h)", **common)
    else:
        df_v = df[df["speeding"]].copy()
        if df_v.empty:
            fig = go.Figure().update_layout(
                **BASE_LAYOUT,
                title=f"No violations above {speed_limit} km/h",
                map={"style": MAP_STYLE, "center": center, "zoom": 9},
            )
            return fig
        fig = px.scatter_map(df_v, color="color", color_discrete_map={"Speeding": "red"},
                             title=f"Violations Only — {len(df_v)} records", **common)
    return fig

# ── Callbacks ─────────────────────────────────────────────────────────────────

# Toggle sidebar open/closed on mobile
app.clientside_callback(
    """
    function(open_clicks, close_clicks, overlay_clicks, current) {
        const triggered = dash_clientside.callback_context.triggered[0];
        if (!triggered) return current;
        const id = triggered.prop_id;
        if (id.includes('sidebar-toggle') || id.includes('sidebar-overlay') || id.includes('sidebar-close')) {
            return !current;
        }
        return current;
    }
    """,
    Output("sidebar-open", "data"),
    Input("sidebar-toggle", "n_clicks"),
    Input("sidebar-close", "n_clicks"),
    Input("sidebar-overlay", "n_clicks"),
    State("sidebar-open", "data"),
    prevent_initial_call=True,
)

app.clientside_callback(
    """
    function(is_open) {
        const panel   = document.getElementById('left-panel');
        const overlay = document.getElementById('sidebar-overlay');
        if (!panel || !overlay) return window.dash_clientside.no_update;
        if (is_open) {
            panel.classList.add('open');
            overlay.classList.add('visible');
        } else {
            panel.classList.remove('open');
            overlay.classList.remove('visible');
        }
        return window.dash_clientside.no_update;
    }
    """,
    Output("sidebar-open", "id"),   # dummy output — side-effect only
    Input("sidebar-open", "data"),
)


@app.callback(
    [Output("stored-data", "data"),
     Output("upload-status", "children"),
     Output("device-filter", "options"),
     Output("date-range", "min_date_allowed"),
     Output("date-range", "max_date_allowed"),
     Output("date-range", "start_date"),
     Output("date-range", "end_date")],
    Input("upload-data", "contents"),
    State("upload-data", "filename"),
    prevent_initial_call=True,
)
def store_upload(contents, filename):
    if contents is None:
        return dash.no_update

    df, err = parse_contents(contents)
    if err:
        return None, dbc.Alert(f"Error: {err}", color="danger"), [], None, None, None, None

    df = clean_and_prepare_df(df, 50)

    if df.empty:
        return None, dbc.Alert("No valid GPS data found after cleaning.", color="warning"), [], None, None, None, None

    devices  = sorted(df["Device Name"].dropna().unique().tolist())
    min_date = df["Date and Time (UTC)"].min().date().isoformat()
    max_date = df["Date and Time (UTC)"].max().date().isoformat()

    badge = html.Div(
        style={"background": "#1a2e1a", "border": "1px solid #2d5a2d", "borderRadius": "8px",
               "padding": "10px 14px", "fontSize": "12px", "color": "#6fcf6f"},
        children=[
            html.Div(f"✓ {filename}", style={"fontWeight": "600"}),
            html.Div(f"{len(df):,} records · {len(devices)} devices",
                     style={"color": CLR_MUTED, "marginTop": "2px"}),
        ],
    )

    return (
        df.to_json(date_format="iso", orient="split"),
        badge,
        [{"label": d, "value": d} for d in devices],
        min_date, max_date, min_date, max_date,
    )


@app.callback(
    [Output("map-graph", "figure"),
     Output("kpi-row", "children")],
    Input("apply-btn", "n_clicks"),
    Input("stored-data", "data"),
    State("device-filter", "value"),
    State("date-range", "start_date"),
    State("date-range", "end_date"),
    State("time-range", "value"),
    State("speed-limit", "value"),
    State("viz-type", "value"),
    prevent_initial_call=True,
)
def update_map(n_clicks, stored_json, devices, start_date, end_date, time_range, speed_limit, viz_type):
    if stored_json is None:
        empty_fig = go.Figure().update_layout(
            **BASE_LAYOUT,
            map={"style": MAP_STYLE, "zoom": 3, "center": {"lat": 5.6, "lon": -0.2}},
            annotations=[{"text": "Upload an Excel file to begin",
                          "xref": "paper", "yref": "paper", "x": 0.5, "y": 0.5,
                          "showarrow": False, "font": {"size": 18, "color": CLR_MUTED}}],
        )
        return empty_fig, []

    df = pd.read_json(io.StringIO(stored_json), orient="split")
    df["Date and Time (UTC)"] = pd.to_datetime(df["Date and Time (UTC)"])
    speed_limit = speed_limit or 50

    if devices:
        df = df[df["Device Name"].isin(devices)]
    if start_date:
        df = df[df["Date and Time (UTC)"].dt.date >= pd.to_datetime(start_date).date()]
    if end_date:
        df = df[df["Date and Time (UTC)"].dt.date <= pd.to_datetime(end_date).date()]
    if time_range:
        df = df[df["Date and Time (UTC)"].dt.hour.between(time_range[0], time_range[1])]

    if df.empty:
        empty_fig = go.Figure().update_layout(
            **BASE_LAYOUT,
            map={"style": MAP_STYLE, "zoom": 5, "center": {"lat": 5.6, "lon": -0.2}},
            annotations=[{"text": "No data matches the current filters",
                          "xref": "paper", "yref": "paper", "x": 0.5, "y": 0.5,
                          "showarrow": False, "font": {"size": 16, "color": CLR_MUTED}}],
        )
        return empty_fig, []

    df = clean_and_prepare_df(df, speed_limit)
    center = {"lat": df["Latitude"].mean(), "lon": df["Longitude"].mean()}
    fig = make_figure(df, viz_type, speed_limit, center)

    violations = int(df["speeding"].sum())
    total_pts  = len(df)
    pct        = violations / total_pts * 100 if total_pts else 0
    max_speed  = df["Moving speed"].max()
    avg_speed  = df["Moving speed"].mean()

    CLR_RED    = "#e84040"
    CLR_ACCENT = "#f5c518"
    CLR_MUTED  = "#6b7280"
    CLR_SURFACE= "#161922"

    def kpi_card(label, value, accent=CLR_ACCENT):
        return html.Div(
            className="kpi-card",
            style={"flex": "1", "padding": "14px 20px", "background": CLR_SURFACE, "textAlign": "center"},
            children=[
                html.Div(value, style={"fontSize": "22px", "fontWeight": "700",
                                       "fontFamily": "Space Mono, monospace", "color": accent}),
                html.Div(label, style={"fontSize": "11px", "color": CLR_MUTED,
                                       "fontFamily": "Space Mono, monospace",
                                       "letterSpacing": "1px", "textTransform": "uppercase",
                                       "marginTop": "2px"}),
            ],
        )

    kpis = [
        kpi_card("Locations",       f"{total_pts:,}"),
        kpi_card("Violations",      f"{violations:,}",  CLR_RED),
        kpi_card("Violation Rate",  f"{pct:.1f}%",      CLR_RED if pct > 10 else CLR_ACCENT),
        kpi_card("Peak Speed",      f"{max_speed:.1f} km/h"),
        kpi_card("Avg Speed",       f"{avg_speed:.1f} km/h"),
    ]

    return fig, kpis


if __name__ == "__main__":
    app.run(debug=True)