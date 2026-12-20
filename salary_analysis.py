"""Salary tracker: reads payslip PDFs (any supported provider), merges them by work month
and shows the result in a local web page.

    payslips/            PDFs, any sub-folder layout (see organize_payslips.py)
    perdiems.xlsx        optional, same layout as perdiems_template.xlsx
"""

import socket
import sys
import threading
import webbrowser
from pathlib import Path

import dash_bootstrap_components as dbc
import pandas as pd
import plotly.graph_objects as go
from dash import ALL, Dash, Input, Output, callback, ctx, dcc, html, no_update

import loader
from categories import CATEGORIES
from parsers import PARSERS, provider_label

PORT = 8050

# colours: fixed per series so a bar keeps its colour when the selection changes
CATEGORY_COLORS = {
    "salary": "#4C78A8", "overtime": "#72B7B2", "on_call": "#9D755D", "bonus": "#EECA3B",
    "holiday_pay": "#54A24B", "benefits_in_kind": "#B279A2", "in_kind_adjustment": "#D8BFDD",
    "onss": "#E45756", "special_ss": "#FF9DA6", "withholding_tax": "#F58518",
    "expenses": "#8CD17D", "meal_vouchers": "#BAB0AC", "net_recovery": "#86BCB6", "other": "#CFCFCF",
}
TOTAL_COLORS = {"net": "#1F3B5C", "net_total": "#0F6B5B", "gross": "#7A98C2", "taxable": "#A9BEDB",
                "net_mission": "#C9A227", "perdiem": "#E0B84A", "spent": "#C0504D"}
PALETTE = ["#4C78A8", "#F58518", "#E45756", "#72B7B2", "#54A24B", "#EECA3B",
           "#B279A2", "#FF9DA6", "#9D755D", "#BAB0AC"]
EMPLOYER_COLORS = ["#4C78A8", "#E8872B", "#54A24B", "#B279A2"]

MODES = [
    {"label": "Totals", "value": "totals"},
    {"label": "Merged categories", "value": "categories"},
    {"label": "Payslip lines", "value": "raw"},
]
VIEWS = [
    {"label": "12 months", "value": 12},
    {"label": "24 months", "value": 24},
    {"label": "All", "value": 0},
]


def base_dir():
    """Folder holding payslips/ and perdiems.xlsx."""
    return Path(__file__).resolve().parent


def pick_folder(base):
    """payslips/ or payslips_<name>/ (several people -> ask)."""
    folders = sorted(p for p in base.iterdir() if p.is_dir() and p.name.lower().startswith("payslips"))
    if not folders:
        print("No 'payslips' folder found next to the program.")
        print("Create it and put your payslip PDFs inside (any sub-folders).")
        return None
    if len(folders) == 1:
        return folders[0]
    print("Several payslip folders found. Please select one.")
    for i, f in enumerate(folders):
        print(f"  {i} - {f.name}")
    try:
        return folders[int(input())]
    except (ValueError, IndexError):
        print("Wrong value...")
        return None


def free_port(start):
    for port in range(start, start + 20):
        with socket.socket() as s:
            if s.connect_ex(("127.0.0.1", port)) != 0:
                return port
    return start


def load_data():
    base = base_dir()
    folder = pick_folder(base)
    if folder is None:
        return None
    print(f"\nFolder: {folder.name}   (formats: {', '.join(p.label for p in PARSERS)})")
    payslips = loader.read_payslips(folder)
    if not payslips:
        print("No readable payslip found.")
        return None
    table, labels = loader.build_table(payslips)
    emps = loader.employers(payslips)
    print(f"{len(payslips)} payslips, {table.shape[1]} months "
          f"({table.columns[0]:%Y-%m} to {table.columns[-1]:%Y-%m})")
    for e in emps:
        print(f"  {e.name}: {e.first:%Y-%m} to {e.last:%Y-%m}")
    print("\nLoading perdiems...")
    table, labels = loader.add_perdiems(table, labels, base / "perdiems.xlsx")
    return dict(table=table, labels=labels, employers=emps,
                mapping=loader.line_mapping(payslips), count=len(payslips))


def color_of(key, raw_keys):
    if key.startswith("cat:"):
        return CATEGORY_COLORS.get(key[4:], "#999999")
    if key in TOTAL_COLORS:
        return TOTAL_COLORS[key]
    return PALETTE[raw_keys.index(key) % len(PALETTE)] if key in raw_keys else "#999999"


LEGAL_FORMS = {"SA", "NV", "BV", "SRL", "SPRL", "BVBA", "SCRL", "VZW", "ASBL", "SC"}


def nice_name(name):
    """'ION BEAM APPLICATIONS' -> 'Ion Beam Applications', 'SA AEROSPACELAB' -> 'SA Aerospacelab'."""
    if not name.isupper():
        return name
    return " ".join(w if w in LEGAL_FORMS else w.capitalize() for w in name.split())


def employer_cards(emps):
    cards = []
    for i, e in enumerate(emps):
        start = f"{e.start:%d %b %Y}" if e.start else f"{e.first:%b %Y}"
        months = (e.last.year - e.first.year) * 12 + e.last.month - e.first.month + 1
        cards.append(html.Div(className="employer-card", style={"border-left-color": EMPLOYER_COLORS[i % 4]}, children=[
            html.Div(nice_name(e.name), className="name"),
            html.Div(f"{start}  →  {e.last:%b %Y}", className="dates"),
            html.Div(f"{months} months · {provider_label(e.provider)} · {e.payslips} payslips", className="meta"),
        ]))
    return html.Div(cards, style={"display": "flex", "gap": "14px", "flex-wrap": "wrap", "margin-bottom": "16px"})


def mapping_table(rows):
    body, last = [], None
    for cat, provider, code, label in rows:
        head = html.Td(cat if cat != last else "", style={"font-weight": 600, "white-space": "nowrap"})
        last = cat
        body.append(html.Tr([head, html.Td(provider), html.Td(code), html.Td(label)]))
    return dbc.Table([html.Thead(html.Tr([html.Th("Merged name"), html.Th("Provider"),
                                          html.Th("Code"), html.Th("Printed on the payslip")])),
                      html.Tbody(body)], size="sm", hover=True, className="mb-0")


def build_app(data, mode="totals", view=0):
    table, labels, emps = data["table"], data["labels"], data["employers"]
    months = table.columns
    last = len(months) - 1
    raw_keys = sorted(k for k in table.index if ":" in k and not k.startswith("cat:"))
    marks = {i: str(m.year) for i, m in enumerate(months) if m.month == 1}
    totals_default = "net_total" if "net_total" in table.index else "net"

    app = Dash(external_stylesheets=[dbc.themes.FLATLY], title="Salary data",
               assets_folder=str(base_dir() / "assets"))
    app.layout = dbc.Container(fluid=True, style={"padding": "22px 28px"}, children=[
        html.H2("Salary history", className="page-title"),
        html.Div(f"{data['count']} payslips · {months[0]:%b %Y} – {months[-1]:%b %Y}", className="page-subtitle"),
        employer_cards(emps),
        dbc.Row([
            dbc.Col(dbc.Card(dbc.CardBody([
                html.H6("Show"),
                dbc.RadioItems(id="mode", options=MODES, value=mode, inline=True,
                               className="btn-group", inputClassName="btn-check",
                               labelClassName="btn btn-outline-primary btn-sm",
                               labelCheckedClassName="active"),
                dcc.Dropdown(id="code-selection", multi=True, searchable=True, maxHeight=380,
                             style={"margin-top": "10px"}),
                html.H6("Months displayed"),
                dbc.RadioItems(id="view", options=VIEWS, value=view, inline=True,
                               className="btn-group", inputClassName="btn-check",
                               labelClassName="btn btn-outline-secondary btn-sm",
                               labelCheckedClassName="active"),
                html.H6("Average over"),
                dcc.RangeSlider(0, last, 1, value=[0, last], marks=marks, allowCross=False,
                                id="slider-average"),
                dbc.ButtonGroup([dbc.Button("All", id={"type": "avg-btn", "index": -1},
                                            outline=True, color="secondary", size="sm")] +
                                [dbc.Button(nice_name(e.name),
                                            id={"type": "avg-btn", "index": i},
                                            outline=True, color="secondary", size="sm")
                                 for i, e in enumerate(emps)],
                                style={"margin-top": "8px", "flex-wrap": "wrap"}),
                html.Div(id="average-range", style={"margin-top": "12px", "color": "#6b7686", "font-size": ".85rem"}),
                html.Div(id="average-table", style={"margin-top": "4px"}),
            ]), className="panel"), width=12, lg=3),
            dbc.Col(dbc.Card(dbc.CardBody(
                dcc.Graph(id="chart", style={"height": "700px"}, config={"displaylogo": False})),
                className="panel"), width=12, lg=9),
        ], className="g-3"),
        dbc.Accordion([dbc.AccordionItem(mapping_table(data["mapping"]),
                                         title="How lines of the different payslip formats were merged")],
                      start_collapsed=True, className="mt-3"),
    ])

    @callback(Output("code-selection", "options"), Output("code-selection", "value"),
              Input("mode", "value"))
    def set_options(mode):
        options = loader.ordered_options(table, labels, mode)
        keys = [k for _, k in options]
        if mode == "totals":
            value = [totals_default]
        elif mode == "categories":
            value = [k for k in keys if k != "cat:net_recovery" and table.loc[k].abs().sum() > 0]
        else:
            value = keys[:1]
        return [{"label": label, "value": key} for label, key in options], value

    @callback(Output("slider-average", "value"),
              Input({"type": "avg-btn", "index": ALL}, "n_clicks"), prevent_initial_call=True)
    def pick_employer(_):
        index = ctx.triggered_id["index"] if ctx.triggered_id else -1
        if index < 0:
            return [0, last]
        e = emps[index]
        inside = [i for i, m in enumerate(months) if e.first <= m <= e.last]
        return [inside[0], inside[-1]] if inside else no_update

    @callback(Output("chart", "figure"), Output("average-range", "children"),
              Output("average-table", "children"),
              Input("code-selection", "value"), Input("slider-average", "value"), Input("view", "value"))
    def update(selected, window, view_months):
        selected = [k for k in (selected or []) if k in table.index]
        x0, x1 = months[window[0]], months[window[1]]
        n = window[1] - window[0] + 1
        half = pd.Timedelta(days=15.5)

        fig = go.Figure()
        for key in selected:
            fig.add_bar(x=months, y=table.loc[key], name=labels.get(key, key),
                        marker_color=color_of(key, raw_keys),
                        hovertemplate="%{y:,.2f} €")

        # visible range
        view_start = months[max(0, last - view_months + 1)] if view_months else months[0]
        # employer periods (month granularity), label above the chart
        for i, e in enumerate(emps):
            color = EMPLOYER_COLORS[i % 4]
            fig.add_shape(type="rect", xref="x", yref="paper", x0=e.first - half, x1=e.last + half,
                          y0=0, y1=1, fillcolor=color, opacity=0.10, line_width=0, layer="below")
            fig.add_shape(type="line", xref="x", yref="paper", x0=e.first - half, x1=e.last + half,
                          y0=1.0, y1=1.0, line=dict(color=color, width=4))
            label_x = max(e.first, view_start)
            if label_x <= e.last:
                fig.add_annotation(x=label_x - half, xref="x", y=1.0, yref="paper", yanchor="bottom",
                                   xanchor="left", showarrow=False, font=dict(size=12, color=color),
                                   text=f"<b>{nice_name(e.name)}</b>")

        # year separators (between December and January)
        for m in months:
            if m.month == 1 and m != months[0]:
                fig.add_vline(x=m - half, line_width=1, line_color="#c9d0db")

        # average window + mean lines (lines only if the chart is not too busy)
        if window != [0, last]:      # shade the average window only when it is a part of the history
            fig.add_vrect(x0=x0 - half, x1=x1 + half, fillcolor="grey", opacity=0.15, line_width=0, layer="below")
        means = {k: table.loc[k].iloc[window[0]:window[1] + 1].mean() for k in selected}
        if 0 < len(selected) <= 2:
            for key, value in means.items():
                fig.add_hline(y=value, line_dash="dot", line_color="#555", annotation_position="top right",
                              annotation_text=f"avg {value:,.0f} €", annotation_font_size=11)

        shown = [m for m in months if m >= view_start]
        if len(shown) > 30:      # many months: vertical "Sep 2022" labels
            tick_text, angle = [f"{m:%b %Y}" for m in months], -90
        else:                    # few months: horizontal, year printed under January
            tick_text = [f"{m:%b}<br><b>{m:%Y}</b>" if (m.month == 1 or m == shown[0]) else f"{m:%b}"
                         for m in months]
            angle = 0
        fig.update_layout(
            template="plotly_white", barmode="relative", hovermode="x unified",
            margin=dict(t=58, l=60, r=20, b=40), bargap=0.25,
            yaxis=dict(title="Amount [€]", tickformat=",.0f", gridcolor="#e8ecf2", zeroline=True,
                       zerolinecolor="#8793a4", zerolinewidth=1),
            xaxis=dict(tickmode="array", tickvals=list(months), ticktext=tick_text, tickangle=angle,
                       range=[view_start - half, months[-1] + half], showgrid=False, tickfont=dict(size=11)),
            legend=dict(orientation="h", y=-0.2, x=0, yanchor="top", title_text=""),
            font=dict(family="Segoe UI, system-ui, sans-serif"),
        )

        info = f"{x0:%b %Y} – {x1:%b %Y} · {n} month{'s' if n > 1 else ''}"
        rows = [html.Tr([html.Td([html.Span(className="swatch",
                                            style={"background": color_of(k, raw_keys)}),
                                  labels.get(k, k)]),
                         html.Td(f"{v:,.0f} €")]) for k, v in means.items()]
        return fig, info, dbc.Table(html.Tbody(rows), className="avg-table mb-0", borderless=True)

    return app


def main():
    data = load_data()
    if data is None:
        input("\nPress Enter to close.")
        return
    app = build_app(data)
    port = free_port(PORT)
    print(f"\nOpening http://127.0.0.1:{port}/  (close this window to stop)")
    threading.Timer(1, lambda: webbrowser.open_new(f"http://127.0.0.1:{port}/")).start()
    app.run(debug=False, port=port)


if __name__ == "__main__":
    main()
