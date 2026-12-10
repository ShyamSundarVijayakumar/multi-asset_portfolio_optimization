"""
Dashboard Theme
---------------
The shared look of the two HTML dashboards (Master_Dashboard.html and Master_Risk_Dashboard.html):
one page layout (header, KPI cards, tabs, cards, sortable tables) with a light and a dark mode, and
one Plotly template with the chart colours.

Colours follow a validated data-viz palette: eight categorical hues in a fixed order (each with a
light- and a dark-mode step), a one-hue sequential ramp, a blue <-> red diverging scale with a grey
midpoint, and grey for categories past the eighth. The dark mode follows the system setting and
can be switched with the button in the header; it swaps every chart colour for its dark-mode step.
The pages work on their own and inside an iframe (e.g. the Streamlit app).
"""
import html
import json
import math
import re
from datetime import datetime

import plotly.graph_objects as go
import plotly.io as pio
from plotly.offline import get_plotlyjs_version

FONT = 'system-ui, -apple-system, "Segoe UI", Roboto, Helvetica, Arial, sans-serif'

# categorical slots 1-8: blue, orange, aqua, yellow, magenta, green, violet, red (order = colour-blind safety)
SERIES = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647']
SERIES_DARK = ['#338ced', '#e76624', '#00a888', '#d28e05', '#e24d8b', '#0aac23', '#9887ef', '#eb6263']
NEUTRAL, NEUTRAL_DARK = '#a0a0a0', '#6e6e6e'      # categories past the eighth, reference series, totals
GAIN, LOSS = SERIES[0], SERIES[7]                 # polarity: the poles of the diverging scale

# magnitude: one hue, light -> dark (dark mode flips the anchor, so small values recede into the surface)
SEQUENTIAL = ['#cce3fd', '#84b9f3', '#338ced', '#1b64be', '#0e3d7e']
SEQUENTIAL_DARK = SEQUENTIAL[::-1]
# polarity (e.g. correlation -1 .. +1): blue arm, grey midpoint, red arm with matching lightness steps
DIVERGING = ['#1b64be', '#84b9f3', '#efefef', '#ee9b94', '#af3535']
DIVERGING_DARK = ['#84b9f3', '#1b64be', '#383838', '#af3535', '#ee9b94']

INK = {
    'light': {'page': '#f5f6f8', 'surface': '#ffffff', 'primary': '#191919', 'secondary': '#666666',
              'grid': '#e7e7e7', 'axis': '#c2c2c2', 'border': 'rgba(11,11,11,0.10)', 'hover': 'rgba(11,11,11,0.04)'},
    'dark': {'page': '#0b0b0b', 'surface': '#191919', 'primary': '#efefef', 'secondary': '#9c9c9c',
             'grid': '#303030', 'axis': '#474747', 'border': 'rgba(255,255,255,0.10)', 'hover': 'rgba(255,255,255,0.05)'},
}

# every light-mode chart colour and its dark-mode step (used by the page script when the mode changes)
DARK_STEP = {**dict(zip(SERIES, SERIES_DARK)), NEUTRAL: NEUTRAL_DARK, INK['light']['surface']: INK['dark']['surface'],
             INK['light']['page']: INK['dark']['page'], INK['light']['axis']: INK['dark']['axis'],
             **dict(zip(SEQUENTIAL, SEQUENTIAL_DARK)),
             **dict(zip(DIVERGING, DIVERGING_DARK))}

TEMPLATE = 'portfolio_dashboard'
PLOTLY_CONFIG = {'responsive': True, 'displaylogo': False, 'modeBarButtonsToRemove': ['lasso2d', 'select2d']}
_ink = INK['light']
pio.templates[TEMPLATE] = go.layout.Template(layout=dict(
    font=dict(family=FONT, size=13, color=_ink['primary']),
    colorway=SERIES,
    paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
    margin=dict(l=56, r=24, t=24, b=56),
    xaxis=dict(gridcolor=_ink['grid'], linecolor=_ink['axis'], zerolinecolor=_ink['axis'], showline=True,
               showgrid=False, ticks='', automargin=True, tickfont=dict(color=_ink['secondary']),
               title=dict(font=dict(color=_ink['secondary']))),
    yaxis=dict(gridcolor=_ink['grid'], linecolor=_ink['axis'], zerolinecolor=_ink['axis'], showline=False,
               ticks='', automargin=True, tickfont=dict(color=_ink['secondary']),
               title=dict(font=dict(color=_ink['secondary']))),
    legend=dict(orientation='h', x=0, y=1.02, yanchor='bottom', title=dict(text=''), font=dict(color=_ink['secondary'])),
    hoverlabel=dict(bgcolor=_ink['surface'], bordercolor=_ink['axis'], font=dict(family=FONT, color=_ink['primary'])),
    coloraxis=dict(colorbar=dict(outlinewidth=0, thickness=12, tickfont=dict(color=_ink['secondary']))),
    bargap=0.4, bargroupgap=0.08, barcornerradius=4,
))


# ==========================================
# CHART HELPERS
# ==========================================
def category_colors(categories):
    """Colour per category in the given order: slots 1-8, then grey (never a ninth hue)."""
    return {c: SERIES[i] if i < len(SERIES) else NEUTRAL for i, c in enumerate(categories)}


def money_format(values):
    """d3 number format for EUR amounts: cents for small amounts, whole euros otherwise."""
    finite = [abs(float(v)) for v in values if v is not None and math.isfinite(float(v))]
    return ',.2f' if max(finite, default=0) < 1000 else ',.0f'


def money_text(values, fmt=None):
    """Labels such as '€1,234' and '−€56.70' (the minus before the euro sign), '' for missing values."""
    decimals = 2 if (fmt or money_format(values)) == ',.2f' else 0
    return ['' if v is None or not math.isfinite(float(v)) else f"{'−' if v < 0 else ''}€{abs(v):,.{decimals}f}"
            for v in values]


def bar_gap(n_categories, bars_per_category=1, plot_px=1100, bar_px=24):
    """bargap that keeps columns about bar_px wide on a plot about plot_px wide: thin marks, the rest is air."""
    slot = plot_px / max(n_categories, 1)
    return min(0.92, max(0.2, 1 - bar_px * bars_per_category / slot))


def style_figure(fig, height=None):
    """Applies the dashboard template; the chart title moves to the card header (see chart_card)."""
    fig.update_layout(template=TEMPLATE, title=dict(text=''))
    if height:
        fig.update_layout(height=height)
    return fig


def chart_card(fig, title, wide=True, note=None):
    """A card with a title (and optional note) holding one Plotly chart; plotly.js is loaded once per page."""
    plot = fig.to_html(full_html=False, include_plotlyjs=False, config=PLOTLY_CONFIG)
    note_html = f'<p class="card-note">{html.escape(note)}</p>' if note else ''
    return (f'<section class="card{" wide" if wide else ""}"><h2>{html.escape(title)}</h2>{note_html}'
            f'<div class="plot">{plot}</div></section>')


def datatable(df, escape=True):
    """HTML table that the page turns into a sortable, searchable table; rows keep the order of df."""
    return df.to_html(classes='dataTable-source display', index=False, justify='left', border=0, escape=escape)


def table_card(title, table_html, note=None):
    """A full-width card holding a sortable, searchable table (see datatable)."""
    note_html = f'<p class="card-note">{html.escape(note)}</p>' if note else ''
    return (f'<section class="card wide"><h2>{html.escape(title)}</h2>{note_html}'
            f'<div class="table-scroll">{table_html}</div></section>')


def message_card(title, text):
    """A full-width card with a short message instead of a chart or table."""
    return f'<section class="card wide"><h2>{html.escape(title)}</h2><p class="empty">{html.escape(text)}</p></section>'


# ==========================================
# PAGE
# ==========================================
def _slug(text):
    return re.sub(r'[^a-z0-9]+', '-', str(text).lower()).strip('-') or 'tab'


def _attr(name, value):
    """' name="value"' with the value escaped, or '' when there is no value."""
    return f' {name}="{html.escape(value, quote=True)}"' if value else ''


def render_page(title, kpis, tabs, subtitle=None):
    """Complete HTML page.

    kpis: list of dicts with 'label', 'value' and optionally 'hint' (shown on hover).
    tabs: list of (label, content_html) or (label, content_html, badge); the first tab is open.
    """
    subtitle = subtitle or f"Updated {datetime.now():%Y-%m-%d %H:%M} · values in EUR"
    kpi_html = ''.join(
        f'<div class="kpi"{_attr("title", k.get("hint"))}><div class="kpi-label">{html.escape(k["label"])}</div>'
        f'<div class="kpi-value">{html.escape(k["value"])}</div></div>'
        for k in kpis)
    buttons, panels = [], []
    for i, tab in enumerate(tabs):
        label, content = tab[0], tab[1]
        has_badge = len(tab) > 2 and tab[2] not in (None, '')
        badge = f'<span class="badge">{html.escape(str(tab[2]))}</span>' if has_badge else ''
        tab_id = f"tab-{i}-{_slug(label)}"
        selected = 'true' if i == 0 else 'false'
        buttons.append(f'<button class="tab" role="tab" id="{tab_id}-btn" aria-controls="{tab_id}" '
                       f'aria-selected="{selected}" data-tab="{tab_id}">{html.escape(label)}{badge}</button>')
        panels.append(f'<div class="panel{" active" if i == 0 else ""}" role="tabpanel" id="{tab_id}" '
                      f'aria-labelledby="{tab_id}-btn">{content}</div>')

    return PAGE.format(
        title=html.escape(title), subtitle=html.escape(subtitle), kpis=kpi_html, tabs=''.join(buttons),
        panels=''.join(panels), plotly_version=get_plotlyjs_version(), font=FONT,
        ink_json=json.dumps(INK), dark_step_json=json.dumps(DARK_STEP),
        **{f"{mode}_{key}": value for mode, inks in INK.items() for key, value in inks.items()})


PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title}</title>
<script src="https://cdn.plot.ly/plotly-{plotly_version}.min.js"></script>
<link rel="stylesheet" href="https://cdn.datatables.net/1.13.6/css/jquery.dataTables.min.css">
<script src="https://code.jquery.com/jquery-3.7.0.min.js"></script>
<script src="https://cdn.datatables.net/1.13.6/js/jquery.dataTables.min.js"></script>
<script>
  /* theme before first paint: saved choice, else the system setting */
  (function () {{
    var theme = null;
    try {{ theme = localStorage.getItem('dashboard-theme'); }} catch (e) {{}}
    if (theme !== 'light' && theme !== 'dark') {{
      theme = window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
    }}
    document.documentElement.setAttribute('data-theme', theme);
  }})();
</script>
<style>
  :root {{
    color-scheme: light;
    --page: {light_page}; --surface: {light_surface}; --ink: {light_primary}; --ink-2: {light_secondary};
    --grid: {light_grid}; --axis: {light_axis}; --border: {light_border}; --hover: {light_hover};
    --accent: #257de0; --radius: 12px;
  }}
  :root[data-theme="dark"] {{
    color-scheme: dark;
    --page: {dark_page}; --surface: {dark_surface}; --ink: {dark_primary}; --ink-2: {dark_secondary};
    --grid: {dark_grid}; --axis: {dark_axis}; --border: {dark_border}; --hover: {dark_hover};
    --accent: #338ced;
  }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; background: var(--page); color: var(--ink); font: 14px/1.5 {font}; -webkit-font-smoothing: antialiased; }}
  .page {{ max-width: 1480px; margin: 0 auto; padding: 24px 28px 40px; }}
  .top {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 16px; }}
  h1 {{ margin: 0; font-size: 22px; font-weight: 650; letter-spacing: -0.01em; }}
  .subtitle {{ margin: 2px 0 0; color: var(--ink-2); font-size: 13px; }}
  .theme-toggle {{ display: inline-flex; align-items: center; gap: 8px; padding: 7px 12px; border-radius: 999px;
    border: 1px solid var(--border); background: var(--surface); color: var(--ink); font: inherit; font-size: 13px;
    font-weight: 550; cursor: pointer; white-space: nowrap; }}
  .theme-toggle:hover {{ background: var(--hover); }}
  .kpis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 12px; margin: 20px 0; }}
  .kpi {{ background: var(--surface); border: 1px solid var(--border); border-radius: var(--radius); padding: 14px 18px; }}
  .kpi[title] {{ cursor: help; }}
  .kpi-label {{ color: var(--ink-2); font-size: 12.5px; }}
  .kpi-value {{ margin-top: 2px; font-size: 26px; font-weight: 600; letter-spacing: -0.01em; }}
  .tabs {{ display: flex; flex-wrap: wrap; gap: 4px; padding: 4px; margin-bottom: 16px; background: var(--surface);
    border: 1px solid var(--border); border-radius: var(--radius); }}
  .tab {{ flex: none; display: inline-flex; align-items: center; gap: 6px; padding: 7px 12px; border: 0; border-radius: 8px;
    background: transparent; color: var(--ink-2); font: inherit; font-weight: 550; cursor: pointer; white-space: nowrap; }}
  .tab:hover {{ background: var(--hover); color: var(--ink); }}
  .tab:focus-visible, .theme-toggle:focus-visible {{ outline: 2px solid var(--accent); outline-offset: 2px; }}
  .tab[aria-selected="true"] {{ background: var(--ink); color: var(--surface); }}
  .badge {{ min-width: 20px; padding: 0 6px; border-radius: 999px; background: var(--hover); border: 1px solid var(--border);
    font-size: 11.5px; line-height: 18px; text-align: center; }}
  .tab[aria-selected="true"] .badge {{ background: transparent; border-color: currentColor; }}
  .panel {{ display: none; }}
  .panel.active {{ display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 16px; }}
  .card {{ min-width: 0; background: var(--surface); border: 1px solid var(--border); border-radius: var(--radius); padding: 16px 18px; }}
  .card.wide {{ grid-column: 1 / -1; }}
  .card h2 {{ margin: 0 0 4px; font-size: 15px; font-weight: 600; }}
  .card-note, .empty {{ margin: 0 0 8px; color: var(--ink-2); font-size: 12.5px; }}
  .empty {{ padding: 24px 0; font-size: 14px; }}
  .plot {{ margin-top: 4px; }}
  .table-scroll {{ overflow-x: auto; margin-top: 8px; }}
  table.dataTable {{ width: 100% !important; margin: 8px 0 !important; border-collapse: collapse !important; font-size: 13px; color: var(--ink); }}
  table.dataTable thead th {{ padding: 9px 22px 9px 10px !important; background: var(--page); color: var(--ink-2); font-weight: 600;
    text-align: left; vertical-align: bottom; border-bottom: 1px solid var(--axis) !important; }}
  table.dataTable tbody td {{ padding: 8px 10px !important; border-top: 0 !important; border-bottom: 1px solid var(--grid) !important; }}
  table.dataTable tbody tr, table.dataTable.display tbody tr.odd, table.dataTable.display tbody tr.even,
  table.dataTable.stripe tbody tr.odd {{ background: transparent !important; }}
  table.dataTable.display tbody tr > .sorting_1, table.dataTable.display tbody tr > .sorting_2 {{ box-shadow: none !important; }}
  table.dataTable tbody tr:hover > td {{ background: var(--hover) !important; box-shadow: none !important; }}
  table.dataTable td.num, table.dataTable th.num {{ text-align: right; font-variant-numeric: tabular-nums; }}
  table.dataTable.no-footer {{ border-bottom: 0 !important; }}
  .dataTables_wrapper {{ color: var(--ink-2) !important; font-size: 13px; }}
  .dataTables_wrapper .dataTables_length, .dataTables_wrapper .dataTables_filter,
  .dataTables_wrapper .dataTables_info, .dataTables_wrapper .dataTables_paginate {{ color: var(--ink-2) !important; }}
  .dataTables_wrapper .dataTables_filter input, .dataTables_wrapper .dataTables_length select {{ padding: 5px 10px;
    border: 1px solid var(--border); border-radius: 8px; background: var(--surface); color: var(--ink); }}
  .dataTables_wrapper .dataTables_paginate .paginate_button {{ border: 1px solid transparent !important; border-radius: 8px !important;
    background: none !important; color: var(--ink-2) !important; }}
  .dataTables_wrapper .dataTables_paginate .paginate_button:hover {{ background: var(--hover) !important; color: var(--ink) !important; }}
  .dataTables_wrapper .dataTables_paginate .paginate_button.current,
  .dataTables_wrapper .dataTables_paginate .paginate_button.current:hover {{ border-color: var(--border) !important;
    background: var(--hover) !important; color: var(--ink) !important; }}
  .dataTables_wrapper .dataTables_paginate .paginate_button.disabled {{ opacity: 0.4; }}
  @media (max-width: 900px) {{
    .page {{ padding: 16px; }}
    .panel.active {{ grid-template-columns: minmax(0, 1fr); }}
  }}
</style>
</head>
<body>
<div class="page">
  <header class="top">
    <div><h1>{title}</h1><p class="subtitle">{subtitle}</p></div>
    <button class="theme-toggle" type="button" id="theme-toggle" aria-label="Switch between light and dark mode"></button>
  </header>
  <div class="kpis">{kpis}</div>
  <nav class="tabs" role="tablist">{tabs}</nav>
  {panels}
</div>
<script>
(function () {{
  var INK = {ink_json};
  var DARK_STEP = {dark_step_json};
  var TRACE_COLORS = ['marker.color', 'marker.colors', 'marker.line.color', 'line.color', 'colorscale',
                      'increasing.marker.color', 'decreasing.marker.color', 'totals.marker.color', 'connector.line.color'];

  function get(obj, path) {{ return path.split('.').reduce(function (o, k) {{ return o == null ? undefined : o[k]; }}, obj); }}
  function step(value, dark) {{
    if (Array.isArray(value)) return value.map(function (v) {{ return step(v, dark); }});
    if (dark && typeof value === 'string') return DARK_STEP[value.toLowerCase()] || value;
    return value;
  }}
  function plots(root) {{ return Array.prototype.slice.call((root || document).querySelectorAll('.js-plotly-plot')); }}

  /* chart colours: the light colours the page was built with are kept, dark mode maps them to their dark steps */
  function themePlot(gd, dark) {{
    if (!gd.data) return;
    if (!gd._lightColors) {{
      gd._lightColors = gd.data.map(function (trace) {{
        var saved = {{}};
        TRACE_COLORS.forEach(function (p) {{ var v = get(trace, p); if (v !== undefined) saved[p] = JSON.parse(JSON.stringify(v)); }});
        return saved;
      }});
      var cs = get(gd.layout, 'coloraxis.colorscale');
      gd._lightColorscale = cs ? JSON.parse(JSON.stringify(cs)) : null;
    }}
    var ink = INK[dark ? 'dark' : 'light'];
    var layout = {{
      'font.color': ink.primary, 'legend.font.color': ink.secondary,
      'xaxis.gridcolor': ink.grid, 'xaxis.linecolor': ink.axis, 'xaxis.zerolinecolor': ink.axis,
      'xaxis.tickfont.color': ink.secondary, 'xaxis.title.font.color': ink.secondary,
      'yaxis.gridcolor': ink.grid, 'yaxis.linecolor': ink.axis, 'yaxis.zerolinecolor': ink.axis,
      'yaxis.tickfont.color': ink.secondary, 'yaxis.title.font.color': ink.secondary,
      'hoverlabel.bgcolor': ink.surface, 'hoverlabel.bordercolor': ink.axis, 'hoverlabel.font.color': ink.primary
    }};
    if (gd._lightColorscale) {{
      layout['coloraxis.colorscale'] = step(gd._lightColorscale, dark);
      layout['coloraxis.colorbar.tickfont.color'] = ink.secondary;
    }}
    Plotly.relayout(gd, layout);
    gd._lightColors.forEach(function (saved, i) {{
      var update = {{}};
      Object.keys(saved).forEach(function (p) {{ update[p] = [step(saved[p], dark)]; }});
      if (Object.keys(update).length) Plotly.restyle(gd, update, [i]);
    }});
  }}

  function setTheme(theme, save) {{
    var dark = theme === 'dark';
    document.documentElement.setAttribute('data-theme', theme);
    document.getElementById('theme-toggle').textContent = dark ? '☀︎  Light mode' : '☾  Dark mode';
    if (save) {{ try {{ localStorage.setItem('dashboard-theme', theme); }} catch (e) {{}} }}
    if (window.Plotly) plots().forEach(function (gd) {{ themePlot(gd, dark); }});
  }}

  function showTab(button) {{
    document.querySelectorAll('.tab').forEach(function (b) {{ b.setAttribute('aria-selected', b === button ? 'true' : 'false'); }});
    document.querySelectorAll('.panel').forEach(function (p) {{ p.classList.toggle('active', p.id === button.dataset.tab); }});
    var panel = document.getElementById(button.dataset.tab);
    if (window.Plotly) plots(panel).forEach(function (gd) {{ Plotly.Plots.resize(gd); }});
    if (window.jQuery && jQuery.fn.dataTable) jQuery.fn.dataTable.tables({{ visible: true, api: true }}).columns.adjust();
  }}

  /* numeric columns are right-aligned with aligned digits */
  function markNumericColumns(table) {{
    var rows = table.tBodies.length ? Array.prototype.slice.call(table.tBodies[0].rows, 0, 200) : [];
    var number = /^[-−+]?[€$]?\s?[\d.,]+\s?%?$/;
    var header = table.tHead ? table.tHead.rows[0] : null;
    if (!header) return;
    for (var c = 0; c < header.cells.length; c++) {{
      var values = rows.map(function (r) {{ return r.cells[c] ? r.cells[c].textContent.trim() : ''; }})
                       .filter(function (t) {{ return t !== '' && t !== 'N/A'; }});
      if (values.length && values.every(function (t) {{ return number.test(t); }})) {{
        header.cells[c].classList.add('num');
        rows.forEach(function (r) {{ if (r.cells[c]) r.cells[c].classList.add('num'); }});
      }}
    }}
  }}

  window.toggleTheme = function () {{
    setTheme(document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark', true);
  }};
  document.getElementById('theme-toggle').addEventListener('click', window.toggleTheme);
  document.querySelectorAll('.tab').forEach(function (b) {{ b.addEventListener('click', function () {{ showTab(b); }}); }});

  window.addEventListener('load', function () {{
    document.querySelectorAll('table.dataTable-source').forEach(function (t) {{
      markNumericColumns(t);
      if (window.jQuery && jQuery.fn.dataTable) jQuery(t).DataTable({{ pageLength: 15, lengthMenu: [[15, 30, 60, -1], [15, 30, 60, 'All']], order: [], autoWidth: false }});
    }});
    setTheme(document.documentElement.getAttribute('data-theme'), false);
  }});
}})();
</script>
</body>
</html>
"""

