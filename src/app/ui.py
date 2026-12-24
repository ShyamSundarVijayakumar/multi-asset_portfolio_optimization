"""Look of the Portfolio Control Center and the building blocks its pages share."""
import base64
import contextlib
import importlib
import inspect
import io
import traceback
import webbrowser
from datetime import date, datetime
from html import escape
from pathlib import Path

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from src.app import pipeline, results, runner
from src.config import ETF_REMINDER_DAYS

ASSETS_DIR = Path(__file__).resolve().parents[2] / "assets"
# the navigation bar sits at the top from Streamlit 1.46 on; older versions show it in the sidebar
NAV_POSITION = "top" if tuple(int(p) for p in st.__version__.split(".")[:2]) >= (1, 46) else "sidebar"
LOG_LINES = 200   # last lines of a run's log that the app shows
# chip colour of each notebook status (pipeline.notebook_status)
STATUS_TONE = {"Up to date": "ok", "Out of date": "warn", "Failed": "loss", "Not run yet": "off",
               "In this run": "run"}
# full-width buttons: width="stretch" in newer Streamlit versions, use_container_width in older ones
FULL = {"width": "stretch"} if "width" in inspect.signature(st.button).parameters else {"use_container_width": True}
POPOVER_FULL = ({"width": "stretch"} if "width" in inspect.signature(st.popover).parameters
                else {"use_container_width": True})
STRETCH = {"width": "stretch"} if "width" in inspect.signature(st.segmented_control).parameters else {}

_THEME = """<style>
:root {
  --cc-bg: #0b1120; --cc-border: rgba(148, 163, 184, 0.16); --cc-text: #e2e8f0; --cc-muted: #94a3b8;
  --cc-accent: #2563eb; --cc-gain: #4ade80; --cc-loss: #f87171; --cc-warn: #fbbf24;
}
.stApp {
  background: radial-gradient(900px 520px at 0% -10%, rgba(37, 99, 235, 0.16), transparent 65%),
              radial-gradient(700px 480px at 100% 0%, rgba(14, 165, 233, 0.08), transparent 60%), var(--cc-bg);
}
header[data-testid="stHeader"] {
  background: rgba(11, 17, 32, 0.72); backdrop-filter: blur(14px); border-bottom: 1px solid var(--cc-border);
}
[data-testid="stDecoration"], [data-testid="stAppDeployButton"], .stDeployButton, footer { display: none !important; }
.block-container, [data-testid="stMainBlockContainer"] { max-width: 1240px; padding-top: 4.5rem; padding-bottom: 3rem; }
.element-container:has([data-testid="stMarkdownContainer"] > style) { display: none; }
.stButton button { border-radius: 10px; font-weight: 600; transition: transform .12s ease; }
.stButton button:hover:enabled { transform: translateY(-1px); }
.stButton button[kind="primary"], [data-testid="stBaseButton-primary"], [data-testid="baseButton-primary"] {
  box-shadow: 0 8px 22px rgba(37, 99, 235, 0.32);
}
.cc-hero { padding: 1.5rem 0 0.5rem; }
.cc-kicker {
  display: inline-block; padding: 4px 12px; border-radius: 999px; font-size: 12px; font-weight: 600;
  letter-spacing: .06em; text-transform: uppercase; color: #93c5fd;
  background: rgba(37, 99, 235, 0.16); border: 1px solid rgba(59, 130, 246, 0.35);
}
.cc-title {
  margin: 14px 0 6px; font-size: 2.5rem; font-weight: 700; letter-spacing: -.03em; line-height: 1.15; color: #f8fafc;
}
.cc-subtitle { font-size: 15px; color: var(--cc-muted); }
.cc-section {
  margin: 2rem 0 0.75rem; font-size: 12px; font-weight: 700; letter-spacing: .08em; text-transform: uppercase;
  color: var(--cc-muted);
}
.cc-kpis { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 16px; margin-top: 1.75rem; }
@media (max-width: 900px) { .cc-kpis { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
.cc-kpi {
  padding: 18px 20px; border-radius: 16px; border: 1px solid var(--cc-border); backdrop-filter: blur(10px);
  background: linear-gradient(180deg, rgba(30, 41, 59, 0.72), rgba(15, 23, 42, 0.72));
}
.cc-kpi span {
  display: block; font-size: 12px; font-weight: 600; letter-spacing: .05em; text-transform: uppercase;
  color: var(--cc-muted);
}
.cc-kpi b {
  display: block; margin-top: 8px; font-size: 1.75rem; font-weight: 700; letter-spacing: -.02em;
  color: #f8fafc; font-variant-numeric: tabular-nums;
}
.cc-kpi small { display: block; margin-top: 4px; font-size: 12.5px; color: var(--cc-muted); }
.cc-kpi b.gain { color: var(--cc-gain); }
.cc-kpi b.loss { color: var(--cc-loss); }
.cc-kpi b.warn { color: var(--cc-warn); }
.cc-card, .cc-empty {
  position: relative; overflow: hidden; padding: 22px 22px 18px; border-radius: 18px;
  border: 1px solid var(--cc-border);
  background: linear-gradient(180deg, rgba(22, 32, 54, 0.92), rgba(15, 23, 42, 0.92));
}
.cc-card { display: flex; flex-direction: column; min-height: 246px; margin-bottom: 0.5rem; }
.cc-card::before {
  content: ""; position: absolute; inset: 0 0 auto 0; height: 3px;
  background: linear-gradient(90deg, var(--cc-accent), rgba(37, 99, 235, 0));
}
.cc-card-top { display: flex; justify-content: space-between; align-items: center; }
.cc-icon {
  display: grid; place-items: center; width: 38px; height: 38px; border-radius: 10px; color: #93c5fd;
  background: rgba(37, 99, 235, 0.16);
}
.cc-card-title { margin-top: 14px; font-size: 18px; font-weight: 650; color: #f1f5f9; }
.cc-card-text { margin-top: 4px; font-size: 13.5px; line-height: 1.5; color: var(--cc-muted); }
.cc-card-meta {
  margin-top: auto; padding-top: 14px; font-size: 12.5px; color: #cbd5e1; font-variant-numeric: tabular-nums;
}
.cc-chip {
  padding: 3px 10px; border-radius: 999px; border: 1px solid; font-size: 11.5px; font-weight: 600; white-space: nowrap;
}
.cc-chip.ok { color: #86efac; border-color: rgba(34, 197, 94, 0.35); background: rgba(34, 197, 94, 0.10); }
.cc-chip.warn { color: #fcd34d; border-color: rgba(245, 158, 11, 0.35); background: rgba(245, 158, 11, 0.10); }
.cc-chip.off { color: var(--cc-muted); border-color: var(--cc-border); background: rgba(148, 163, 184, 0.08); }
.cc-chip.loss { color: #fca5a5; border-color: rgba(239, 68, 68, 0.35); background: rgba(239, 68, 68, 0.10); }
.cc-chip.run { color: #93c5fd; border-color: rgba(59, 130, 246, 0.45); background: rgba(37, 99, 235, 0.16); }
.st-key-cc-run {
  position: fixed; right: 22px; bottom: 22px; z-index: 1000; width: 380px; max-width: calc(100vw - 44px);
  padding: 14px 16px 12px; border-radius: 16px; border: 1px solid rgba(59, 130, 246, 0.35); gap: 0.6rem;
  background: rgba(15, 23, 42, 0.97); backdrop-filter: blur(14px); box-shadow: 0 18px 48px rgba(0, 0, 0, 0.5);
}
.cc-run-head { display: flex; justify-content: space-between; align-items: baseline; gap: 10px; }
.cc-run-head b { font-size: 14px; font-weight: 650; color: #f1f5f9; }
.cc-run-head span, .cc-run-item i {
  font-size: 12px; font-style: normal; color: var(--cc-muted); font-variant-numeric: tabular-nums; white-space: nowrap;
}
.cc-run-list { margin-top: 8px; font-size: 12.5px; color: #cbd5e1; }
.cc-run-item { display: flex; justify-content: space-between; gap: 10px; padding: 3px 0; }
.cc-run-item span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.cc-run-item.done span { color: var(--cc-muted); }
.cc-run-item.now span { color: #f8fafc; font-weight: 600; }
.cc-run-item.now span::before { content: "● "; color: #60a5fa; animation: cc-pulse 1.4s ease-in-out infinite; }
.cc-run-item.done span::before { content: "✓ "; color: var(--cc-gain); }
.cc-run-item.next span::before { content: "○ "; color: var(--cc-muted); }
@keyframes cc-pulse { 50% { opacity: 0.3; } }
/* the wrappers around the fixed panel take no room (and no gap) in the page */
div:has(> .st-key-cc-run), div:has(> div > .st-key-cc-run), div:has(> div > div > .st-key-cc-run) {
  display: contents;
}
.st-key-cc-notebooks {
  padding: 4px 22px 8px; border-radius: 18px; border: 1px solid var(--cc-border); gap: 0;
  background: linear-gradient(180deg, rgba(22, 32, 54, 0.92), rgba(15, 23, 42, 0.92));
}
.st-key-cc-notebooks [data-testid="stHorizontalBlock"] { padding: 9px 0; border-bottom: 1px solid var(--cc-border); }
.st-key-cc-notebooks [data-testid="stMarkdownContainer"] { margin-bottom: 0; }
.cc-nb-group {
  padding: 16px 0 4px; font-size: 11.5px; font-weight: 700; letter-spacing: .06em; text-transform: uppercase;
  color: var(--cc-muted);
}
.cc-nb { font-size: 14px; color: #f1f5f9; font-weight: 600; }
.cc-nb b { display: inline-block; min-width: 26px; color: #93c5fd; font-variant-numeric: tabular-nums; }
.cc-nb small, .cc-nb-cell small {
  display: block; margin-top: 2px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
  font-size: 12px; font-weight: 400; color: var(--cc-muted);
}
.cc-nb-cell { font-size: 13px; color: #e2e8f0; font-variant-numeric: tabular-nums; }
[class*="st-key-cc-fig-"] {
  padding: 18px 20px 14px; border-radius: 18px; background: #ffffff; gap: 0.6rem;
  border: 1px solid rgba(148, 163, 184, 0.35); box-shadow: 0 10px 30px rgba(2, 6, 23, 0.35);
}
[class*="st-key-cc-fig-"] .cc-out-title { color: #0f172a; }
[class*="st-key-cc-fig-"] .cc-out-note { color: #475569; }
[class*="st-key-cc-tab-"] {
  padding: 18px 20px 14px; border-radius: 18px; border: 1px solid var(--cc-border); gap: 0.6rem;
  background: linear-gradient(180deg, rgba(22, 32, 54, 0.92), rgba(15, 23, 42, 0.92));
}
[class*="st-key-cc-fig-"] [data-testid="stMarkdownContainer"],
[class*="st-key-cc-tab-"] [data-testid="stMarkdownContainer"] { margin-bottom: 0; }
.cc-out-title { font-size: 16px; font-weight: 700; color: #f1f5f9; letter-spacing: -0.01em; }
.cc-out-note { font-size: 13px; line-height: 1.5; color: var(--cc-muted); }
.cc-out-head { display: flex; flex-wrap: wrap; align-items: center; gap: 10px; margin: 0.4rem 0 0.2rem; }
.cc-out-head b { font-size: 22px; font-weight: 750; color: #f8fafc; letter-spacing: -0.01em; }
.cc-out-head span.cc-path { font-size: 12.5px; color: var(--cc-muted); }
.cc-out-html { overflow-x: auto; }
.cc-out-html table { border-collapse: collapse; border: none; font-size: 13px; font-variant-numeric: tabular-nums; }
.cc-out-html th, .cc-out-html td { padding: 6px 12px; border: none; border-bottom: 1px solid var(--cc-border); }
.cc-out-html th { color: var(--cc-muted); font-weight: 600; text-align: left; }
.cc-out-html td { color: #e2e8f0; text-align: right; }
.cc-card.cc-etf { min-height: 0; padding: 6px 22px; }
.cc-etf-row {
  display: grid; grid-template-columns: minmax(0, 2.4fr) minmax(0, 1.2fr) minmax(0, 1.2fr) minmax(0, 2.2fr);
  gap: 16px; align-items: center; padding: 13px 0; border-bottom: 1px solid var(--cc-border);
  font-size: 13.5px; color: #e2e8f0; font-variant-numeric: tabular-nums;
}
.cc-etf-row:last-child { border-bottom: none; }
.cc-etf-row b { font-weight: 600; color: #f1f5f9; }
.cc-etf-row small {
  display: block; margin-top: 2px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
  font-size: 12px; color: var(--cc-muted);
}
.cc-etf-head {
  padding: 14px 0 10px; font-size: 11.5px; font-weight: 600; letter-spacing: .05em; text-transform: uppercase;
  color: var(--cc-muted);
}
.cc-etf-chips { display: flex; flex-wrap: wrap; gap: 6px; }
@media (max-width: 900px) {
  .cc-etf-row { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  .cc-etf-head { display: none; }
}
.cc-card.cc-grid { min-height: 0; padding: 6px 22px; }
.cc-grid-row {
  display: grid; gap: 16px; align-items: center; padding: 12px 0; border-bottom: 1px solid var(--cc-border);
  font-size: 13.5px; line-height: 1.45; color: #e2e8f0; font-variant-numeric: tabular-nums; overflow-wrap: anywhere;
}
.cc-grid-row:last-child { border-bottom: none; }
.cc-grid-row b { font-weight: 600; color: #f1f5f9; }
.cc-grid-row small { display: block; margin-top: 2px; font-size: 12px; color: var(--cc-muted); }
.cc-grid-head {
  padding: 14px 0 10px; font-size: 11.5px; font-weight: 600; letter-spacing: .05em; text-transform: uppercase;
  color: var(--cc-muted);
}
.cc-note { font-size: 13px; color: var(--cc-muted); }
.cc-mono { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 12.5px; }
.cc-tags { display: flex; flex-wrap: wrap; gap: 6px; }
.cc-tag {
  padding: 2px 8px; border-radius: 6px; font-size: 11.5px; font-weight: 600; color: #93c5fd; white-space: nowrap;
  background: rgba(37, 99, 235, 0.14); border: 1px solid rgba(59, 130, 246, 0.3);
}
.cc-strip {
  display: flex; flex-wrap: wrap; align-items: center; gap: 8px 10px; padding: 14px 20px; border-radius: 14px;
  border: 1px solid var(--cc-border);
  background: linear-gradient(180deg, rgba(22, 32, 54, 0.92), rgba(15, 23, 42, 0.92));
}
.cc-strip b { margin-right: 6px; font-size: 14px; font-weight: 650; color: #f1f5f9; }
[data-testid="stMarkdownContainer"]:has(> .cc-strip) { margin-bottom: 0; }
@media (max-width: 900px) {
  .cc-grid-row { grid-template-columns: repeat(2, minmax(0, 1fr)) !important; }
  .cc-grid-head { display: none; }
}
.cc-toolbar { display: flex; flex-wrap: wrap; align-items: center; gap: 10px 12px; }
.cc-tool-title { font-size: 19px; font-weight: 700; letter-spacing: -.01em; color: #f8fafc; }
.cc-tool-meta { font-size: 13px; color: var(--cc-muted); font-variant-numeric: tabular-nums; }
.cc-empty { margin-top: 1rem; padding: 48px; text-align: center; }
</style>"""

_FULL_WINDOW = """<style>
.block-container, [data-testid="stMainBlockContainer"] {
  max-width: 100% !important; padding: 4.25rem 1.25rem 0.5rem !important;
}
.element-container:has(iframe) { height: auto !important; flex: 0 0 auto !important; }
.block-container iframe, [data-testid="stMainBlockContainer"] iframe {
  height: calc(100vh - 8.75rem) !important; border: 1px solid var(--cc-border) !important; border-radius: 14px;
}
</style>"""

_ICON = ('<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" '
         'stroke-linecap="round" stroke-linejoin="round">{}</svg>')
ICONS = {
    "portfolio": _ICON.format('<path d="M21.21 15.89A10 10 0 1 1 8 2.83"/><path d="M22 12A10 10 0 0 0 12 2v10z"/>'),
    "risk": _ICON.format('<path d="M22 12h-4l-3 9L9 3l-3 9H2"/>'),
    "optimization": _ICON.format('<circle cx="6" cy="6" r="2"/><circle cx="18" cy="12" r="2"/>'
                                 '<circle cx="6" cy="18" r="2"/><path d="M8 6h3a3 3 0 0 1 3 3v1"/>'
                                 '<path d="M8 18h3a3 3 0 0 0 3-3v-1"/><path d="M14 12h2"/>'),
    "simulator": _ICON.format('<path d="M10 2v7.5L4.7 20.5a1 1 0 0 0 .9 1.5h12.8a1 1 0 0 0 .9-1.5L14 9.5V2"/>'
                              '<path d="M8.5 2h7"/><path d="M7 16h10"/>'),
}


def apply_theme():
    """The app's colours and the styles of its cards, tiles and chips, on every page."""
    st.markdown(_THEME, unsafe_allow_html=True)


def home_background():
    """The photo in assets/background.jpg behind the Home page, faded into the page colour."""
    image = ASSETS_DIR / "background.jpg"
    if image.exists():
        data = _base64(str(image), image.stat().st_mtime)
        st.markdown(f'<style>.stApp {{ background: linear-gradient(180deg, rgba(11,17,32,.62) 0%, '
                    f'rgba(11,17,32,.92) 48%, #0b1120 78%), url("data:image/jpeg;base64,{data}") '
                    f'center top / cover no-repeat fixed; }}</style>', unsafe_allow_html=True)


def hero(kicker, title, subtitle):
    st.markdown(f'<div class="cc-hero"><span class="cc-kicker">{escape(kicker)}</span>'
                f'<div class="cc-title">{escape(title)}</div><div class="cc-subtitle">{escape(subtitle)}</div></div>',
                unsafe_allow_html=True)


def kpi_grid(tiles):
    """KPI tiles from (label, value, note, tone); tone '', 'gain', 'loss' or 'warn' colours the value."""
    html = "".join(f'<div class="cc-kpi"><span>{escape(label)}</span><b class="{tone}">{escape(value)}</b>'
                   f'<small>{escape(note)}</small></div>' for label, value, note, tone in tiles)
    st.markdown(f'<div class="cc-kpis">{html}</div>', unsafe_allow_html=True)


def section(title):
    st.markdown(f'<div class="cc-section">{escape(title)}</div>', unsafe_allow_html=True)


def card(icon, title, text, label, tone, meta, tip=""):
    """A card for one area of the app, with a chip (label, tone); its buttons follow below it. `tip` shows when the
    mouse is on the chip."""
    st.markdown(f'<div class="cc-card"><div class="cc-card-top"><span class="cc-icon">{ICONS[icon]}</span>'
                f'<span class="cc-chip {tone}" title="{escape(tip)}">{escape(label)}</span></div>'
                f'<div class="cc-card-title">{escape(title)}</div><div class="cc-card-text">{escape(text)}</div>'
                f'<div class="cc-card-meta">{escape(meta)}</div></div>', unsafe_allow_html=True)


def etf_card(status):
    """One row per ETF (status from pipeline.etf_status): its holdings file and that file's date, the last update,
    and chips for the status and for a holdings file older than ETF_REMINDER_DAYS."""
    rows = []
    for etf in status.to_dict("records"):
        tone = {"Up to date": "ok", "Holdings file not found": "loss"}.get(etf["Status"], "warn")
        chips = f'<span class="cc-chip {tone}">{escape(etf["Status"])}</span>'
        if etf["Download new file"]:
            chips += (f'<span class="cc-chip warn" title="The holdings file is older than {ETF_REMINDER_DAYS} days">'
                      f'Download a new file</span>')
        name = etf["Name"] if isinstance(etf["Name"], str) and etf["Name"] else f"ETF {etf['ETF']}"
        rows.append(f'<div class="cc-etf-row"><div><b>{escape(name)}</b><small>{escape(etf["Holdings file"])}</small>'
                    f'</div><div>{_day(etf["Holdings file date"])}</div><div>{_day(etf["Last update"])}</div>'
                    f'<div class="cc-etf-chips">{chips}</div></div>')
    head = ('<div class="cc-etf-row cc-etf-head"><span>ETF</span><span>Holdings file</span><span>Last update</span>'
            '<span>Status</span></div>')
    st.markdown(f'<div class="cc-card cc-etf">{head}{"".join(rows)}</div>', unsafe_allow_html=True)


def update_all_etfs(container, active):
    """The Update all ETFs button in this container, which explains first what the full update does."""
    with container.popover("Update all ETFs", **POPOVER_FULL):
        st.markdown("Reads the holdings file of every ETF again and looks up each holding on Yahoo Finance, then "
                    "rebuilds the portfolio dashboard (notebook 02, in the background). It can take a while: a second "
                    "or two per holding.")
        if st.button("Update all and rebuild", key="update_all", type="primary", disabled=active, **FULL):
            pipeline.start_run(["02"], {"UPDATE_ALL_ETFS": "True"})
            st.rerun()


def grid_card(widths, head, rows):
    """A card with a table whose cells wrap their text: `widths` are the CSS grid widths of its columns (e.g.
    'minmax(0, 2fr) minmax(0, 1fr)'), `head` the column titles and `rows` lists of cells in HTML, escaped already."""
    style = f'style="grid-template-columns: {widths}"'
    html = (f'<div class="cc-grid-row cc-grid-head" {style}>{"".join(f"<span>{escape(t)}</span>" for t in head)}'
            f'</div>')
    html += "".join(f'<div class="cc-grid-row" {style}>{"".join(f"<div>{cell}</div>" for cell in row)}</div>'
                    for row in rows)
    st.markdown(f'<div class="cc-card cc-grid">{html}</div>', unsafe_allow_html=True)


def tags(items):
    """Small tags from (text, tip) pairs, e.g. notebook numbers or tickers; the tip shows when the mouse is on one."""
    return ('<span class="cc-tags">' + "".join(f'<span class="cc-tag" title="{escape(tip)}">{escape(text)}</span>'
                                               for text, tip in items) + "</span>")


def moment_cell(moment, empty="–"):
    """'24 Dec 2026, 13:41' with how long ago below it, for a grid card."""
    return f"{when(moment)}<small>{ago(moment)}</small>" if moment else empty


def _day(day):
    """'20 Dec 2026' with how long ago below it; '–' without a date."""
    if not isinstance(day, date):
        return "–"
    days = (date.today() - day).days
    ago_text = "today" if days <= 0 else "yesterday" if days == 1 else f"{days} days ago"
    return f"{day:%d %b %Y}<small>{ago_text}</small>"


def chip(status, tip=""):
    """A coloured chip for a notebook status (pipeline.notebook_status)."""
    return f'<span class="cc-chip {STATUS_TONE[status]}" title="{escape(tip or "")}">{escape(status)}</span>'


def built(path):
    """'Built 21 Dec 2026, 01:26 · 2 days ago', or 'Not built yet'."""
    moment = pipeline.modified(path)
    return f"Built {when(moment)} · {ago(moment)}" if moment else "Not built yet"


def failure(info):
    """The error of a notebook's failed run, with its details below."""
    st.error(f"The last run failed: {info['error']}")
    if info["details"]:
        with st.expander("Details"):
            st.code(tail(info["details"]), language="text")


def when(moment):
    return f"{moment:%d %b %Y, %H:%M}"


def ago(moment):
    seconds = (datetime.now() - moment).total_seconds()
    if seconds < 90:
        return "just now"
    if seconds < 3600:
        return f"{seconds // 60:.0f} min ago"
    if seconds < 86400:
        return f"{seconds // 3600:.0f} h ago"
    days = int(seconds // 86400)
    return "yesterday" if days == 1 else f"{days} days ago"


def eur(value, signed=False):
    """'€12,345', with + or − in front when signed; '–' when the value is unknown."""
    if value is None:
        return "–"
    sign = "−" if value < 0 else ("+" if signed and value > 0 else "")
    return f"{sign}€{abs(value):,.0f}"


def run_steps(title, steps, output):
    """Runs pipeline steps (label, module in src, function, arguments) in order inside a status box; what they
    print is kept as the log. Returns (True if every step ran and `output` was written, the log)."""
    before = output.stat().st_mtime if output.exists() else None
    log = io.StringIO()
    with st.status(f"{title}: starting", expanded=True) as status:
        for number, (label, module, function, args) in enumerate(steps, 1):
            status.update(label=f"{title}: step {number} of {len(steps)}, {label}")
            st.write(f"{number}. {label}")
            log.write(f"\n--- Step {number}: {label} ---\n")
            try:
                step = getattr(importlib.import_module(f"src.{module}"), function)
                with contextlib.redirect_stdout(log):     # stdout only: some modules need the real stderr
                    step(*args)
            except Exception:
                log.write(traceback.format_exc())
                status.update(label=f"{title}: step {number} failed ({label})", state="error", expanded=True)
                st.code(tail(log.getvalue()), language="text")
                return False, log.getvalue()
        if not output.exists() or output.stat().st_mtime == before:
            status.update(label=f"{title}: {output.name} was not written", state="error", expanded=True)
            st.code(tail(log.getvalue()), language="text")
            return False, log.getvalue()
        status.update(label=f"{title}: done", state="complete", expanded=False)
    return True, log.getvalue()


def dashboard_page(title, path, number, what_if=None):
    """A saved dashboard over the whole window, with its status and date and a button that runs its notebook
    (number) again in the background. `what_if` is a (label, path) of a simulated dashboard, one more choice in the
    date picker."""
    st.markdown(_FULL_WINDOW, unsafe_allow_html=True)
    state = pipeline.run_state()
    active = bool(state and state["active"])
    info = pipeline.notebook_status(state)[number]
    info_col, date_col, open_col, run_col = st.columns([7, 1.5, 1.7, 1.5], vertical_alignment="center")
    copies = {copy.parent.name: copy for copy in runner.RUNS_DIR.glob(f"*/{path.name}")}   # kept by runs from the app
    choices = ["Latest", *(["What-if"] if what_if else []), *sorted(copies, reverse=True)]
    day = date_col.selectbox("Date", choices, key=f"date_{number}", label_visibility="collapsed",
                             format_func=lambda day: day if day in ("Latest", "What-if") else
                             f"{datetime.strptime(day, '%Y-%m-%d'):%d %b %Y}")
    shown = copies.get(day)
    if day == "What-if":
        label, path = what_if
        meta, status_chip = f"{label} · {built(path)}", '<span class="cc-chip warn">What-if</span>'
    elif shown is None:
        meta = built(path) + (f" · {info['reason']}" if info["reason"] else "")
        status_chip = chip(info["status"], info["error"])
    else:
        meta, path = f"Saved with the run of {when(pipeline.modified(shown))}", shown
        status_chip = '<span class="cc-chip off">Earlier run</span>'
    info_col.markdown(f'<div class="cc-toolbar"><span class="cc-tool-title">{escape(title)}</span>'
                      f'{status_chip}<span class="cc-tool-meta">{escape(meta)}</span></div>',
                      unsafe_allow_html=True)
    if open_col.button("Open in browser", key=f"open_{number}", disabled=not path.exists(), **FULL):
        if not webbrowser.open(path.resolve().as_uri()):
            st.toast("No browser could be opened on this computer.")
    if run_col.button("Run again" if path.exists() else "Build now", key=f"run_{number}", type="primary",
                      disabled=active, help="Runs notebook " + number + " in the background", **FULL):
        pipeline.start_run([number])
        st.rerun()
    if info["status"] == "Failed":
        failure(info)
    if path.exists():
        html_frame(_read(str(path), path.stat().st_mtime), 900)
    else:
        st.markdown(f'<div class="cc-empty"><div class="cc-card-title">No {escape(title.lower())} yet</div>'
                    f'<div class="cc-card-text">Build it with the button above: it runs notebook {number} in the '
                    f'background, which can take a few minutes.</div></div>', unsafe_allow_html=True)


def html_frame(html, height):
    """An HTML page (a dashboard or an interactive chart) in a frame of this height."""
    if hasattr(st, "iframe"):        # newer Streamlit versions, which are removing components.v1.html
        st.iframe(html, height=height)
    else:
        components.html(html, height=height, scrolling=True)


def chart_card(path, title, note, key):
    """A saved chart on a light card (the notebooks draw them on white): title above, its one line below. A PNG is
    shown as an image, an HTML chart as the interactive chart it is."""
    with st.container(key=f"cc-fig-{key}"):
        st.markdown(f'<div class="cc-out-title">{escape(title)}</div>', unsafe_allow_html=True)
        if path.suffix == ".html":
            html_frame(_read(str(path), path.stat().st_mtime), 560)
        else:
            st.image(str(path), width="stretch")
        st.markdown(f'<div class="cc-out-note">{escape(note)}</div>', unsafe_allow_html=True)


def table_card(table, title, note, key):
    """A saved table on a card: title above, its one line below, euro and percent formats and bars for weights."""
    with st.container(key=f"cc-tab-{key}"):
        st.markdown(f'<div class="cc-out-title">{escape(title)}</div>', unsafe_allow_html=True)
        st.dataframe(table, column_config=column_formats(table), hide_index=isinstance(table.index, pd.RangeIndex),
                     height=min(36 + 35 * len(table), 420))
        if note:
            st.markdown(f'<div class="cc-out-note">{escape(note)}</div>', unsafe_allow_html=True)


def column_formats(table):
    """Formats by column name: EUR columns in euros, % columns as percentages, returns, volatilities, drawdowns and
    shares (as shares of 1) as percentages, and weights between 0 and 1 as bars."""
    formats = {}
    for column in table.columns:
        values = table[column]
        if not pd.api.types.is_numeric_dtype(values) or pd.api.types.is_bool_dtype(values):
            continue
        name, values = str(column), values.dropna()
        if "EUR" in name.upper():
            formats[column] = st.column_config.NumberColumn(format="euro")
        elif "%" in name:
            formats[column] = st.column_config.NumberColumn(format="%.2f%%")
        elif "weight" in name.lower() and len(values) and values.between(0, 1).all():
            formats[column] = st.column_config.ProgressColumn(format="percent", min_value=0.0, max_value=1.0)
        elif (any(word in name.lower() for word in ("return", "volatility", "drawdown", "share"))
              and values.abs().lt(5).all()):
            formats[column] = st.column_config.NumberColumn(format="percent")
    return formats


def notebook_output(path):
    """A notebook's text and outputs without its code, as it ran (path: an executed copy)."""
    for kind, content in results.outputs(path):
        if kind == "markdown":
            st.markdown(content, unsafe_allow_html=True)
        elif kind == "text":
            st.code(tail(content), language="text")
        elif kind == "image":
            st.image(content)               # its own size, as in the notebook
        elif kind == "html":
            st.html(f'<div class="cc-out-html">{content}</div>')
        elif kind == "plotly":
            st.plotly_chart(content)
        else:
            name, value, trace = content
            st.error(f"{name}: {value}")
            st.code(tail(trace), language="text")


def run_panel():
    """Before the page: notes a run that goes on and returns True, so that live_panel() follows the page. When a run
    that this session watched has ended: a message about it, the Optimization page ticks again what is not up to
    date, and its Results show the last notebook of the run."""
    state = pipeline.run_state()
    if state and state["active"]:
        st.session_state["watched_run"] = state["started"]
        return True
    if state and st.session_state.get("watched_run") == state["started"]:
        del st.session_state["watched_run"]
        for key in [key for key in st.session_state if key.startswith("tick_")]:
            del st.session_state[key]
        ran = [number for number in state["notebooks"] if number in state["done"] or number == state.get("failed")]
        if shown := [number for number in ran if number in results.SHORT]:
            st.session_state["results_notebook"] = shown[-1]
        _announce(state)
    return False


@st.fragment(run_every=2)
def live_panel():
    """While notebooks run: a panel in the bottom right corner with their progress, the log and a Stop button. It
    refreshes every two seconds; when the run ends, the page reloads. It comes after the page, so that the page's own
    elements keep their place: tabs and expanders stay as they are when a run starts or ends."""
    state = pipeline.run_state()
    if not (state and state["active"]):
        st.rerun()                           # the whole page, with the new results
    now = datetime.now()
    numbers, done = state["notebooks"], state["done"]
    current = state["current"]
    items = []
    for number in numbers:
        name = escape(pipeline.title(number) if number in pipeline.NOTEBOOKS else number)
        if number in done:
            items.append(f'<div class="cc-run-item done"><span>{name}</span><i>{runner.duration(done[number])}</i>'
                         f'</div>')
        elif number == current:
            seconds = (now - datetime.fromisoformat(state["current_started"])).total_seconds()
            cells = f"cell {state['cell']} of {state['cells']} · " if state["cells"] else ""
            items.append(f'<div class="cc-run-item now"><span>{name}</span><i>{cells}{runner.duration(seconds)}</i>'
                         f'</div>')
        else:
            items.append(f'<div class="cc-run-item next"><span>{name}</span><i>waiting</i></div>')
    with st.container(key="cc-run"):
        total = (now - datetime.fromisoformat(state["started"])).total_seconds()
        st.markdown(f'<div class="cc-run-head"><b>Running notebooks</b><span>{len(done) + 1} of {len(numbers)} · '
                    f'{runner.duration(total)}</span></div><div class="cc-run-list">{"".join(items)}</div>',
                    unsafe_allow_html=True)
        share = state["cell"] / state["cells"] if state["cells"] else 0
        st.progress(min((len(done) + share) / len(numbers), 1.0))
        log_col, stop_col = st.columns(2)
        with log_col.popover("Log", **POPOVER_FULL):
            log = runner.LOG_FILE.read_text(encoding="utf-8", errors="replace") if runner.LOG_FILE.exists() else ""
            st.code(tail(log) or "Nothing printed yet.", language="text")
        if stop_col.button("Stop", key="cc-stop", **FULL):
            pipeline.stop_run()
            st.rerun()


def _announce(state):
    """A message when a run that this session watched has ended."""
    failed = state.get("failed")
    if state.get("error") == "Stopped":
        st.toast("The run was stopped.", icon="⏹️")
    elif state.get("error"):
        where = pipeline.title(failed) if failed in pipeline.NOTEBOOKS else "The run"
        st.toast(f"{where} failed: {state['error']}", icon="⚠️")
    else:
        numbers = state["notebooks"]
        what = pipeline.title(numbers[0]) if len(numbers) == 1 else f"{len(numbers)} notebooks"
        seconds = (datetime.fromisoformat(state["finished"]) - datetime.fromisoformat(state["started"])).total_seconds()
        st.toast(f"{what} finished in {runner.duration(seconds)}.", icon="✅")


def tail(text):
    return "\n".join(text.strip().splitlines()[-LOG_LINES:])


@st.cache_data(show_spinner=False, max_entries=2)
def _base64(path, mtime):
    return base64.b64encode(Path(path).read_bytes()).decode()


@st.cache_data(show_spinner=False, max_entries=4)
def _read(path, mtime):
    return Path(path).read_text(encoding="utf-8")
