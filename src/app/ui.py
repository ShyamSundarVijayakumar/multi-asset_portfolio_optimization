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

import streamlit as st
import streamlit.components.v1 as components

from src.app import pipeline
from src.config import ETF_REMINDER_DAYS

ASSETS_DIR = Path(__file__).resolve().parents[2] / "assets"
# the navigation bar sits at the top from Streamlit 1.46 on; older versions show it in the sidebar
NAV_POSITION = "top" if tuple(int(p) for p in st.__version__.split(".")[:2]) >= (1, 46) else "sidebar"
LOG_LINES = 200   # last lines of a run's log that the app shows
# full-width buttons: width="stretch" in newer Streamlit versions, use_container_width in older ones
FULL = {"width": "stretch"} if "width" in inspect.signature(st.button).parameters else {"use_container_width": True}
POPOVER_FULL = ({"width": "stretch"} if "width" in inspect.signature(st.popover).parameters
                else {"use_container_width": True})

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
.cc-card { min-height: 190px; margin-bottom: 0.5rem; }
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
.cc-card-meta { margin-top: 14px; font-size: 12.5px; color: #cbd5e1; font-variant-numeric: tabular-nums; }
.cc-chip {
  padding: 3px 10px; border-radius: 999px; border: 1px solid; font-size: 11.5px; font-weight: 600; white-space: nowrap;
}
.cc-chip.ok { color: #86efac; border-color: rgba(34, 197, 94, 0.35); background: rgba(34, 197, 94, 0.10); }
.cc-chip.warn { color: #fcd34d; border-color: rgba(245, 158, 11, 0.35); background: rgba(245, 158, 11, 0.10); }
.cc-chip.off { color: var(--cc-muted); border-color: var(--cc-border); background: rgba(148, 163, 184, 0.08); }
.cc-chip.loss { color: #fca5a5; border-color: rgba(239, 68, 68, 0.35); background: rgba(239, 68, 68, 0.10); }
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


def card(icon, title, text, chip, tone, meta):
    """A card for one area of the app; its buttons follow below it."""
    st.markdown(f'<div class="cc-card"><div class="cc-card-top"><span class="cc-icon">{ICONS[icon]}</span>'
                f'<span class="cc-chip {tone}">{escape(chip)}</span></div>'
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


def _day(day):
    """'20 Dec 2026' with how long ago below it; '–' without a date."""
    if not isinstance(day, date):
        return "–"
    days = (date.today() - day).days
    ago_text = "today" if days <= 0 else "yesterday" if days == 1 else f"{days} days ago"
    return f"{day:%d %b %Y}<small>{ago_text}</small>"


def build_status(path, inputs):
    """(chip, tone, meta) of a saved result: up to date, inputs changed since, or not built yet."""
    built = pipeline.modified(path)
    if built is None:
        return "Not built yet", "off", "Not built yet"
    if pipeline.inputs_changed(path, inputs):
        return "Inputs changed since", "warn", f"Built {when(built)} · {ago(built)}"
    return "Up to date", "ok", f"Built {when(built)} · {ago(built)}"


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
                st.code(_tail(log.getvalue()), language="text")
                return False, log.getvalue()
        if not output.exists() or output.stat().st_mtime == before:
            status.update(label=f"{title}: {output.name} was not written", state="error", expanded=True)
            st.code(_tail(log.getvalue()), language="text")
            return False, log.getvalue()
        status.update(label=f"{title}: done", state="complete", expanded=False)
    return True, log.getvalue()


def dashboard_page(title, path, steps, inputs, run_key, note=None):
    """A saved dashboard over the whole window, with its date, a log of the last run and a button that rebuilds
    it. `run_key` names this dashboard for the Run buttons on Home."""
    st.markdown(_FULL_WINDOW, unsafe_allow_html=True)
    if message := st.session_state.pop(f"toast_{run_key}", None):
        st.toast(message)
    requested = st.session_state.pop("run", None) == run_key
    chip, tone, meta = build_status(path, inputs)
    info, log_col, open_col, run_col = st.columns([7, 1.5, 1.7, 1.5], vertical_alignment="center")
    note_chip = f'<span class="cc-chip warn">{escape(note)}</span>' if note else ""
    info.markdown(f'<div class="cc-toolbar"><span class="cc-tool-title">{escape(title)}</span>'
                  f'<span class="cc-chip {tone}">{escape(chip)}</span>{note_chip}'
                  f'<span class="cc-tool-meta">{escape(meta)}</span></div>', unsafe_allow_html=True)
    if log := st.session_state.get(f"log_{run_key}"):
        with log_col.popover("Last run log", **POPOVER_FULL):
            st.code(_tail(log), language="text")
    if open_col.button("Open in browser", key=f"open_{run_key}", disabled=not path.exists(), **FULL):
        if not webbrowser.open(path.resolve().as_uri()):
            st.toast("No browser could be opened on this computer.")
    if run_col.button("Run again" if path.exists() else "Build now", key=f"run_{run_key}", type="primary",
                      **FULL) or requested:
        ok, log = run_steps(title, steps, path)
        st.session_state[f"log_{run_key}"] = log
        if ok:
            st.session_state[f"toast_{run_key}"] = f"{title} rebuilt"
            st.rerun()
    if path.exists():
        html = _read(str(path), path.stat().st_mtime)
        if hasattr(st, "iframe"):        # newer Streamlit versions, which are removing components.v1.html
            st.iframe(html, height=900)
        else:
            components.html(html, height=900, scrolling=True)
    else:
        st.markdown(f'<div class="cc-empty"><div class="cc-card-title">No {escape(title.lower())} yet</div>'
                    f'<div class="cc-card-text">Build it with the button above: it runs the steps of the notebook '
                    f'and can take a few minutes.</div></div>', unsafe_allow_html=True)


def _tail(text):
    return "\n".join(text.strip().splitlines()[-LOG_LINES:])


@st.cache_data(show_spinner=False, max_entries=2)
def _base64(path, mtime):
    return base64.b64encode(Path(path).read_bytes()).decode()


@st.cache_data(show_spinner=False, max_entries=4)
def _read(path, mtime):
    return Path(path).read_text(encoding="utf-8")
