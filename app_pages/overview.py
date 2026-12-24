"""Home: headline figures of the portfolio, the latest saved dashboards and results, and the state of your
statements and ETF holdings."""
from html import escape

import streamlit as st

from src.app import inputs, pipeline, ui
from src.config import ETF_REMINDER_DAYS
from src.data.ocr import scans_waiting


@st.cache_data(show_spinner=False)
def kpis(file_dates):
    """Headline figures, read again whenever one of the files changes (file_dates)."""
    return pipeline.portfolio_kpis()


def run_button(label, numbers, key, help_text):
    """A button that runs these notebooks in the background; disabled while a run goes on or with nothing to run."""
    if st.button(label, key=key, disabled=active or not numbers, help=help_text, **ui.FULL):
        pipeline.start_run(numbers)
        st.rerun()


def dashboard_card(column, icon, number, page, path, title, text):
    """The card of a dashboard with its Open and Run buttons."""
    info = statuses[number]
    with column:
        ui.card(icon, title, text, info["status"], ui.STATUS_TONE[info["status"]], ui.built(path),
                info["reason"] or info["error"] or "")
        left, right = st.columns([1, 1.45])
        if left.button("Open", key=f"open_{number}", type="primary", disabled=not path.exists(), **ui.FULL):
            st.switch_page(page)
        with right:
            run_button("Run again" if path.exists() else "Build now", [number], f"run_{number}",
                       f"Runs notebook {number} in the background")


ui.home_background()
positions_date = pipeline.modified(pipeline.POSITIONS)
ui.hero("Portfolio Control Center", "Your portfolio at a glance",
        f"Positions as of {ui.when(positions_date)}" if positions_date
        else "No positions yet: build the portfolio dashboard first.")

k = kpis(tuple(pipeline.modified(p) for p in (pipeline.POSITIONS, pipeline.SUMMARY, pipeline.ISSUES)))
unrealized_share = (f"{k['unrealized'] / k['invested']:+.1%} on the amount invested"
                    if k["unrealized"] is not None and k["invested"] else "open positions")
ui.kpi_grid([
    ("Total value", ui.eur(k["value"]), f"{k['positions']} positions" if k["positions"] else "–", ""),
    ("Unrealized PnL", ui.eur(k["unrealized"], signed=True), unrealized_share,
     "" if not k["unrealized"] else ("gain" if k["unrealized"] > 0 else "loss")),
    ("Net realized PnL", ui.eur(k["realized"], signed=True), "closed positions, all years",
     "" if not k["realized"] else ("gain" if k["realized"] > 0 else "loss")),
    ("Data issues", "–" if k["issues"] is None else str(k["issues"]),
     "see the Data Issues tab in the portfolio dashboard" if k["issues"] else "nothing to fix",
     "warn" if k["issues"] else ""),
])

state = pipeline.run_state()
active = bool(state and state["active"])
statuses = pipeline.notebook_status(state)

ui.section("Dashboards and tools")
portfolio_col, risk_col, optimization_col, simulator_col = st.columns(4, gap="medium")
dashboard_card(portfolio_col, "portfolio", "02", "app_pages/portfolio.py", pipeline.PORTFOLIO_DASHBOARD,
               "Portfolio dashboard", "Allocation, look-through exposure, PnL and income: notebook 02.")
dashboard_card(risk_col, "risk", "03", "app_pages/risk.py", pipeline.RISK_DASHBOARD,
               "Risk dashboard", "Correlations, risk against return and portfolio risk figures: notebook 03.")
with optimization_col:
    steps = [statuses[number] for number in pipeline.OPTIMIZATION]
    stale = [info for info in steps if info["status"] in ("Out of date", "Failed", "Not run yet")]
    if any(info["status"] == "In this run" for info in steps):
        label, tone = "In this run", "run"
    elif failed := sum(info["status"] == "Failed" for info in steps):
        label, tone = f"{failed} failed", "loss"
    elif all(info["status"] == "Not run yet" for info in steps):
        label, tone = "Not run yet", "off"
    elif stale:
        label, tone = f"{len(stale)} out of date", "warn"
    else:
        label, tone = "Up to date", "ok"
    last = max((info["ran"] for info in steps if info["ran"]), default=None)
    ui.card("optimization", "Optimization", "Features, forecasts, covariance, NSGA-II, backtest and switching "
            "plan: notebooks 04 to 11.", label, tone,
            f"Last result {ui.when(last)} · {ui.ago(last)}" if last else "Not run yet")
    left, right = st.columns([1, 1.45])
    if left.button("Open", key="open_optimization", type="primary", **ui.FULL):
        st.switch_page("app_pages/optimization.py")
    with right:
        # everything that is not up to date, from 02 on, as 04 reads the results of 02 and 03 (notebook 01, which
        # reads your statements, has its own button on the Inputs page)
        run_button("Run out of date", [number for number, info in statuses.items() if number != "01"
                                       and info["status"] in ("Out of date", "Failed", "Not run yet")],
                   "run_optimization", "Runs every notebook that is not up to date, in order, in the background")
with simulator_col:
    ui.card("simulator", "What-if simulator",
            "How a new asset would change the risk of the portfolio, before you buy it.",
            "What-if", "off", "Uses the risk dashboard's steps")
    if st.button("Open", key="open_simulator", type="primary", **ui.FULL):
        st.switch_page("app_pages/simulator.py")

ui.section("Inputs")
chips = "".join(f'<span class="cc-chip {source["tone"]}">Source {source["source"]}: {escape(source["status"])}</span>'
                for source in inputs.statement_sources())
if statuses["01"]["status"] == "Failed":
    chips = (f'<span class="cc-chip loss" title="{escape(statuses["01"]["error"] or "")}">Notebook 01 stopped</span>'
             + chips)
if waiting := scans_waiting():
    chips += f'<span class="cc-chip warn">{len(waiting)} scan{"s" if len(waiting) > 1 else ""} wait for OCR</span>'
strip_col, open_col = st.columns([5, 1], vertical_alignment="center")
strip_col.markdown(f'<div class="cc-strip"><b>Statements</b>{chips}</div>', unsafe_allow_html=True)
if open_col.button("Open inputs", key="open_inputs", **ui.FULL):
    st.switch_page("app_pages/inputs.py")
try:
    etf_status = pipeline.etf_status()
except Exception as error:
    st.warning(f"The ETF status could not be read; check the ETF entries in the .env file. "
               f"({type(error).__name__}: {error})")
else:
    ui.etf_card(etf_status)
    note_col, update_col = st.columns([3, 1], vertical_alignment="center")
    note_col.caption(f"An ETF with a new holdings file is updated by the next portfolio run. Download a new "
                     f"holdings file from the ETF provider when one is older than {ETF_REMINDER_DAYS} days.")
    ui.update_all_etfs(update_col, active)
