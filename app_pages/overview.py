"""Home: headline figures of the portfolio, the latest saved dashboards and the state of the ETF holdings."""
import streamlit as st

from src.app import pipeline, ui
from src.config import ETF_REMINDER_DAYS


@st.cache_data(show_spinner=False)
def kpis(file_dates):
    """Headline figures, read again whenever one of the files changes (file_dates)."""
    return pipeline.portfolio_kpis()


def open_or_run(run_key, page, path):
    """Open and Run buttons under a dashboard card."""
    left, right = st.columns(2)
    if left.button("Open", key=f"open_{run_key}", type="primary", disabled=not path.exists(), **ui.FULL):
        st.switch_page(page)
    if right.button("Run again" if path.exists() else "Build now", key=f"run_{run_key}", **ui.FULL):
        st.session_state["run"] = run_key      # the dashboard page runs the steps and shows their progress
        st.switch_page(page)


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
     "see the Data Issues tab" if k["issues"] else "nothing to fix", "warn" if k["issues"] else ""),
])

ui.section("Dashboards and tools")
portfolio_col, risk_col, simulator_col = st.columns(3, gap="medium")
with portfolio_col:
    ui.card("portfolio", "Portfolio dashboard",
            "Allocation, look-through exposure, PnL and income: notebook 02.",
            *ui.build_status(pipeline.PORTFOLIO_DASHBOARD, pipeline.portfolio_inputs()))
    open_or_run("portfolio", "app_pages/portfolio.py", pipeline.PORTFOLIO_DASHBOARD)
with risk_col:
    ui.card("risk", "Risk dashboard",
            "Correlations, risk against return and portfolio risk figures: notebook 03.",
            *ui.build_status(pipeline.RISK_DASHBOARD, [pipeline.POSITIONS]))
    open_or_run("risk", "app_pages/risk.py", pipeline.RISK_DASHBOARD)
with simulator_col:
    ui.card("simulator", "What-if simulator",
            "How a new asset would change the risk of the portfolio, before you buy it.",
            "What-if", "off", "Uses the risk dashboard's steps")
    if st.button("Open", key="open_simulator", type="primary", **ui.FULL):
        st.switch_page("app_pages/simulator.py")

ui.section("ETF holdings")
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
    with update_col.popover("Update all ETFs", **ui.POPOVER_FULL):
        st.markdown("Reads the holdings file of every ETF again and looks up each holding on Yahoo Finance, "
                    "then rebuilds the portfolio dashboard. It can take a while: a second or two per holding.")
        if st.button("Update all and rebuild", key="update_all", type="primary", **ui.FULL):
            st.session_state["update_all_etfs"] = True     # the portfolio page runs its steps with every ETF
            st.session_state["run"] = "portfolio"
            st.switch_page("app_pages/portfolio.py")
