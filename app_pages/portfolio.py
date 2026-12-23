"""Portfolio: the Master Dashboard of notebook 02, over the whole window."""
import streamlit as st

from src.app import pipeline, ui

# Update all ETFs on Home runs the steps with every ETF updated; otherwise only the changed ones are
update_all = st.session_state.pop("update_all_etfs", False)
ui.dashboard_page("Portfolio dashboard", pipeline.PORTFOLIO_DASHBOARD,
                  pipeline.PORTFOLIO_STEPS_ALL_ETFS if update_all else pipeline.PORTFOLIO_STEPS,
                  pipeline.portfolio_inputs(), run_key="portfolio")
