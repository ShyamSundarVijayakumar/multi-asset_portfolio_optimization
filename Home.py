"""Portfolio Control Center: the Streamlit app around the notebooks. Start it in the project folder with
streamlit run Home.py"""
import streamlit as st

from src.app import ui

st.set_page_config(page_title="Portfolio Control Center", page_icon="📊", layout="wide")
ui.apply_theme()

page = st.navigation([
    st.Page("app_pages/overview.py", title="Home", icon=":material/space_dashboard:", default=True),
    st.Page("app_pages/portfolio.py", title="Portfolio", icon=":material/donut_large:"),
    st.Page("app_pages/risk.py", title="Risk", icon=":material/monitoring:"),
    st.Page("app_pages/optimization.py", title="Optimization", icon=":material/model_training:"),
    st.Page("app_pages/inputs.py", title="Inputs", icon=":material/input:"),
    st.Page("app_pages/simulator.py", title="Simulator", icon=":material/science:"),
], position=ui.NAV_POSITION)
running = ui.run_panel()        # a message when a run has ended
page.run()
if running:
    ui.live_panel()             # the progress of running notebooks, on every page
