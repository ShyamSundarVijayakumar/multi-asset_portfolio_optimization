"""Risk: the Master Risk Dashboard of notebook 03, over the whole window."""
import streamlit as st

from src.app import pipeline, ui

# after a simulation the dashboard includes the simulated asset, until it is built again
simulated = st.session_state.get("simulated")     # (asset, when the simulation wrote the dashboard)
if simulated and pipeline.modified(pipeline.RISK_DASHBOARD) != simulated[1]:
    del st.session_state["simulated"]
    simulated = None
ui.dashboard_page("Risk dashboard", pipeline.RISK_DASHBOARD, pipeline.RISK_STEPS, [pipeline.POSITIONS],
                  run_key="risk", note=f"Includes the simulated {simulated[0]}" if simulated else None)
