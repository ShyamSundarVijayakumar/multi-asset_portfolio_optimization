"""Risk: the Master Risk Dashboard of notebook 03, over the whole window, and the one of the last simulation."""
import streamlit as st

from src.app import pipeline, simulation, ui

last = simulation.last()
if st.session_state.pop("show_what_if", False) and last:     # the simulator has just built it
    st.session_state["date_03"] = "What-if"
elif not last and st.session_state.get("date_03") == "What-if":
    del st.session_state["date_03"]
ui.dashboard_page("Risk dashboard", pipeline.RISK_DASHBOARD, "03",
                  what_if=(f"With {last['name']} for {ui.eur(last['amount'])}", simulation.DASHBOARD) if last else None)
