"""Simulator: how a new asset would change the risk of the portfolio (a what-if run of the risk dashboard)."""
import pandas as pd
import streamlit as st
import yfinance as yf

from src.app import pipeline, simulation, ui


def live_price(ticker):
    """Last price of a Yahoo Finance ticker; None, with a message, if there is none."""
    try:
        quote = yf.Ticker(ticker)
        price = quote.fast_info.get("lastPrice", None)
        if price is None or price <= 0:
            history = quote.history(period="1d")
            price = history["Close"].iloc[-1] if not history.empty else None
    except Exception as e:
        st.error(f"Could not fetch market data for {ticker}: {e}")
        return None
    if not price or price <= 0:
        st.error(f"No live price found for {ticker}.")
        return None
    return float(price)


def simulate(name, ticker, asset_class, isin, amount):
    """Builds the risk dashboard with the asset in a folder of its own (src/app/simulation.py) and opens it."""
    if not (pipeline.POSITIONS.exists() and pipeline.MAPPER.exists()):
        st.error("The positions file or the ticker mapper is missing: build the portfolio dashboard first.")
        return
    if not isin:
        st.error("Please enter the ISIN of the asset before running the simulation.")
        return
    files = [pd.read_csv(path) for path in (pipeline.POSITIONS, pipeline.MAPPER)]
    for column, value in [("ISIN", isin), ("Security Name", name)]:
        if any(value in file[column].astype(str).values for file in files):
            st.error(f"{value} is already in your positions or the ticker mapper.")
            return
    price = live_price(ticker)
    if price is None:
        return
    ok, _ = ui.run_steps("Risk simulation", simulation.steps(name, ticker, asset_class, isin, amount, price),
                         simulation.DASHBOARD)
    if ok:
        st.session_state["show_what_if"] = True
        st.switch_page("app_pages/risk.py")


ui.hero("What-if simulator", "Try a new asset on your portfolio",
        "See how its risk and return would change the portfolio before you buy it.")
form_col, info_col = st.columns([3, 2], gap="large")
with form_col:
    search_term = st.text_input("Search asset name (Yahoo Finance)", placeholder="e.g. Apple or Vanguard")
    if search_term:
        try:
            results = yf.Search(search_term, max_results=3).quotes
            options = {f"{r.get('shortname', 'Unknown')} ({r.get('symbol')})": r.get("symbol")
                       for r in results if "symbol" in r}
        except Exception:
            options = {}
        if not options:
            st.info("No instrument found for this name.")
        else:
            label = st.selectbox("Instrument", list(options))
            asset_class = st.selectbox("Asset class", ["Equity (Stock)", "ETF", "Cryptocurrency", "Commodity"])
            isin = st.text_input("ISIN").strip()
            amount = st.number_input("Amount to invest (EUR)", min_value=250.0, step=100.0)
            state = pipeline.run_state()
            running = bool(state and state["active"])     # notebooks in the background write the files it copies
            if running:
                st.info("Notebooks are running: the simulation can start when they have finished.")
            if st.button("Run the risk simulation", type="primary", disabled=running, **ui.FULL):
                simulate(label.strip(), options[label], asset_class, isin, amount)
with info_col:
    ui.card("simulator", "How it works",
            "The asset is added to copies of your positions and prices in data/simulation, and the risk dashboard is "
            "built from them. Your files, the real risk dashboard and the optimization never see it.",
            "What-if", "off", "It opens on the Risk page as What-if in the date picker; Latest is the real one.")
    if last := simulation.last():
        st.caption(f"Last simulation: {last['name']} for {ui.eur(last['amount'])}, "
                   f"{ui.when(pipeline.modified(simulation.DASHBOARD))}")
        if st.button("Open last simulation", **ui.FULL):
            st.session_state["show_what_if"] = True
            st.switch_page("app_pages/risk.py")
        if st.button("Delete last simulation", **ui.FULL):
            simulation.clear()
            st.rerun()
