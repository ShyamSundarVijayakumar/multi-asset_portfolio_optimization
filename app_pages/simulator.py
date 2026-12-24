"""Simulator: how a new asset would change the risk of the portfolio (a what-if run of the risk dashboard)."""
import os
from datetime import datetime

import pandas as pd
import streamlit as st
import yfinance as yf

from src.app import pipeline, ui
from src.utils import M_PATH, P_PATH, purge_simulations, read_clean_dataframe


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
    """Adds the asset to the positions file and the ticker mapper, runs the risk dashboard's steps, puts both files
    back exactly as they were and opens the risk dashboard."""
    if not (P_PATH.exists() and M_PATH.exists()):
        st.error("The positions file or the ticker mapper is missing: build the portfolio dashboard first.")
        return
    df_p, df_m = read_clean_dataframe(P_PATH), read_clean_dataframe(M_PATH)
    if not isin:
        st.error("Please enter the ISIN of the asset before running the simulation.")
        return
    if isin in df_p["ISIN"].astype(str).values or isin in df_m["ISIN"].astype(str).values:
        st.error(f"ISIN {isin} is already in your positions or the ticker mapper.")
        return
    if name in df_p["Security Name"].astype(str).values or name in df_m["Security Name"].astype(str).values:
        st.error(f"{name} is already in your positions or the ticker mapper.")
        return
    price = live_price(ticker)
    if price is None:
        return

    sim_p = pd.DataFrame([{
        "ISIN": isin, "Security Name": name, "Last Bought Date": datetime.today().strftime("%Y-%m-%d"),
        "Current Quantity": amount / price, "Average Buy Price (EUR)": price, "Current Price (EUR)": price,
        "Native Currency": "EUR", "Sector": "Simulated", "Industry": "Simulated", "Country": "Simulated",
        "Unrealized PnL (EUR)": 0.0, "Is_Simulation": True,
    }])
    sim_m = pd.DataFrame([{"ISIN": isin, "Security Name": name, "yfinance_tickters": ticker,
                           "asset_class": asset_class, "Is_Simulation": True}])
    originals = {path: (path.read_bytes(), path.stat()) for path in (P_PATH, M_PATH)}
    pd.concat([df_p, sim_p], ignore_index=True).to_csv(P_PATH, index=False)
    pd.concat([df_m, sim_m], ignore_index=True).to_csv(M_PATH, index=False)
    try:
        ok, _ = ui.run_steps("Risk simulation", pipeline.RISK_STEPS, pipeline.RISK_DASHBOARD)
    finally:
        for path, (content, stat) in originals.items():   # both files as before, whatever happened in the run,
            path.write_bytes(content)                          # with their old dates, so nothing looks changed
            os.utime(path, ns=(stat.st_atime_ns, stat.st_mtime_ns))
    if ok:
        st.session_state["simulated"] = (name, pipeline.modified(pipeline.RISK_DASHBOARD))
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
            running = bool(state and state["active"])     # notebooks in the background write the same files
            if running:
                st.info("Notebooks are running: the simulation can start when they have finished.")
            if st.button("Run the risk simulation", type="primary", disabled=running, **ui.FULL):
                simulate(label.strip(), options[label], asset_class, isin, amount)
with info_col:
    ui.card("simulator", "How it works",
            "The asset is added to your positions and the ticker mapper for one run of the risk dashboard's steps; "
            "then both files are put back exactly as they were. The risk dashboard opens with the asset included.",
            "What-if", "off", "Build the risk dashboard again afterwards: until then it and the asset class "
                              "files of notebook 03 include the asset.")
    if st.button("Clear all simulation data", **ui.FULL):
        if purge_simulations():
            st.success("Removed the simulated rows from your files.")
        else:
            st.info("No simulated rows found.")
