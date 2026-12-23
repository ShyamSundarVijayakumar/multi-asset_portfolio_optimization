"""What the app runs and reads: the dashboard steps of notebooks 02 and 03, and the files they save."""
import importlib
from datetime import datetime
from pathlib import Path

import pandas as pd

from src.config import CHARTS_DIR, PROCESSED_DIR

PORTFOLIO_DASHBOARD = CHARTS_DIR / "Master_Dashboard.html"
RISK_DASHBOARD = CHARTS_DIR / "Master_Risk_Dashboard.html"
POSITIONS = PROCESSED_DIR / "Consolidated_Portfolio_Positions.csv"
SUMMARY = PROCESSED_DIR / "Overall_PnL_and_Tax_Summary.xlsx"
ISSUES = PROCESSED_DIR / "Data_Issues.csv"

# (label, module in src, function, arguments) per step, in the order the notebooks run them
PORTFOLIO_STEPS = [
    ("Portfolio engine", "02_portfolio_tracker", "execute_portfolio_engine", ()),
    ("ETF holdings (changed ones only)", "02_portfolio_tracker", "run_update_orchestrator", ()),
    ("Look-through analysis", "02_portfolio_tracker", "generate_look_through", ()),
    ("Master dashboard", "02_portfolio_tracker", "generate_dash", ()),
]
# the same with every ETF updated, for the Update all ETFs button on Home
PORTFOLIO_STEPS_ALL_ETFS = [
    PORTFOLIO_STEPS[0],
    ("ETF holdings (all)", "02_portfolio_tracker", "run_update_orchestrator", (True,)),
    *PORTFOLIO_STEPS[2:],
]
RISK_STEPS = [
    ("Synthetic real estate and bonds", "03_risk_analysis", "step1_synthetic_generation", ()),
    ("Market data and EUR/USD", "03_risk_analysis", "step2_fx_sync", ()),
    ("Asset class files", "03_risk_analysis", "step3_data_consolidation", ()),
    ("Equal-weight indices", "03_risk_analysis", "step4_index_construction", ()),
    ("Risk dashboard", "03_risk_analysis", "step5_generate_dashboard", ()),
]


def modified(path):
    """When a file was last written; None if it does not exist."""
    return datetime.fromtimestamp(path.stat().st_mtime) if path.exists() else None


def inputs_changed(output, inputs):
    """True if one of the input files was written after the output."""
    built = modified(output)
    return built is not None and any(path.exists() and modified(path) > built for path in inputs)


def etf_status():
    """Each ETF's holdings file date, last update and status (src/data/ETF_holdings_enriched.py). Raises if the
    ETF settings in the .env file are missing."""
    return importlib.import_module("src.02_portfolio_tracker").etf_status()


def portfolio_inputs():
    """The files the portfolio dashboard is built from: the platform input files of notebook 01 (and the platform 5
    file entered by hand), and each ETF's holdings file, manual map and enriched file."""
    inputs = sorted(PROCESSED_DIR.glob("portfolio_platform*_input.csv"))
    try:
        for etf in importlib.import_module("src.02_portfolio_tracker").etf_registry.values():
            inputs += [Path(etf[key]) for key in ("input", "map", "output") if etf[key] is not None]
    except Exception:       # ETF settings missing from the .env file: Home shows why
        pass
    return inputs


def portfolio_kpis():
    """Headline figures from the saved files, in EUR: total value, amount invested, unrealized and net realized
    PnL, plus the number of positions and data issues. A figure whose file is missing or unreadable is None."""
    kpis = dict.fromkeys(["value", "invested", "unrealized", "realized", "positions", "issues"])
    try:
        pos = pd.read_csv(POSITIONS)
        kpis["value"] = float((pos["Current Quantity"] * pos["Current Price (EUR)"]).sum())
        kpis["positions"] = len(pos)
        if "Average Buy Price (EUR)" in pos:
            kpis["invested"] = float((pos["Current Quantity"] * pos["Average Buy Price (EUR)"]).sum())
        if "Unrealized PnL (EUR)" in pos:
            kpis["unrealized"] = float(pd.to_numeric(pos["Unrealized PnL (EUR)"], errors="coerce").sum())
    except (FileNotFoundError, KeyError, ValueError):
        pass
    try:
        metrics = pd.read_excel(SUMMARY, sheet_name="Performance Metrics")
        realized = dict(zip(metrics["Performance Metric"], metrics["Value"])).get("Net Realized PnL (EUR)")
        kpis["realized"] = None if realized is None else float(realized)
    except (FileNotFoundError, KeyError, ValueError):
        pass
    try:
        kpis["issues"] = len(pd.read_csv(ISSUES))
    except FileNotFoundError:
        pass
    except pd.errors.EmptyDataError:
        kpis["issues"] = 0
    return kpis
