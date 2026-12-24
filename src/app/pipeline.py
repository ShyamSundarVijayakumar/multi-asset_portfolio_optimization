"""What the app runs and reads: the notebooks, the files they save, their status and the runs in the background."""
import importlib
import os
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

import pandas as pd

from src.app import runner
from src.config import CHARTS_DIR, CONFIG_DIR, DATA_DIR, PROCESSED_DIR, PROJECT_ROOT

PORTFOLIO_DASHBOARD = CHARTS_DIR / "Master_Dashboard.html"
RISK_DASHBOARD = CHARTS_DIR / "Master_Risk_Dashboard.html"
POSITIONS = PROCESSED_DIR / "Consolidated_Portfolio_Positions.csv"
SUMMARY = PROCESSED_DIR / "Overall_PnL_and_Tax_Summary.xlsx"
ISSUES = PROCESSED_DIR / "Data_Issues.csv"
MAPPER = CONFIG_DIR / "yfinance_ticker_mapper.csv"
TAX_FILES = [CONFIG_DIR / "tax_settings.csv", CONFIG_DIR / "tax_classification.csv"]

# Each notebook: its title, the file under data/ that its run writes last (the newest match of the pattern), the
# notebooks whose results it reads and the files you edit that it reads (see inputs_of). A notebook is out of date
# when one of these notebooks is not up to date or ran after it, or one of these files changed after it ran.
NOTEBOOKS = {
    "01": ("Data extraction", "processed/portfolio_platform[1-4]_input.csv", [], []),   # its files: your statements
    "02": ("Portfolio tracker", "charts/Master_Dashboard.html", [], []),     # its files: portfolio_inputs()
    "03": ("Risk analysis", "charts/Master_Risk_Dashboard.html", ["02"],
           [MAPPER, PROCESSED_DIR / "portfolio_platform5_input.csv"]),
    "04": ("Feature engineering", "features/master_dataset.parquet", ["03"], []),
    "05": ("EDA and feature QA", "features/clean_features_after_EDA.parquet", ["04"], []),
    "06": ("Target engineering", "features/model_ready_dataset.parquet", ["05"], []),
    "07": ("Walk-forward baseline model", "interim/optimizer_inputs.parquet", ["05", "06"], []),
    "08": ("Covariance construction", "interim/covariance_20d.parquet", ["05", "07"], []),
    "09": ("NSGA-II optimization", "interim/optimal_weights_pipeline.parquet", ["02", "07", "08"], [MAPPER]),
    "10": ("Walk-forward backtest", "interim/final_allocation.parquet", ["02", "05", "07", "08"],
           [MAPPER, *TAX_FILES]),
    "11": ("Switching plan", "charts/switching_plan/*/*", ["02", "05", "10"],
           [MAPPER, *TAX_FILES, CONFIG_DIR / "switch_overrides.csv"]),
}
OPTIMIZATION = ["04", "05", "06", "07", "08", "09", "10", "11"]
# The statement sources of notebook 01: the .env name of each folder, the files notebook 01 reads in it (Source B
# moves them to original_files_archive) and the file it writes for the source in data/processed. It finds Source A's
# folder from the notebooks folder and the others under data/.
SOURCES = {
    "A": ("platform_1", ["*.pdf"], "portfolio_platform1_input.csv"),
    "B": ("platform_2", ["*.pdf", "original_files_archive/*.pdf"], "portfolio_platform2_input.csv"),
    "C": ("platform_3", ["*.csv"], "portfolio_platform3_input.csv"),
    "D": ("platform_4", ["*.csv"], "portfolio_platform4_input.csv"),
}
# how a notebook's status reads as the reason why a later notebook is out of date
_AS_REASON = {"Out of date": "is out of date", "Failed": "failed", "Not run yet": "has not run yet",
              "In this run": "runs now"}

# the steps of notebook 03, which the what-if simulator runs with the simulated asset; like the notebook, without
# the equal-weight indices (step4_index_construction), as the optimization uses the individual assets
RISK_STEPS = [
    ("Synthetic real estate and bonds", "03_risk_analysis", "step1_synthetic_generation", ()),
    ("Market data and EUR/USD", "03_risk_analysis", "step2_fx_sync", ()),
    ("Asset class files", "03_risk_analysis", "step3_data_consolidation", ()),
    ("Risk dashboard", "03_risk_analysis", "step5_generate_dashboard", ()),
]


def modified(path):
    """When a file was last written; None if it does not exist."""
    return datetime.fromtimestamp(path.stat().st_mtime) if path.exists() else None


def title(number):
    """'09 NSGA-II optimization'."""
    return f"{number} {NOTEBOOKS[number][0]}"


def last_result(number):
    """When the notebook last wrote its result (see NOTEBOOKS); None if it never has."""
    times = [path.stat().st_mtime for path in DATA_DIR.glob(NOTEBOOKS[number][1]) if path.is_file()]
    return datetime.fromtimestamp(max(times)) if times else None


def notebook_status(state=None):
    """{number: {'status', 'ran', 'reason', 'error', 'details'}} for the notebooks in NOTEBOOKS. The status is Up to
    date, Out of date (with the reason), Failed (the last run from the app failed after its last result; with the
    error and its details), Not run yet, or In this run (part of the active run `state`, see run_state)."""
    history = runner.read_json(runner.HISTORY_FILE) or {}
    in_run = [n for n in state["notebooks"] if n not in state["done"]] if state and state["active"] else []
    statuses = {}
    for number, (_, _, reads, _) in NOTEBOOKS.items():          # in order: the notebooks it reads come first
        ran, attempt = last_result(number), history.get(number)
        info = {"ran": ran, "reason": None, "error": None, "details": None}
        if number in in_run:
            info["status"] = "In this run"
        elif attempt and not attempt["ok"] and (ran is None or datetime.fromisoformat(attempt["finished"]) > ran):
            info.update(status="Failed", error=attempt["error"], details=attempt["details"])
        elif ran is None:
            info["status"] = "Not run yet"
        else:
            info["status"] = "Up to date"
            for earlier in reads:
                if statuses[earlier]["status"] != "Up to date":
                    reason = f"{title(earlier)} {_AS_REASON[statuses[earlier]['status']]}"
                elif statuses[earlier]["ran"] > ran:
                    reason = f"{title(earlier)} ran after it"
                else:
                    continue
                info.update(status="Out of date", reason=reason)
                break
            else:
                changed = [path for path in inputs_of(number) if path.exists() and modified(path) > ran]
                if changed:
                    info.update(status="Out of date", reason=f"{changed[0].name} changed after it ran")
        statuses[number] = info
    return statuses


def ancestors(number):
    """The notebooks whose results this notebook reads, directly or through other notebooks."""
    found = set()
    for earlier in NOTEBOOKS[number][2]:
        found |= {earlier} | ancestors(earlier)
    return found


def run_state():
    """The current or last run (data/notebook_runs/state.json) with 'active': True while its runner process runs;
    None if there has been no run. A run whose runner stopped without finishing is marked as ended."""
    state = runner.read_json(runner.STATE_FILE)
    if not state:
        return None
    state["active"] = state.get("finished") is None and _runner_alive(state)
    if state.get("finished") is None and not state["active"]:
        state.update(finished=datetime.now().isoformat(timespec="seconds"), failed=state.get("current"),
                     error=state.get("error") or "The run ended unexpectedly")
        runner.write_json(runner.STATE_FILE, {key: value for key, value in state.items() if key != "active"})
    return state


def _runner_alive(state):
    """True if the process that wrote the state is still running (the same process, not a new one with its id)."""
    try:
        import psutil
        return psutil.Process(state["pid"]).create_time() == state["pid_started"]
    except Exception:
        return False


def start_run(numbers, settings=None):
    """Starts the notebooks in a process of their own (src/app/runner.py) and waits until the runner has started;
    `settings` change lines of the notebooks for this run, e.g. {'UPDATE_ALL_ETFS': 'True'}. False if a run is
    already going on."""
    state = run_state()
    if state and state["active"]:
        return False
    command = [sys.executable, "-m", "src.app.runner", *numbers]
    for name, value in (settings or {}).items():
        command += ["--set", f"{name}={value}"]
    runner.RUNS_DIR.mkdir(parents=True, exist_ok=True)
    errors_file = runner.RUNS_DIR / "runner_errors.txt"
    with open(errors_file, "w", encoding="utf-8") as errors:
        process = subprocess.Popen(command, cwd=PROJECT_ROOT, stdout=subprocess.DEVNULL, stderr=errors)
    for _ in range(300):                     # the runner writes its state within a few seconds
        state = runner.read_json(runner.STATE_FILE)
        if state and state.get("pid") == process.pid:
            return True
        if process.poll() is not None:       # it stopped before it could start: keep its error for the app
            message = errors_file.read_text(encoding="utf-8", errors="replace").strip()
            now = datetime.now().isoformat(timespec="seconds")
            runner.write_json(runner.STATE_FILE, {
                "pid": process.pid, "pid_started": None, "started": now, "notebooks": list(numbers), "settings": {},
                "current": None, "current_started": None, "cell": 0, "cells": 0, "done": {}, "failed": numbers[0],
                "error": "The runner could not start: " + (message.splitlines()[-1] if message else "no message"),
                "finished": now})
            return True
        time.sleep(0.1)
    return True


def stop_run():
    """Stops the active run: the runner and the kernel of the notebook it runs."""
    state = run_state()
    if not (state and state["active"]):
        return
    import psutil
    try:
        process = psutil.Process(state["pid"])
        for child in process.children(recursive=True):
            child.kill()
        process.kill()
        process.wait(10)
    except psutil.Error:
        pass
    state = runner.read_json(runner.STATE_FILE) or state
    state.update(finished=datetime.now().isoformat(timespec="seconds"), failed=state.get("current"),
                 error="Stopped", current=None)
    runner.write_json(runner.STATE_FILE, {key: value for key, value in state.items() if key != "active"})


def etf_status():
    """Each ETF's holdings file date, last update and status (src/data/ETF_holdings_enriched.py). Raises if the
    ETF settings in the .env file are missing."""
    return importlib.import_module("src.02_portfolio_tracker").etf_status()


def inputs_of(number):
    """The files you add or edit that a notebook reads: your statements for notebook 01, portfolio_inputs() for 02
    and the files listed in NOTEBOOKS for the others."""
    if number == "01":
        corrections = isin_corrections()
        return [path for source in SOURCES for path in statements(source)] + ([corrections] if corrections else [])
    if number == "02":
        return portfolio_inputs()
    return NOTEBOOKS[number][3]


def statement_folder(source):
    """The folder of a statement source (SOURCES) as notebook 01 finds it; None if the .env file does not name it."""
    name = os.getenv(SOURCES[source][0])
    if not name:
        return None
    return (runner.NOTEBOOK_DIR if source == "A" else DATA_DIR) / name


def statements(source):
    """The statement files of a source that notebook 01 reads; none if its folder is not set or not found."""
    folder = statement_folder(source)
    if folder is None or not folder.is_dir():
        return []
    return sorted(path for pattern in SOURCES[source][1] for path in folder.glob(pattern) if path.is_file())


def isin_corrections():
    """The file of ISINs typed in from Source A scans, next to the Source A folder; None if that is not set."""
    folder = statement_folder("A")
    return folder.parent / "isin_corrections.csv" if folder else None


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
