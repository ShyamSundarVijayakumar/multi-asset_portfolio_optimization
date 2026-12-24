"""Reading the saved results of notebooks: their dates, key files, other tables, settings and executed copies, and
the dashboard copy the runner keeps (a real kernel runs a tiny notebook 02)."""
from datetime import date

import nbformat
import pandas as pd
import pytest

import src.app.results as results
import src.app.runner as runner


@pytest.fixture
def saved(tmp_path, monkeypatch):
    """Notebook 09's results of two days, the second one with an extra table, and an executed copy of 10."""
    monkeypatch.setattr(results, "CHARTS", tmp_path / "charts")
    monkeypatch.setattr(runner, "RUNS_DIR", tmp_path / "notebook_runs")
    for day, files in [("2026-12-18", ["pareto_front.png", "class_allocation.csv"]),
                       ("2026-12-20", ["class_allocation.csv", "input_summary.csv", "extra_table.csv"])]:
        folder = tmp_path / "charts" / "nsga2_optimization" / day
        folder.mkdir(parents=True)
        for name in files:
            (folder / name).write_text(",Value\nStocks,40\nETF,60\n")
    copies = tmp_path / "notebook_runs" / "2026-12-21"
    copies.mkdir(parents=True)
    for name in ["10_walk_forward_backtest_failed.ipynb", "10_walk_forward_backtest.ipynb"]:
        nbformat.write(nbformat.v4.new_notebook(), copies / name)
    return tmp_path


def test_dates_items_and_other_tables(saved):
    assert results.dates("09") == ["2026-12-20", "2026-12-18"]
    assert results.dates("10") == ["2026-12-21"]                       # a run from the app, without charts
    assert results.dates("04") == []
    found = results.items("09", "2026-12-20")
    assert [(path.name, is_input) for path, _, _, is_input in found] == [("input_summary.csv", True),
                                                                         ("class_allocation.csv", False)]
    assert [path.name for path in results.other_tables("09", "2026-12-20")] == ["extra_table.csv"]
    assert results.executed_copy("10", "2026-12-21").name == "10_walk_forward_backtest.ipynb"   # not the failed one


def test_read_table_uses_the_saved_row_labels(saved):
    table = results.read_table(saved / "charts" / "nsga2_optimization" / "2026-12-20" / "class_allocation.csv")
    assert list(table.index) == ["Stocks", "ETF"] and list(table.columns) == ["Value"]


def test_settings_and_outputs(tmp_path):
    nb = nbformat.v4.new_notebook(cells=[
        nbformat.v4.new_code_cell("%load_ext autoreload\nMAX_WEIGHT = 0.10   # cap per asset\n"
                                  "CHART_DIR = chart_dir(DATA_DIR, 'x')\nANNUAL_COLS = ['a', 'b']\n"
                                  "CLASS_BOUNDS = {'Stocks': (0.2, 0.6),   # lowest and highest\n"
                                  "                'ETF': (0.2, 0.6)}      # share of the portfolio\n"
                                  "RISK_LEVEL = 'medium'   # 'low', 'medium'\n"
                                  "                        # or a volatility such as 0.10\n"
                                  "# NSGA-II\nPOP_SIZE, N_GEN = 200, 1000\nHORIZON = REBALANCE_EVERY = 20   # days"),
        nbformat.v4.new_markdown_cell("## Step 01"),
        nbformat.v4.new_code_cell("print('hi')", outputs=[
            nbformat.v4.new_output("stream", name="stdout", text="hi\n"),
            nbformat.v4.new_output("error", ename="KeyError", evalue="'x'", traceback=["\x1b[31mKeyError\x1b[0m"])]),
    ])
    path = tmp_path / "09_test.ipynb"
    nbformat.write(nb, path)
    table = results.settings(path)
    assert list(table["Setting"]) == ["MAX_WEIGHT", "CLASS_BOUNDS", "RISK_LEVEL", "POP_SIZE", "N_GEN", "HORIZON",
                                      "REBALANCE_EVERY"]           # no computed value, no list of columns
    rows = table.set_index("Setting")
    assert (rows.loc["MAX_WEIGHT", "Value"], rows.loc["MAX_WEIGHT", "Note"]) == ("0.10", "cap per asset")
    assert rows.loc["CLASS_BOUNDS", "Value"] == "{'Stocks': (0.2, 0.6), 'ETF': (0.2, 0.6)}"      # on one line
    assert rows.loc["CLASS_BOUNDS", "Note"] == "lowest and highest share of the portfolio"
    assert rows.loc["RISK_LEVEL", "Note"] == "'low', 'medium' or a volatility such as 0.10"
    assert (rows.loc["N_GEN", "Value"], rows.loc["N_GEN", "Note"]) == ("1000", "NSGA-II")     # the comment above
    assert (rows.loc["REBALANCE_EVERY", "Value"], rows.loc["REBALANCE_EVERY", "Note"]) == ("20", "days")
    assert results.outputs(path) == [("markdown", "## Step 01"), ("text", "hi\n"),
                                     ("error", ("KeyError", "'x'", "KeyError"))]


def test_runner_keeps_the_dashboard_with_the_run(tmp_path, monkeypatch):
    monkeypatch.setattr(runner, "NOTEBOOK_DIR", tmp_path / "notebooks")
    monkeypatch.setattr(runner, "DATA_DIR", tmp_path)
    for name, value in [("RUNS_DIR", ""), ("STATE_FILE", "state.json"), ("HISTORY_FILE", "history.json"),
                        ("LOG_FILE", "run.log")]:
        monkeypatch.setattr(runner, name, tmp_path / "notebook_runs" / value)
    runner.NOTEBOOK_DIR.mkdir()
    dashboard = tmp_path / "charts" / "Master_Dashboard.html"
    code = (f"from pathlib import Path\npath = Path({str(dashboard)!r})\n"
            f"path.parent.mkdir(parents=True, exist_ok=True)\npath.write_text('<html>dashboard</html>')")
    nb = nbformat.v4.new_notebook(cells=[nbformat.v4.new_code_cell(code)])
    nb.metadata["kernelspec"] = {"name": "python3", "display_name": "Python 3", "language": "python"}
    nbformat.write(nb, runner.NOTEBOOK_DIR / "02_portfolio_tracker.ipynb")
    assert runner.run(["02"]) is True
    copy = tmp_path / "notebook_runs" / date.today().isoformat() / "Master_Dashboard.html"
    assert copy.read_text() == "<html>dashboard</html>"
    assert pd.Timestamp(copy.stat().st_mtime, unit="s") == pd.Timestamp(dashboard.stat().st_mtime, unit="s")


def test_settings_of_one_run(tmp_path):
    nb = nbformat.v4.new_notebook(cells=[nbformat.v4.new_code_cell(
        'CLASS_BOUNDS = {"Stocks": (0.20, 0.60), "ETF": (0.20, 0.60),   # lowest and highest share\n'
        '                "Bond": (0.05, 0.30)}                        # of the whole portfolio\n'
        'RISK_LEVEL = "medium"      # "low", "medium"\n                          # or a yearly volatility\nLAST = 1')])
    path = tmp_path / "09_test.ipynb"
    bounds = {"Stocks": (0.1, 0.5), "ETF": (0.2, 0.6), "Bond": (0.05, 0.4)}
    assert runner.apply_settings(nb, {"RISK_LEVEL": "0.12", "CLASS_BOUNDS": repr(bounds)}) == {
        "RISK_LEVEL", "CLASS_BOUNDS"}
    nbformat.write(nb, path)
    assert results.setting_in(path, "CLASS_BOUNDS") == bounds       # its two lines were replaced together
    assert (results.setting_in(path, "RISK_LEVEL"), results.setting_in(path, "LAST")) == (0.12, 1)
    assert results.setting_in(path, "OTHER") is None


def test_risk_levels_and_class_shares(tmp_path, monkeypatch):
    monkeypatch.setattr(results, "CHARTS", tmp_path / "charts")
    monkeypatch.setattr(runner, "RUNS_DIR", tmp_path / "notebook_runs")
    assert set(results.risk_levels()) == {"low", "medium", "high", "very high"} and results.class_shares() == {}
    folder = tmp_path / "charts" / "nsga2_optimization" / "2026-12-20"
    folder.mkdir(parents=True)
    pd.DataFrame({"Your_Portfolio": ["", "today 13.4%"]}, index=["low", "medium"]).to_csv(folder / "risk_levels.csv")
    pd.DataFrame({"Today_%": [40.0, 10.0]}, index=["Stocks", "RealEstate"]).to_csv(folder / "input_summary.csv")
    assert results.risk_levels()["today"] == "13.4%"
    assert results.class_shares() == {"Stocks": 40.0, "RealEstate": 10.0}


def test_bounds_problem():
    assert results.bounds_problem({"Stocks": (20, 60), "Bond": (5, 30)}, 10) is None
    assert "above the highest" in results.bounds_problem({"Stocks": (70, 60), "Bond": (5, 30)}, 10)
    assert "add up to 95%" in results.bounds_problem({"Stocks": (60, 70), "Bond": (35, 50)}, 10)
    assert "add up to 80%" in results.bounds_problem({"Stocks": (20, 50), "Bond": (5, 30)}, 10)
