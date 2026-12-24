"""What the Inputs page shows: the statement sources of notebook 01 and their status, the scans that wait for OCR,
the files you edit with the notebooks that read them, the assets of the optimization, the positions left out and the
settings of src/config.py and the notebooks."""
import os
import time

import nbformat
import pandas as pd
import pytest

import src.app.inputs as inputs
import src.app.pipeline as pipeline
import src.app.results as results
import src.app.runner as runner
from src.data.ocr import scans_waiting


def write(path, text="x", days=0):
    """A file written `days` ago."""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text)
    moment = time.time() - days * 86400
    os.utime(path, (moment, moment))
    return path


@pytest.fixture
def project(tmp_path, monkeypatch):
    """Sources A to C as the .env file names them (D is not set): A with a new searchable PDF and two scans waiting
    for OCR, B with a new contract note and two archived ones, C read never; notebook 01 read A and B a day ago."""
    data = tmp_path / "data"
    for module, name, value in [(pipeline, "DATA_DIR", data), (pipeline, "PROCESSED_DIR", data / "processed"),
                                (inputs, "PROCESSED_DIR", data / "processed"),
                                (runner, "NOTEBOOK_DIR", tmp_path / "nb"),
                                (runner, "HISTORY_FILE", tmp_path / "history.json")]:
        monkeypatch.setattr(module, name, value)
    monkeypatch.setenv("platform_1", str(tmp_path / "scans" / "searchable"))
    monkeypatch.setenv("platform_2", "raw/B")
    monkeypatch.setenv("platform_3", "raw/C")
    monkeypatch.delenv("platform_4", raising=False)
    monkeypatch.setenv("source_a_path", str(tmp_path / "scans"))
    for name, days in [("OCR_a.pdf", 30), ("OCR_b.pdf", 20), ("OCR_new.pdf", 0)]:
        write(tmp_path / "scans" / "searchable" / name, days=days)
    for name in ["scan_1.pdf", "scan_2", "isin_corrections.csv", ".hidden"]:
        write(tmp_path / "scans" / name, days=2)
    write(data / "raw" / "B" / "new-note.pdf")
    for name in ["old-note-1.pdf", "old-note-2.pdf"]:
        write(data / "raw" / "B" / "original_files_archive" / name, days=40)
    write(data / "raw" / "C" / "2025.csv", days=50)
    write(data / "processed" / "portfolio_platform1_input.csv", "date,type\n2026-01-02,Buy\n2026-02-03,Sell\n", days=1)
    write(data / "processed" / "portfolio_platform2_input.csv", "date,type\n2026-01-05,Buy\n", days=1)
    return tmp_path


def test_statement_sources(project):
    sources = {source["source"]: source for source in inputs.statement_sources()}
    assert [(s, sources[s]["status"], sources[s]["tone"]) for s in "ABCD"] == [
        ("A", "1 new", "warn"), ("B", "1 new", "warn"), ("C", "Not read yet", "warn"), ("D", "Not set in .env", "loss")]
    assert [path.name for path in sources["A"]["new"]] == ["OCR_new.pdf"] and sources["A"]["rows"] == 2
    assert [path.name for path in sources["B"]["files"]] == ["new-note.pdf", "old-note-1.pdf", "old-note-2.pdf"]
    assert sources["B"]["folder"] == project / "data" / "raw" / "B"          # as notebook 01 finds it: under data/
    assert [path.name for path in scans_waiting()] == ["scan_1.pdf", "scan_2"]


def test_new_statements_make_notebook_01_out_of_date(project):
    corrections = project / "scans" / "isin_corrections.csv"
    assert pipeline.isin_corrections() == corrections and pipeline.inputs_of("01")[-1] == corrections
    status = pipeline.notebook_status()["01"]
    assert (status["status"], status["reason"]) == ("Out of date", "OCR_new.pdf changed after it ran")


def test_edited_files_and_the_notebooks_behind(project, monkeypatch):
    mapper, tax = write(project / "config" / "mapper.csv", days=3), write(project / "config" / "tax.csv", days=10)
    monkeypatch.setattr(inputs, "EDITED", [(mapper, "tickers"), (tax, "taxes")])
    monkeypatch.setattr(pipeline, "NOTEBOOKS", {
        "01": pipeline.NOTEBOOKS["01"], "09": ("NSGA-II", "interim/w.parquet", [], [mapper]),
        "10": ("Backtest", "interim/f.parquet", [], [mapper, tax])})
    write(project / "data" / "interim" / "w.parquet", days=2)               # 09 ran after the mapper changed
    write(project / "data" / "interim" / "f.parquet", days=5)               # 10 ran before
    found = {row["path"].name: row for row in inputs.edited_files()}
    assert list(found) == ["mapper.csv", "tax.csv", "isin_corrections.csv"]
    assert (found["mapper.csv"]["readers"], found["mapper.csv"]["behind"]) == (["09", "10"], ["10"])
    assert (found["tax.csv"]["readers"], found["tax.csv"]["behind"]) == (["10"], [])
    assert found["isin_corrections.csv"]["readers"] == ["01"]


def test_assets_of_the_optimization_and_positions_left_out(tmp_path, monkeypatch):
    monkeypatch.setattr(inputs, "OPTIMIZER_INPUTS", tmp_path / "optimizer_inputs.parquet")
    monkeypatch.setattr(pipeline, "MAPPER", tmp_path / "mapper.csv")
    monkeypatch.setattr(results, "CHARTS", tmp_path / "charts")
    monkeypatch.setattr(runner, "RUNS_DIR", tmp_path / "notebook_runs")
    pd.DataFrame({"Date": "2026-12-20", "Ticker": ["BBB", "AAA", "BOND", "ZZZ"],
                  "Asset_Class": ["ETF", "Stocks", "Bond", "Other"]}).to_parquet(inputs.OPTIMIZER_INPUTS)
    pd.DataFrame({"ISIN": ["XX1", "XX2"], " Security Name": ["Alpha Corp", "Beta ETF"],
                  "yfinance_tickters": ["AAA", "BBB"], "asset_class": ["Equity (Stock)", "ETF"]}).to_csv(
        pipeline.MAPPER, index=False)
    assets, saved = inputs.optimization_assets()
    assert list(assets) == ["Stocks", "ETF", "Bond", "Other"] and saved is not None      # the usual class order
    assert (assets["Stocks"], assets["Bond"]) == ([("AAA", "Alpha Corp")], [("BOND", "")])

    folder = tmp_path / "charts" / "walk_forward_backtest"
    (folder / "2026-12-22").mkdir(parents=True)                             # a later run that saved no list
    write(folder / "2026-12-20" / "current_left_out.csv", "Security Name,Share\nGamma bar,0.012\n")
    table, day = inputs.left_out()
    assert day == "2026-12-20" and table.to_dict("records") == [{"Security Name": "Gamma bar", "Share": 0.012}]


def test_settings_overview_merges_settings_and_finds_differences(tmp_path, monkeypatch):
    config = write(tmp_path / "config.py", "from pathlib import Path\n\n# interest on cash, % a year\n"
                                           "CASH_RATE = 3.5\nDATA = Path('data')\n")
    monkeypatch.setattr(inputs, "CONFIG_FILE", config)
    monkeypatch.setattr(runner, "NOTEBOOK_DIR", tmp_path / "notebooks")
    runner.NOTEBOOK_DIR.mkdir()
    for name, code in [("09_optimization", 'RISK_LEVEL = "medium"   # how much risk\nHORIZON = 20'),
                       ("10_backtest", 'RISK_LEVEL = "high"\nHORIZON = REBALANCE = 20\n'
                                       'FEE, SPREAD = 0.99, 0.001  # costs')]:
        nbformat.write(nbformat.v4.new_notebook(cells=[nbformat.v4.new_code_cell(code)]),
                       runner.NOTEBOOK_DIR / f"{name}.ipynb")
    rows, differ = inputs.settings_overview()
    assert differ == ["RISK_LEVEL"]
    assert [(row["Setting"], row["Value"], row["Where"]) for row in rows] == [
        ("CASH_RATE", "3.5", ["config"]), ("RISK_LEVEL", '"medium"', ["09"]), ("RISK_LEVEL", '"high"', ["10"]),
        ("HORIZON", "20", ["09", "10"]), ("REBALANCE", "20", ["10"]), ("FEE", "0.99", ["10"]),
        ("SPREAD", "0.001", ["10"])]
    assert [row["Note"] for row in rows[:3]] == ["interest on cash, % a year", "how much risk", ""]
