"""The notebook runner (with a real kernel, on three tiny notebooks) and the notebook statuses of the app."""
import os
import time

import nbformat
import pytest

import src.app.pipeline as pipeline
import src.app.runner as runner


@pytest.fixture
def runs(tmp_path, monkeypatch):
    """The runner working in a temporary folder: notebooks in tmp/notebooks, its files in tmp/notebook_runs."""
    monkeypatch.setattr(runner, "NOTEBOOK_DIR", tmp_path / "notebooks")
    monkeypatch.setattr(runner, "DATA_DIR", tmp_path)
    for name, value in [("RUNS_DIR", ""), ("STATE_FILE", "state.json"), ("HISTORY_FILE", "history.json"),
                        ("LOG_FILE", "run.log")]:
        monkeypatch.setattr(runner, name, tmp_path / "notebook_runs" / value)
    runner.NOTEBOOK_DIR.mkdir()
    for name, cells in [("01_first", ["FLAG = False", "print('first ran with', FLAG)", "assert FLAG is True"]),
                        ("02_second", ["print('second ran')", "raise ValueError('broken on purpose')"]),
                        ("03_third", ["print('third ran')"])]:
        nb = nbformat.v4.new_notebook(cells=[nbformat.v4.new_code_cell(code) for code in cells])
        nb.metadata["kernelspec"] = {"name": "python3", "display_name": "Python 3", "language": "python"}
        nbformat.write(nb, runner.NOTEBOOK_DIR / f"{name}.ipynb")
    return tmp_path


def test_run_stops_at_the_failed_notebook(runs):
    assert runner.run(["01", "02", "03"], {"FLAG": "True"}) is False
    state, history = runner.read_json(runner.STATE_FILE), runner.read_json(runner.HISTORY_FILE)
    assert (state["failed"], state["error"], list(state["done"])) == ("02", "ValueError: broken on purpose", ["01"])
    assert state["finished"] is not None and state["current"] is None
    assert history["01"]["ok"] and not history["02"]["ok"] and "03" not in history       # 03 never started
    assert "broken on purpose" in history["02"]["details"]
    copies = {path.name for path in (runs / "notebook_runs").glob("*/*.ipynb")}
    assert copies == {"01_first.ipynb", "02_second_failed.ipynb"}                         # executed, with outputs
    log = runner.LOG_FILE.read_text(encoding="utf-8")
    assert "first ran with True" in log and "second ran" in log and "third ran" not in log


def test_unknown_setting_runs_nothing(runs):
    assert runner.run(["01"], {"NOT_THERE": "1"}) is False
    assert "No line NOT_THERE" in runner.read_json(runner.STATE_FILE)["error"]
    assert runner.read_json(runner.HISTORY_FILE) is None


@pytest.fixture
def results(tmp_path, monkeypatch):
    """Every notebook's result in a temporary data folder, each one newer than the one before (all up to date)."""
    monkeypatch.setattr(pipeline, "DATA_DIR", tmp_path)
    monkeypatch.setattr(runner, "HISTORY_FILE", tmp_path / "history.json")
    monkeypatch.setattr(pipeline, "portfolio_inputs", lambda: [])
    monkeypatch.setattr(pipeline, "NOTEBOOKS", {number: (title, pattern, reads, []) for number, (title, pattern,
                                                reads, _) in pipeline.NOTEBOOKS.items()})   # no files you edit
    start = time.time() - 100 * 86400
    for step, number in enumerate(pipeline.NOTEBOOKS):
        write_result(tmp_path, number, start + step * 86400)
    return tmp_path


def write_result(data_dir, number, moment):
    path = data_dir / pipeline.NOTEBOOKS[number][1].replace("*", "2026-12-01")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("result")
    os.utime(path, (moment, moment))


def test_all_up_to_date(results):
    assert {info["status"] for info in pipeline.notebook_status().values()} == {"Up to date"}


def test_a_rerun_makes_the_later_notebooks_out_of_date(results):
    write_result(results, "05", time.time())
    status = pipeline.notebook_status()
    assert [status[n]["status"] for n in ["02", "03", "04", "05"]] == ["Up to date"] * 4
    assert status["06"]["reason"] == "05 EDA and feature QA ran after it"
    assert status["09"]["reason"] == "07 Walk-forward baseline model is out of date"     # through 07
    assert all(status[n]["status"] == "Out of date" for n in ["06", "07", "08", "09", "10", "11"])


def test_failed_until_a_newer_result(results):
    runner.write_json(runner.HISTORY_FILE, {"09": {"ok": False, "finished": "2099-01-01T00:00:00",
                                                   "error": "KeyError: 'x'", "details": "Traceback ..."}})
    status = pipeline.notebook_status()
    assert (status["09"]["status"], status["09"]["error"]) == ("Failed", "KeyError: 'x'")
    assert status["10"]["status"] == "Up to date"              # 10 does not read the results of 09
    runner.write_json(runner.HISTORY_FILE, {"09": {"ok": False, "finished": "2000-01-01T00:00:00",
                                                   "error": "KeyError: 'x'", "details": None}})
    assert pipeline.notebook_status()["09"]["status"] == "Up to date"    # it ran again since, e.g. in Jupyter


def test_not_run_yet_and_in_this_run(results):
    for path in (results / "charts" / "switching_plan").rglob("*"):
        if path.is_file():
            path.unlink()
    state = {"active": True, "notebooks": ["08", "09"], "done": {"08": 5}}
    status = pipeline.notebook_status(state)
    assert status["11"]["status"] == "Not run yet"
    assert (status["08"]["status"], status["09"]["status"]) == ("Up to date", "In this run")
    assert pipeline.ancestors("09") == {"02", "03", "04", "05", "06", "07", "08"}
