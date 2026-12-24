"""Runs notebooks one after another in a process of its own, the way Jupyter runs them (nbclient, the engine behind
nbconvert): a run goes on while you use the app, and the app and the notebooks show the same results.

The app's run buttons start it. From PowerShell, in the project folder:
    python -m src.app.runner 08 09 10 11        (or: python -m src.app.runner 08-11)
    python -m src.app.runner 02 --set UPDATE_ALL_ETFS=True

--set changes the line NAME = ... of the notebook for this run only. A notebook that fails stops the run, as the
notebooks after it would use its old results. Everything is written to data/notebook_runs:
    <date>/<notebook>.ipynb   each executed notebook with its outputs (<notebook>_failed.ipynb if it failed)
    <date>/Master_...html     a copy of the dashboard notebooks 02 and 03 built, for earlier dates in the app
    state.json                how far the current or last run got; the app reads it while the run goes on
    history.json              the last run of every notebook: when it finished, how long it took, the error if any
    run.log                   what the notebooks of the last run printed
"""
import ast
import json
import os
import re
import shutil
import sys
import time
import traceback
from datetime import datetime

from src.config import DATA_DIR, PROJECT_ROOT

NOTEBOOK_DIR = PROJECT_ROOT / "notebooks"
RUNS_DIR = DATA_DIR / "notebook_runs"
STATE_FILE = RUNS_DIR / "state.json"
HISTORY_FILE = RUNS_DIR / "history.json"
LOG_FILE = RUNS_DIR / "run.log"
_COLOURS = re.compile(r"\x1b\[[0-9;]*[A-Za-z]")       # colour codes in the kernel's error messages
# the dashboards of notebooks 02 and 03 under data/, kept with each run of them
DASHBOARDS = {"02": "charts/Master_Dashboard.html", "03": "charts/Master_Risk_Dashboard.html"}


def notebook_paths():
    """The numbered notebooks in the notebooks folder by number: {'02': .../02_portfolio_tracker.ipynb, ...}."""
    return {path.name[:2]: path for path in sorted(NOTEBOOK_DIR.glob("[0-9][0-9]_*.ipynb"))}


def read_json(path):
    """The content of a JSON file; None if there is no such file."""
    for _ in range(20):
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except FileNotFoundError:
            return None
        except (OSError, ValueError):       # being replaced at this moment
            time.sleep(0.05)
    return None


def write_json(path, data):
    """Writes a JSON file in one go, so that a reader never sees half of it."""
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(".tmp")
    temporary.write_text(json.dumps(data, indent=1), encoding="utf-8")
    for _ in range(40):                     # on Windows a file cannot be replaced while someone reads it
        try:
            temporary.replace(path)
            return
        except PermissionError:
            time.sleep(0.05)
    temporary.replace(path)


def duration(seconds):
    """'45 s', '3 min 05 s' or '1 h 02 min'."""
    seconds = int(seconds)
    if seconds < 60:
        return f"{seconds} s"
    if seconds < 3600:
        return f"{seconds // 60} min {seconds % 60:02d} s"
    return f"{seconds // 3600} h {seconds % 3600 // 60:02d} min"


def apply_settings(nb, settings):
    """Changes the line NAME = ... of the notebook's code cells to NAME = value for every setting, also when its value
    goes over several lines; returns the names that were found."""
    found = set()
    for cell in nb.cells:
        if cell.cell_type != "code":
            continue
        for name, value in settings.items():
            lines = cell.source.split("\n")
            for start, line in enumerate(lines):
                if re.match(rf"{re.escape(name)}\s*=(?!=)", line):
                    lines[start:_end_of_statement(lines, start)] = [f"{name} = {value}"]
                    cell.source = "\n".join(lines)
                    found.add(name)
                    break
    return found


def _end_of_statement(lines, start):
    """The number of the line after the statement that begins on line `start`."""
    for end in range(start + 1, len(lines) + 1):
        try:
            ast.parse("\n".join(lines[start:end]))
            return end
        except SyntaxError:
            continue
    return start + 1


def _now():
    return datetime.now().isoformat(timespec="seconds")


def _log(text):
    """Shows text in the console and adds it to the run log."""
    print(text, flush=True)
    with open(LOG_FILE, "a", encoding="utf-8") as log:
        log.write(text + "\n")


def _finish(state, failed=None, error=None):
    """Marks the run as ended (failed in notebook `failed` with `error`, if given); False if it failed."""
    state.update(current=None, failed=failed, error=error, finished=_now())
    write_json(STATE_FILE, state)
    _log(f"\nRun failed: {error}" if error else "\nRun finished")
    return error is None


def run(numbers, settings=None):
    """Runs the notebooks with these numbers in order; a failed notebook stops the run. True if every one ran."""
    import nbformat                          # imported here, so the app reads this module's paths quickly
    import psutil
    from nbclient import NotebookClient
    from nbclient.exceptions import CellExecutionError

    settings = settings or {}
    RUNS_DIR.mkdir(parents=True, exist_ok=True)
    LOG_FILE.write_text("", encoding="utf-8")
    me = psutil.Process()
    state = {"pid": me.pid, "pid_started": me.create_time(), "started": _now(), "notebooks": numbers,
             "settings": settings, "current": None, "current_started": None, "cell": 0, "cells": 0, "done": {},
             "failed": None, "error": None, "finished": None}
    write_json(STATE_FILE, state)
    paths = notebook_paths()
    if missing := [number for number in numbers if number not in paths]:
        return _finish(state, missing[0], f"No notebook numbered {', '.join(missing)} in {NOTEBOOK_DIR}")
    notebooks = {number: nbformat.read(paths[number], as_version=4) for number in numbers}
    if unknown := set(settings) - set().union(*(apply_settings(nb, settings) for nb in notebooks.values())):
        return _finish(state, numbers[0], f"No line {', '.join(sorted(unknown))} = ... in these notebooks")

    history = read_json(HISTORY_FILE) or {}
    for number, nb in notebooks.items():
        name = paths[number].stem
        state.update(current=number, current_started=_now(), cell=0,
                     cells=sum(cell.cell_type == "code" and bool(cell.source.strip()) for cell in nb.cells))
        write_json(STATE_FILE, state)
        _log(f"\n=== {name}: started at {datetime.now():%H:%M:%S} ===")

        def cell_done(cell, cell_index, execute_reply):
            state["cell"] += 1
            write_json(STATE_FILE, state)
            for output in cell.get("outputs", []):
                if output.get("output_type") == "stream":
                    _log(output["text"].rstrip("\n"))

        started = time.time()
        error = details = None
        try:
            NotebookClient(nb, timeout=None, resources={"metadata": {"path": str(NOTEBOOK_DIR)}},
                           on_cell_executed=cell_done).execute()
        except CellExecutionError as e:
            error, details = _COLOURS.sub("", f"{e.ename}: {e.evalue}"), _COLOURS.sub("", str(e))
        except Exception as e:              # for example, the kernel could not start or died
            error, details = f"{type(e).__name__}: {e}", traceback.format_exc()
        seconds = round(time.time() - started)
        folder = RUNS_DIR / f"{datetime.now():%Y-%m-%d}"
        folder.mkdir(exist_ok=True)
        copy = folder / f"{name}{'_failed' if error else ''}.ipynb"
        nbformat.write(nb, copy)
        history[number] = {"notebook": name, "finished": _now(), "seconds": seconds, "ok": error is None,
                           "error": error, "details": details[-8000:] if details else None,
                           "copy": copy.relative_to(DATA_DIR).as_posix()}
        write_json(HISTORY_FILE, history)
        if error:
            _log(details)
            return _finish(state, number, error)
        state["done"][number] = seconds
        if number in DASHBOARDS and (DATA_DIR / DASHBOARDS[number]).is_file():
            shutil.copy2(DATA_DIR / DASHBOARDS[number], folder)
        _log(f"=== {name}: done in {duration(seconds)} ===")
    return _finish(state)


def main(args=None):
    """Command line: notebook numbers (8, 08 or a range such as 08-11) and settings as --set NAME=VALUE."""
    args = sys.argv[1:] if args is None else args
    if sys.stdout is not None:
        sys.stdout.reconfigure(errors="replace")      # a console that cannot show every character printed
    numbers, settings = [], {}
    items = iter(args)
    for item in items:
        if item == "--set":
            name, _, value = next(items, "").partition("=")
            settings[name.strip()] = value.strip()
        elif "-" in item:
            first, last = item.split("-")
            numbers += [f"{number:02d}" for number in range(int(first), int(last) + 1)]
        else:
            numbers.append(f"{int(item):02d}")
    if not numbers:
        print(__doc__)
        return 2
    try:
        return 0 if run(sorted(set(numbers)), settings) else 1
    except BaseException as error:           # stopped with Ctrl+C, or the runner itself failed
        state = read_json(STATE_FILE) or {}
        if state.get("pid") == os.getpid() and state.get("finished") is None:
            _finish(state, state.get("current"),
                    "Stopped" if isinstance(error, KeyboardInterrupt) else f"{type(error).__name__}: {error}")
        raise


if __name__ == "__main__":
    sys.exit(main())
