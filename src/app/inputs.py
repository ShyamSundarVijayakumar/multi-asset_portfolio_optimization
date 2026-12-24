"""What the notebooks read besides each other's results, for the Inputs page: your statements (notebook 01), the
files you edit, the assets of the optimization and the settings of src/config.py and the notebooks. The app shows
them; you change them in their files."""
import ast
import os
from collections import Counter

import nbformat
import pandas as pd

from src.app import pipeline, results, runner
from src.config import CONFIG_DIR, DATA_DIR, PROCESSED_DIR, PROJECT_ROOT

CONFIG_FILE = PROJECT_ROOT / "src" / "config.py"
OPTIMIZER_INPUTS = DATA_DIR / "interim" / "optimizer_inputs.parquet"      # notebook 07: the assets of 08 to 11
CLASS_ORDER = ["Stocks", "ETF", "Crypto", "Commodity", "Bond", "RealEstate"]
# the files you edit and what they hold (the Source A file of ISIN corrections follows, see edited_files)
EDITED = [
    (pipeline.MAPPER, "Ticker and asset class of each asset, found by ISIN, then by name: a position missing here is "
                      "left out of the risk dashboard and the optimization."),
    (PROCESSED_DIR / "portfolio_platform5_input.csv", "Assets you enter by hand, such as real estate and bonds with "
                                                      "their yearly return and volatility."),
    (pipeline.TAX_FILES[0], "Your tax settings. Notebook 10 writes a template to fill in on its first run."),
    (pipeline.TAX_FILES[1], "The tax category of each ticker. Notebook 10 writes a template to fill in on its first "
                            "run."),
    (CONFIG_DIR / "switch_overrides.csv", "Optional corrections for your tax year so far that the records cannot "
                                          "show. Notebook 11 writes it empty on its first run."),
]


def statement_sources():
    """One dict per statement source of notebook 01: 'source', its 'folder' (None if the .env file does not name
    it), its statement 'files', the 'output' file notebook 01 writes for it with its 'rows', the statements that are
    'new' (newer than that file) and a 'status' with its chip 'tone'."""
    found = []
    for source, (_, _, output_name) in pipeline.SOURCES.items():
        folder, files = pipeline.statement_folder(source), pipeline.statements(source)
        output = PROCESSED_DIR / output_name
        read = pipeline.modified(output)
        new = [path for path in files if read is None or pipeline.modified(path) > read]
        if folder is None:
            status, tone = "Not set in .env", "loss"
        elif not folder.is_dir():
            status, tone = "Folder not found", "loss"
        elif not files:
            status, tone = "No statements", "off"
        elif read is None:
            status, tone = "Not read yet", "warn"
        elif new:
            status, tone = f"{len(new)} new", "warn"
        else:
            status, tone = "Up to date", "ok"
        found.append({"source": source, "folder": folder, "files": files, "output": output, "read": read,
                      "rows": _rows(output) if read else None, "new": new, "status": status, "tone": tone})
    return found


def _rows(path):
    try:
        return len(pd.read_csv(path))
    except (pd.errors.EmptyDataError, pd.errors.ParserError, UnicodeDecodeError):
        return 0


def scans_waiting():
    """The scans that Start_OCR.bat has not turned into searchable PDFs yet: the PDFs and files without an extension
    in the folder named source_a_path in the .env file; none if it is not set."""
    name = os.getenv("source_a_path")
    folder = PROJECT_ROOT / name if name else None
    if folder is None or not folder.is_dir():
        return []
    return sorted(path for path in folder.iterdir() if path.is_file() and not path.name.startswith(".")
                  and path.suffix.lower() in (".pdf", ""))


def last_run(number):
    """The last run of a notebook from the app (data/notebook_runs/history.json) with 'printed': what its cells
    printed, and 'copy': its executed copy; None if it has not run from the app."""
    entry = (runner.read_json(runner.HISTORY_FILE) or {}).get(number)
    if not entry:
        return None
    copy = DATA_DIR / entry["copy"] if entry.get("copy") else None
    copy = copy if copy and copy.exists() else None
    printed = "".join(output.get("text", "") for cell in nbformat.read(copy, as_version=4).cells
                      for output in cell.get("outputs", []) if output.get("output_type") == "stream") if copy else ""
    return {**entry, "copy": copy, "printed": printed}


def edited_files():
    """The files you edit (EDITED, and Source A's ISIN corrections), each as a dict with 'path', 'what' it holds, the
    notebooks that read it ('readers'), when it last 'changed' and the readers whose last result is older than that
    change ('behind': they do not use it yet)."""
    files = list(EDITED)
    if corrections := pipeline.isin_corrections():
        files.append((corrections, "ISINs that OCR cannot read in a Source A scan, typed in from the scan (columns "
                                   "file,isin)."))
    reads = {number: set(pipeline.inputs_of(number)) for number in pipeline.NOTEBOOKS}
    rows = []
    for path, what in files:
        readers = [number for number, paths in reads.items() if path in paths]
        changed = pipeline.modified(path)
        behind = [number for number in readers
                  if changed and (ran := pipeline.last_result(number)) and changed > ran]
        rows.append({"path": path, "what": what, "readers": readers, "changed": changed, "behind": behind})
    return rows


def optimization_assets():
    """The assets the optimization works with, as notebook 07 last saved them: ({class: [(ticker, name)]}, when it
    saved them); ({}, None) before its first run. Names come from the ticker mapper."""
    if not OPTIMIZER_INPUTS.exists():
        return {}, None
    assets = pd.read_parquet(OPTIMIZER_INPUTS, columns=["Ticker", "Asset_Class"])
    names = ticker_names()
    by_class = {}
    for ticker, asset_class in zip(assets["Ticker"], assets["Asset_Class"]):
        by_class.setdefault(asset_class, []).append((ticker, names.get(ticker, "")))
    order = sorted(by_class, key=lambda name: (CLASS_ORDER.index(name) if name in CLASS_ORDER else len(CLASS_ORDER),
                                               name))
    return {name: by_class[name] for name in order}, pipeline.modified(OPTIMIZER_INPUTS)


def ticker_names():
    """{ticker: security name} from the ticker mapper; empty if it cannot be read."""
    try:
        mapper = pd.read_csv(pipeline.MAPPER, dtype=str)
    except (FileNotFoundError, pd.errors.EmptyDataError):
        return {}
    mapper.columns = mapper.columns.str.strip().str.lower()
    if not {"yfinance_tickters", "security name"} <= set(mapper.columns):
        return {}
    mapper = mapper.dropna(subset=["yfinance_tickters", "security name"])
    return dict(zip(mapper["yfinance_tickters"].str.strip(), mapper["security name"].str.strip()))


def left_out():
    """The positions that notebook 10 left out of the optimization on its last run that saved them, with their share
    of the portfolio value (current_left_out.csv): (table, day); (None, None) if no run saved them."""
    for day in results.dates("10"):
        path = results.CHARTS / results.RESULTS["10"][0] / day / "current_left_out.csv"
        if path.exists():
            return results.read_table(path), day
    return None, None


def settings_overview():
    """The settings of src/config.py and of the notebooks as they are now: one dict per setting and value, with
    'Setting', 'Value', 'Note' and 'Where' (the notebook numbers that set it so, 'config' for src/config.py), rows of
    the same setting together. Also returns the settings that have different values in different places."""
    rows = []
    for place, path in [("config", CONFIG_FILE), *runner.notebook_paths().items()]:
        if not path.exists():
            continue
        for setting in results.settings(path).to_dict("records"):
            value = ast.literal_eval(setting["Value"])
            row = next((row for row in rows if row["Setting"] == setting["Setting"] and row["value"] == value), None)
            if row is None:
                row = {**setting, "value": value, "Where": []}
                rows.append(row)
            if place not in row["Where"]:
                row["Where"].append(place)
            row["Note"] = row["Note"] or setting["Note"]
    first = {}
    for index, row in enumerate(rows):
        first.setdefault(row["Setting"], index)
    rows.sort(key=lambda row: first[row["Setting"]])
    counts = Counter(row["Setting"] for row in rows)
    return [{key: row[key] for key in ("Setting", "Value", "Note", "Where")} for row in rows], \
        sorted(name for name, count in counts.items() if count > 1)
