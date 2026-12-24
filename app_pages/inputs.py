"""Inputs: what the next runs read. Your statements and notebook 01, which reads them; the ETF holdings; the files you
edit; the assets of the optimization; and the settings of src/config.py and the notebooks, shown but not changed."""
from datetime import datetime
from html import escape

import streamlit as st

from src.app import inputs, pipeline, runner, ui
from src.config import ETF_REMINDER_DAYS, PROJECT_ROOT
from src.data.ocr import scans_waiting


@st.cache_data(show_spinner=False)
def settings_overview(file_dates):
    """The settings overview, read again whenever src/config.py or a notebook changes (file_dates)."""
    return inputs.settings_overview()


def run_button(column, label, numbers, key, help_text, primary=False, disabled=False):
    """A button that runs these notebooks in the background; disabled while a run goes on."""
    if column.button(label, key=key, type="primary" if primary else "secondary", disabled=active or disabled,
                     help=help_text, **ui.FULL):
        pipeline.start_run(numbers)
        st.rerun()


def and_join(items):
    """'10', '10 and 11' or '03, 09 and 10'."""
    items = list(items)
    return items[0] if len(items) == 1 else f"{', '.join(items[:-1])} and {items[-1]}"


def plural(count, word):
    return f"{count} {word}{'' if count == 1 else 's'}"


def chip(text, tone, tip=""):
    return f'<span class="cc-chip {tone}" title="{escape(tip)}">{escape(text)}</span>'


def notebook_tags(places):
    """Tags for notebook numbers ('config': src/config.py), with the notebook's title as their tip."""
    return ui.tags([("config.py", "src/config.py") if place == "config" else
                    (place, pipeline.title(place) if place in pipeline.NOTEBOOKS else place) for place in places])


def notebook_problem(number):
    """What a notebook printed and its error if its last run from the app failed; True if it did."""
    run = inputs.last_run(number)
    if active or run is None or run["ok"]:
        return False
    st.markdown(f'<div class="cc-note">Notebook {number} stopped on its last run, '
                f'{ui.when(datetime.fromisoformat(run["finished"]))}. What it printed:</div>', unsafe_allow_html=True)
    if run["printed"]:
        st.code(ui.tail(run["printed"]), language="text")
    st.error(run["error"])
    if run["details"]:
        with st.expander("Error details"):
            st.code(ui.tail(run["details"]), language="text")
    return True


state = pipeline.run_state()
active = bool(state and state["active"])
statuses = pipeline.notebook_status(state)
sources = inputs.statement_sources()
waiting = scans_waiting()
files = inputs.edited_files()
settings, differ = settings_overview(tuple((str(path), path.stat().st_mtime) for path in
                                           [inputs.CONFIG_FILE, *runner.notebook_paths().values()] if path.exists()))
try:
    etf, etf_error = pipeline.etf_status(), None
except Exception as error:
    etf, etf_error = None, error

ui.hero("Notebook 01 and what the notebooks read", "Inputs",
        "Your statements, the ETF holdings and the files you edit, the assets of the optimization and the settings of "
        "every notebook: what the next runs will use.")

new = [source for source in sources if source["new"]]
broken = [source for source in sources if source["tone"] == "loss"]
if broken:
    statements_tile = ("Statements", "Check .env", f"Source {broken[0]['source']}: {broken[0]['status'].lower()}",
                       "loss")
elif statuses["01"]["status"] == "Failed":
    statements_tile = ("Statements", "Stopped", "notebook 01 found a problem: see below", "loss")
elif new:
    statements_tile = ("Statements", f"{sum(len(source['new']) for source in new)} new",
                       f"in source {and_join(source['source'] for source in new)}"
                       + (f"; {plural(len(waiting), 'scan')} to OCR" if waiting else ""), "warn")
elif waiting:
    statements_tile = ("Statements", f"{len(waiting)} to OCR", "new Source A scans", "warn")
else:
    statements_tile = ("Statements", "Up to date", "sources A to D", "")
if etf is None:
    etf_tile = ("ETF holdings", "–", "check the ETF entries in .env", "loss")
else:
    needs, old = int(etf["Needs update"].sum()), int(etf["Download new file"].sum())
    etf_tile = ("ETF holdings", f"{needs} to update" if needs else "Up to date",
                f"{plural(old, 'holdings file')} over {ETF_REMINDER_DAYS} days old" if old else plural(len(etf), "ETF"),
                "warn" if needs or old else "")
changed = [file for file in files if file["behind"]]
ui.kpi_grid([
    statements_tile, etf_tile,
    ("Files you edit", f"{len(changed)} changed" if changed else "Up to date",
     "since the notebooks that read them ran" if changed else plural(len(files), "file"), "warn" if changed else ""),
    ("Settings", f"{len(differ)} differ" if differ else "Consistent",
     plural(len(settings), "setting") + ("; see the Settings tab" if differ else ", the same wherever one repeats"),
     "warn" if differ else ""),
])

statements_tab, files_tab, settings_tab = st.tabs(["Statements and ETFs", "Files and assets", "Settings"])

with statements_tab:
    ui.section("Statements, read by notebook 01")
    rows = []
    for source in sources:
        folder, read = source["folder"], source["read"]
        where = folder.name if folder else f"set {pipeline.SOURCES[source['source']][0]} in .env"
        newest = max((pipeline.modified(path) for path in source["files"]), default=None)
        status = chip(source["status"], source["tone"], ", ".join(path.name for path in source["new"][:20]))
        if source["source"] == "A" and waiting:
            status += chip(f"{plural(len(waiting), 'scan')} wait for OCR", "warn",
                           "Notebook 01 can read them once they are searchable")
        written = f"{ui.when(read)} · {plural(source['rows'], 'row')}" if read else "not written yet"
        rows.append([
            f'<b>Source {source["source"]}</b><small title="{escape(str(folder or ""))}">{escape(where)}</small>',
            f'{plural(len(source["files"]), "file")}<small>{"newest " + ui.when(newest) if newest else "–"}</small>',
            f'{escape(source["output"].name)}<small>{written}</small>',
            f'<span class="cc-tags">{status}</span>',
        ])
    ui.grid_card("minmax(0, 1.3fr) minmax(0, 1.3fr) minmax(0, 1.9fr) minmax(0, 1.6fr)",
                 ["Source", "Statements", "Read into", "Status"], rows)
    if waiting:
        both_col, ocr_col, note_col = st.columns([2, 1.9, 3.7], vertical_alignment="center")
        run_button(both_col, "OCR and read statements", ["00", "01"], "ocr_and_read",
                   "Runs notebook 00, then notebook 01; 01 does not run if a scan fails", primary=True)
        run_button(ocr_col, "Make scans searchable", ["00"], "ocr_only",
                   "Runs notebook 00 in the background: OCR of the new Source A scans")
        note_col.caption(f"{plural(len(waiting), 'new scan')} in Source A: {', '.join(p.name for p in waiting[:5])}"
                         + (" and more" if len(waiting) > 5 else ""))
    read_col, rebuild_col, note_col = st.columns([1.4, 2, 4.2], vertical_alignment="center")
    run_button(read_col, "Read statements", ["01"], "read_statements",
               "Runs notebook 01 in the background: reads the statements of sources A to D into their files",
               primary=not waiting)
    run_button(rebuild_col, "Read and rebuild dashboard", ["01", "02"], "read_and_rebuild",
               "Runs notebook 01, then notebook 02 for the portfolio dashboard; 02 does not run if 01 stops")
    note_col.caption("Notebook 01 stops at a statement it cannot read or whose numbers do not add up: the files of "
                     "that source and of the sources after it stay as they were.")
    if waiting:
        notebook_problem("00")
    if statuses["01"]["status"] == "Failed":
        notebook_problem("01")
    elif run := inputs.last_run("01"):
        with st.expander(f"What notebook 01 printed on its last run from the app, "
                         f"{ui.when(datetime.fromisoformat(run['finished']))}"):
            st.code(ui.tail(run["printed"]) or "Nothing printed.", language="text")

    ui.section("ETF holdings, updated by notebook 02")
    if etf is None:
        st.warning(f"The ETF status could not be read; check the ETF entries in the .env file. "
                   f"({type(etf_error).__name__}: {etf_error})")
    else:
        ui.etf_card(etf)
        changed_col, all_col, note_col = st.columns([1.6, 1.3, 4.7], vertical_alignment="center")
        run_button(changed_col, f"Update {plural(needs, 'changed ETF')}" if needs else "No ETF to update", ["02"],
                   "update_changed", "Runs notebook 02 in the background: updates the ETFs with a new holdings file "
                   "or manual map, then rebuilds the portfolio dashboard", primary=True, disabled=not needs)
        ui.update_all_etfs(all_col, active)
        note_col.caption(f"Download a new holdings file from the ETF provider when one is older than "
                         f"{ETF_REMINDER_DAYS} days; the next run of notebook 02 then updates that ETF.")

with files_tab:
    ui.section("Files you edit")
    rows = []
    for file in files:
        path = file["path"]
        try:
            folder = path.resolve().parent.relative_to(PROJECT_ROOT.resolve()).as_posix()
        except ValueError:                   # outside the project, such as the Source A folder
            folder = path.parent.name
        if not path.exists():
            status = chip("Not found", "off", "Optional, or written by its notebook: see What it holds")
        elif file["behind"]:
            status = (chip("Changed", "warn", "Run these notebooks again so that they use it")
                      + f"<small>after {and_join(file['behind'])} ran</small>")
        else:
            status = chip("Up to date", "ok", "The notebooks that read it ran after its last change")
        rows.append([f'<b>{escape(path.name)}</b><small title="{escape(str(path))}">{escape(folder)}</small>',
                     escape(file["what"]), notebook_tags(file["readers"]) if file["readers"] else "–",
                     ui.moment_cell(file["changed"]), status])
    ui.grid_card("minmax(0, 1.5fr) minmax(0, 2.6fr) minmax(0, 1.2fr) minmax(0, 1.1fr) minmax(0, 1fr)",
                 ["File", "What it holds", "Read by", "Last changed", "Status"], rows)

    ui.section("Assets in the optimization")
    assets, saved = inputs.optimization_assets()
    if assets:
        ui.grid_card("minmax(0, 1fr) minmax(0, 6fr)", ["Class", "Assets (point at a ticker for its name)"],
                     [[f'<b>{escape(name)}</b><small>{plural(len(items), "asset")}</small>',
                       ui.tags((ticker, label or ticker) for ticker, label in items)]
                      for name, items in assets.items()])
        st.caption(f"{plural(sum(len(items) for items in assets.values()), 'asset')}, as notebook 07 saved them on "
                   f"{ui.when(saved)}: notebooks 08 to 11 work with these.")
    else:
        st.info("Notebook 07 has not saved the assets of the optimization yet (data/interim/optimizer_inputs.parquet).")
    table, day = inputs.left_out()
    if table is not None and len(table):
        ui.table_card(table, f"Positions left out ({len(table)})",
                      f"Positions that notebook 10 found on {day} but the pipeline does not model (not in the mapper, "
                      f"or too little history); the other weights are scaled up to fill their share.", "left-out")
    elif table is not None:
        st.caption(f"Notebook 10 left out none of your positions on {day}.")

with settings_tab:
    if differ:
        st.warning(f"Set differently in different places: {', '.join(differ)}. Notebooks that build on each other's "
                   f"results expect the same value, so change the one that is wrong.")
    places = sorted({place for row in settings for place in row["Where"]}, key=lambda place: (place != "config", place))
    choice = st.segmented_control("Show", ["all", *places], default="all", key="settings_place",
                                  format_func=lambda place: {"all": "All", "config": "config.py"}.get(place, place),
                                  label_visibility="collapsed", **ui.STRETCH) or "all"
    shown = settings if choice == "all" else [row for row in settings if choice in row["Where"]]
    ui.grid_card("minmax(0, 1.25fr) minmax(0, 1.9fr) minmax(0, 1.2fr) minmax(0, 2.7fr)",
                 ["Setting", "Value", "Set in", "Note"],
                 [[f'<b class="cc-mono">{escape(row["Setting"])}</b>'
                   + (f'<small>{chip("Differs", "warn")}</small>' if row["Setting"] in differ else ""),
                   f'<span class="cc-mono">{escape(row["Value"])}</span>', notebook_tags(row["Where"]),
                   f'<span class="cc-note">{escape(row["Note"])}</span>'] for row in shown])
    st.caption("As in src/config.py and the notebooks now: change them there, the app only shows them. The settings "
               "each run used are on the Optimization page, under Results: Inputs and settings of this run.")
