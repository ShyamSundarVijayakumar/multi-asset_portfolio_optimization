"""Optimization: the results of notebooks 04 to 11 by date, and notebooks 02 to 11 with their status to run them in
the background."""
from datetime import datetime
from html import escape

import streamlit as st

from src.app import pipeline, results, runner, ui

GROUPS = [("Dashboards: the optimization starts from their results", ["02", "03"]),
          ("Optimization", pipeline.OPTIMIZATION)]
RISK_LEVELS = ["today", "low", "medium", "high", "very high"]     # the names RISK_LEVEL takes in notebooks 09 and 10
OWN_NUMBER = "Your own number"
COLUMNS = [0.45, 4, 2.2, 3.4]       # tick, notebook, last result, status


def day_label(day, newest):
    return f"{datetime.strptime(day, '%Y-%m-%d'):%d %b %Y}" + (" (latest)" if day == newest else "")


def show_results(number, day, newest, head):
    """The saved results of a notebook on one day: what the run used, its charts and tables and its full output.
    head: where its title goes."""
    found = results.items(number, day)
    copy = results.executed_copy(number, day)
    folder = results.RESULTS[number][0]
    info = statuses[number]
    status = (ui.chip(info["status"], info["reason"] or info["error"]) if day == newest
              else '<span class="cc-chip off">Earlier run</span>')
    where = f"data/charts/{folder}/{day}" if folder and found else ""
    head.markdown(f'<div class="cc-out-head"><b>{escape(pipeline.title(number))}</b>{status}'
                  f'<span class="cc-path">{escape(where)}</span></div>', unsafe_allow_html=True)

    source = copy or paths.get(number)
    inputs = [item for item in found if item[3]]
    with st.expander("Inputs and settings of this run"):
        table = results.settings(source) if source else None
        if table is not None and len(table):
            ui.table_card(table, "Settings", "As the app ran it on this day." if copy else
                          "As in the notebook now: runs in Jupyter keep no copy, so this run may have used others.",
                          f"{number}-settings")
        for index, (path, title, note, _) in enumerate(inputs):
            ui.table_card(results.read_table(path), title, note, f"{number}-input-{index}")
        if not inputs and (table is None or not len(table)):
            st.caption("This notebook has no settings of its own and saved no inputs.")

    for index, (path, title, note, is_input) in enumerate(found):
        if is_input:
            continue
        if path.suffix == ".csv":
            ui.table_card(results.read_table(path), title, note, f"{number}-{index}")
        else:
            ui.chart_card(path, title, note, f"{number}-{index}")

    if others := results.other_tables(number, day):
        with st.expander(f"Other tables of this run ({len(others)})"):
            chosen = st.selectbox("Table", others, format_func=lambda path: path.name, key=f"other_{number}_{day}")
            ui.table_card(results.read_table(chosen), chosen.name, "", f"{number}-other")

    if copy:
        if st.toggle("Full notebook output, without code", value=not found, key=f"full_{number}_{day}"):
            ui.notebook_output(copy)
    elif not found:
        st.info("This notebook saves no charts or tables of its own: its full output is kept for each run started "
                "from the app (tab Run notebooks).")
    else:
        st.caption("The full notebook output is kept for runs started from the app.")


def run_settings(ticked):
    """The pickers for the risk level and the class bounds of notebooks 09 and 10 in the next run. Returns the
    settings that differ from the notebooks, as the runner takes them, and False if they cannot work."""
    both = [number for number in ("09", "10") if number in paths]
    concerned = [number for number in both if number in ticked]
    off = active or not concerned
    chosen = {}
    risk_col, own_col, text_col = st.columns([3, 1.6, 3.4], vertical_alignment="bottom")

    levels = sorted({str(results.setting_in(paths[number], "RISK_LEVEL")) for number in both})
    volatility = results.risk_levels()
    as_set = f"As in the notebooks ({', '.join(levels)})"
    options = {as_set: None, OWN_NUMBER: None}
    for level in RISK_LEVELS:
        options[f"{level} ({volatility[level]})" if level in volatility else level] = level
    choice = risk_col.selectbox("Risk level for this run (yearly volatility)", list(options), key="risk_level",
                                disabled=off, help="Notebooks 09 and 10 look for the best allocation at this risk. "
                                                   "Notebook 11 plans the switch to the result of notebook 10.")
    if choice == OWN_NUMBER:
        number = own_col.number_input("Volatility (% a year)", 1.0, 60.0, 10.0, 0.5, key="own_risk", disabled=off)
        chosen["RISK_LEVEL"] = repr(round(number / 100, 4))
    elif options[choice]:
        chosen["RISK_LEVEL"] = repr(options[choice])
    used = []                                            # the level of each one's last run from the app
    history = runner.read_json(runner.HISTORY_FILE) or {}
    for number in both:
        entry = history.get(number) or {}
        copy = runner.DATA_DIR / entry["copy"] if entry.get("ok") and entry.get("copy") else None
        if copy and copy.exists():
            level = results.setting_in(copy, "RISK_LEVEL") or "?"
            used.append(f"{number} {level if isinstance(level, str) else f'{100 * level:g}%'}")
    text_col.caption(("" if concerned else "Tick 09 or 10 to choose these. ")
                     + (f"Last runs from the app: {', '.join(used)}." if used else ""))

    problem = None
    own = results.setting_in(paths["09"], "CLASS_BOUNDS") if "09" in paths else None
    if own:
        shares, bounds = results.class_shares(), {}
        with st.expander("Class bounds for this run: lowest and highest share of the portfolio (%)"):
            for column, (name, pair) in zip(st.columns(len(own)), own.items()):
                today = f"today {shares[name]:.1f}%" if name in shares else ""
                column.markdown(f'<div class="cc-nb"><b>{escape(name)}</b><small>{today}</small></div>',
                                unsafe_allow_html=True)
                bounds[name] = tuple(
                    column.number_input(label, 0.0, 100.0, round(100 * share, 2), 0.5, disabled=off,
                                        key=f"bound_{label}_{name}")
                    for label, share in zip(("Lowest", "Highest"), pair))
            real_estate = shares.get("RealEstate", 0.0)
            st.caption((f"RealEstate stays fixed at its share today ({real_estate:.1f}%). " if real_estate else
                        "RealEstate stays fixed at its share today. ")
                       + "The notebooks' own values come back when you leave this page.")
        if any(abs(new - 100 * old) > 1e-6 for name in own for new, old in zip(bounds[name], own[name])):
            chosen["CLASS_BOUNDS"] = repr({name: tuple(round(share / 100, 4) for share in pair)
                                           for name, pair in bounds.items()})
            changed = [f"{name} {low:g} to {high:g}%" for name, (low, high) in bounds.items()
                       if any(abs(new - 100 * old) > 1e-6 for new, old in zip((low, high), own[name]))]
            st.info(f"Changed for this run: {', '.join(changed)}.")
            problem = results.bounds_problem(bounds, real_estate)
            if problem:
                st.error(problem)
    if not concerned:
        return {}, True
    if chosen and len(both) > len(concerned):
        st.warning("Tick both 09 and 10: they should use the same settings.")
    elif chosen and "11" not in ticked:
        st.warning("Tick 11 as well: its switching plan would still be for the old allocation.")
    return chosen, problem is None


ui.hero("Notebooks 02 to 11", "Optimization",
        "Notebooks 04 to 11 turn the results of 02 and 03 into a target allocation and a switching plan: see what "
        "each one found, on any date it ran, or tick notebooks to run them in the background.")

state = pipeline.run_state()
active = bool(state and state["active"])
statuses = pipeline.notebook_status(state)
paths = runner.notebook_paths()

results_tab, runs_tab = st.tabs(["Results", "Run notebooks"])
with results_tab:
    with_results = [number for number in results.SHORT if results.dates(number)]
    default = with_results[-1] if with_results else "11"
    if st.session_state.get("results_notebook") not in results.SHORT:     # none picked yet, nor set by a run
        st.session_state["results_notebook"] = default
    number = st.segmented_control("Notebook", list(results.SHORT), key="results_notebook",
                                  format_func=lambda n: f"{n} {results.SHORT[n]}", label_visibility="collapsed",
                                  **ui.STRETCH) or default
    days = results.dates(number)
    if days:
        head_col, date_col = st.columns([5, 1.6], vertical_alignment="center")
        day = date_col.selectbox("Date", days, key=f"results_date_{number}", label_visibility="collapsed",
                                 format_func=lambda day: day_label(day, days[0]))
        show_results(number, day, days[0], head_col)
    else:
        st.info(f"{pipeline.title(number)} has no saved results yet: run it in the tab Run notebooks.")

with runs_tab:
    ticked = []
    with st.container(key="cc-notebooks"):
        for group, numbers in GROUPS:
            heads = st.columns(COLUMNS)
            for column, text in zip(heads[1:], [group, "Last result", "Status"]):
                column.markdown(f'<div class="cc-nb-group">{escape(text)}</div>', unsafe_allow_html=True)
            for number in numbers:
                info, path = statuses[number], paths.get(number)
                key = f"tick_{number}"
                if key not in st.session_state:          # ticked at first: whatever is not up to date
                    st.session_state[key] = info["status"] in ("Out of date", "Failed", "Not run yet")
                tick_col, name_col, ran_col, status_col = st.columns(COLUMNS, vertical_alignment="center")
                if tick_col.checkbox(f"Run {number}", key=key, disabled=active or path is None,
                                     label_visibility="collapsed") and path is not None:
                    ticked.append(number)
                name_col.markdown(f'<div class="cc-nb"><b>{number}</b>{escape(pipeline.NOTEBOOKS[number][0])}<small>'
                                  f'{escape(path.name if path else "not found in the notebooks folder")}</small></div>',
                                  unsafe_allow_html=True)
                ran = info["ran"]
                ran_col.markdown(f'<div class="cc-nb-cell">{ui.when(ran) if ran else "–"}<small>'
                                 f'{ui.ago(ran) if ran else "no result yet"}</small></div>', unsafe_allow_html=True)
                note = info["reason"] or info["error"] or ""
                status_col.markdown(f'<div class="cc-nb-cell">{ui.chip(info["status"], note)}<small>{escape(note)}'
                                    f'</small></div>', unsafe_allow_html=True)
                if info["status"] == "Failed" and info["details"]:
                    with st.expander(f"Error in {pipeline.title(number)}"):
                        st.code(ui.tail(info["details"]), language="text")

    # a ticked notebook reads the results of earlier notebooks: warn about those that are not up to date and not ticked
    behind = sorted({earlier for number in ticked for earlier in pipeline.ancestors(number)
                     if earlier not in ticked and statuses[earlier]["status"] != "Up to date"})
    if behind:
        one = len(behind) == 1
        st.warning(f"{', '.join(pipeline.title(number) for number in behind)} {'is' if one else 'are'} not up to date "
                   f"and not ticked: the ticked notebooks that read {'its' if one else 'their'} results would use the "
                   f"old ones.")

    chosen, possible = run_settings(ticked)
    run_col, log_col, note_col = st.columns([1.6, 1.4, 5], vertical_alignment="center")
    label = ("A run is going on" if active else f"Run {len(ticked)} notebook{'' if len(ticked) == 1 else 's'}"
             if ticked else "Tick notebooks to run")
    if run_col.button(label, key="run_ticked", type="primary", disabled=active or not ticked or not possible,
                      **ui.FULL):
        pipeline.start_run(ticked, chosen)
        st.rerun()
    if runner.LOG_FILE.exists() and runner.LOG_FILE.stat().st_size:
        with log_col.popover("Last run log", **ui.POPOVER_FULL):
            st.code(ui.tail(runner.LOG_FILE.read_text(encoding="utf-8", errors="replace")), language="text")
    note_col.caption("Out of date: a notebook it reads from ran after it or is not up to date, or a file you edit "
                     "changed after it ran. A failed notebook stops the run; each run is saved with its outputs in "
                     "data/notebook_runs.")
