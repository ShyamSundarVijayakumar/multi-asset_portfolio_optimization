"""Optimization: notebooks 02 to 11 with their status. The ticked notebooks run in order, in the background."""
from html import escape

import streamlit as st

from src.app import pipeline, runner, ui

GROUPS = [("Dashboards: the optimization starts from their results", ["02", "03"]),
          ("Optimization", pipeline.OPTIMIZATION)]
COLUMNS = [0.45, 4, 2.2, 3.4]       # tick, notebook, last result, status

ui.hero("Notebooks 02 to 11", "Optimization",
        "Notebooks 04 to 11 turn the results of 02 and 03 into a target allocation and a switching plan. Tick the "
        "notebooks to run: they run in order in the background, so you can keep using the app.")

state = pipeline.run_state()
active = bool(state and state["active"])
statuses = pipeline.notebook_status(state)
paths = runner.notebook_paths()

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

run_col, log_col, note_col = st.columns([1.6, 1.4, 5], vertical_alignment="center")
label = ("A run is going on" if active else f"Run {len(ticked)} notebook{'' if len(ticked) == 1 else 's'}"
         if ticked else "Tick notebooks to run")
if run_col.button(label, key="run_ticked", type="primary", disabled=active or not ticked, **ui.FULL):
    pipeline.start_run(ticked)
    st.rerun()
if runner.LOG_FILE.exists() and runner.LOG_FILE.stat().st_size:
    with log_col.popover("Last run log", **ui.POPOVER_FULL):
        st.code(ui.tail(runner.LOG_FILE.read_text(encoding="utf-8", errors="replace")), language="text")
note_col.caption("Out of date: a notebook it reads from ran after it or is not up to date, or a file you edit "
                 "changed after it ran. A failed notebook stops the run; each run is saved with its outputs in "
                 "data/notebook_runs.")
