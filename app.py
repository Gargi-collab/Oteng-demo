"""Excel Coach: the web app.

Run with:  streamlit run app.py

The menu on the left shows one page at a time. Each page is one `if page == ...` block below.
"""

from __future__ import annotations

import pandas as pd
import streamlit as st

from excel_coach import settings as ai_settings
from excel_coach.batch import export_feedback, export_results, grade_files, read_uploads, results_frame
from excel_coach.case_samples import SAMPLE_CASE, sample_case_zip
from excel_coach.cases import (
    FRAMEWORK_TASKS, Case, CaseTask, assignment_text, grade_everyone, suggest_tasks)
from excel_coach.grading.llm_common import GraderUnavailable
from excel_coach.modules import MODULES, build, new_seed
from excel_coach.modules.base import parse_code
from excel_coach.samples import demo_class_zip
from excel_coach.workbooks import csv_bundle, file_stub, starter_workbook

st.set_page_config(page_title="Excel Coach", layout="wide")
state = st.session_state

ANY, CREATE, GRADE, SETTINGS = (
    "Grade any assignment", "Create a practice assignment", "Grade a practice assignment", "AI settings")

# Streamlit forgets what was typed on a page once you leave it. Re-saving these keeps them.
for key in ("batch-code", "any-text"):
    if key in state:
        state[key] = state[key]

if "ai" not in state:
    state.ai = {}
ai = ai_settings.resolve(state.ai)
ai_ready = ai.provider != "offline" and bool(ai.api_key)


def is_local() -> bool:
    """True when the browser is on the same computer as the app, so saving a key to disk is safe."""
    host = (st.context.headers.get("Host") or "").split(":")[0].strip("[]").lower()
    return host in ("localhost", "127.0.0.1", "::1")


def grading_kwargs() -> dict:
    """How to grade right now: which provider, with which client and model."""
    if not ai_ready:
        return {"use_ai": False}
    return {"provider": ai.provider, "client": ai_settings.make_client(ai), "model": ai.model}


# ---------- menu ----------
with st.sidebar:
    st.title("Excel Coach")
    page = st.radio("Menu", [ANY, CREATE, GRADE, SETTINGS], key="page", label_visibility="collapsed")
    st.divider()
    if ai_ready:
        st.success("AI grader is on")
        st.caption(ai.label)
    else:
        st.warning("AI grader is off. Turn it on in **AI settings**.")
new_visit = state.get("last_page") != page
state.last_page = page


# ---------- shared pieces ----------
def show_assignment(assignment, key_prefix: str) -> None:
    st.markdown(assignment.prompt_markdown)
    stub = file_stub(assignment)
    c1, c2 = st.columns(2)
    c1.download_button("Download data workbook (.xlsx)", starter_workbook(assignment), f"{stub}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key=f"{key_prefix}-xlsx", width="stretch")
    c2.download_button("Download data as CSV files (.zip)", csv_bundle(assignment), f"{stub}-csv.zip",
                       mime="application/zip", key=f"{key_prefix}-csv", width="stretch")
    for name, df in assignment.tables.items():
        with st.expander(f"Preview: {name} ({len(df)} rows)"):
            st.dataframe(df, width="stretch", hide_index=True)


def show_results(rows, key_prefix: str, note: str = "") -> None:
    """The result screen for a whole class: three numbers, one short table, two downloads."""
    df = results_frame(rows)
    graded = df[df["Status"] == "Graded"]
    st.subheader("Results")
    if note:
        st.caption(note)
    m1, m2, m3 = st.columns(3)
    m1.metric("Graded", f"{len(graded)} of {len(df)}")
    m2.metric("Average", f"{graded['Percent'].mean():.0f}%" if len(graded) else "n/a")
    m3.metric("Need a person to check", int((df["Needs review"] == "yes").sum()))
    st.dataframe(df[["Student", "Score", "Out of", "Needs review", "Why"]], width="stretch", hide_index=True)
    d1, d2 = st.columns(2)
    d1.download_button("Download gradebook (.xlsx)", export_results(rows), "gradebook.xlsx", type="primary",
                       key=f"{key_prefix}-gradebook", width="stretch")
    d2.download_button("Download feedback for every student (.zip)", export_feedback(rows), "feedback.zip",
                       mime="application/zip", key=f"{key_prefix}-feedback", width="stretch")
    st.caption("These are suggested grades. Open a student to read the feedback before you use them.")
    for row in rows:
        report, check = row.result.report, row.result.validation
        label = f"{row.student}: {report.total:g}/{report.max_total}" if report else f"{row.student}: not graded"
        with st.expander(label):
            if report:
                if report.review_reason:
                    st.warning(f"Please check: {report.review_reason}")
                st.markdown(report.to_markdown())
            for note in check.errors + check.warnings:
                st.caption(note)


CANVAS_HELP = "In Canvas, open the assignment and choose **Download Submissions**. Drop that zip here as it is."


def as_files(uploads) -> list[tuple[str, bytes]]:
    return [(u.name, u.getvalue()) for u in uploads or []]


# ---------- grade any assignment ----------
def task_table(tasks: list[CaseTask]) -> pd.DataFrame:
    return pd.DataFrame({"What to look at": pd.Series([t.title for t in tasks], dtype="object"),
                         "Points": pd.Series([t.points for t in tasks], dtype="Int64"),
                         "What earns credit": pd.Series([t.looks_for for t in tasks], dtype="object")})


def set_tasks(tasks: list[CaseTask]) -> None:
    state.tasks = task_table(tasks)
    state.tasks_version = state.get("tasks_version", 0) + 1  # a new key makes the table redraw


if page == ANY:
    st.header("Grade any assignment")
    st.write("No answer key needed. The AI judges each student's own approach, so different methods and different "
             "answers can all earn full marks.")
    if not ai_ready:
        st.warning("This page needs the AI. Turn it on in **AI settings**.")
    if "tasks" not in state:
        set_tasks([])
    if new_visit and "tasks_now" in state:
        state.tasks = state.tasks_now

    st.subheader("1. The assignment")
    st.text_area("Paste the question students were given", key="any-text", height=140)
    question_files = st.file_uploader("Or upload it (Word or Excel). Add the data file too, if students got one.",
                                      type=["docx", "xlsx"], accept_multiple_files=True, key="any-question")
    with st.expander("Just trying it out? Use a made-up example"):
        e1, e2 = st.columns(2)
        e1.button("Fill in the example question", width="stretch",
                  on_click=lambda: state.update({"any-text": SAMPLE_CASE.instructions}))
        e2.download_button("Download example student work (.zip)", sample_case_zip(), "example-class.zip",
                           mime="application/zip", width="stretch")

    st.subheader("2. Student work")
    st.write(CANVAS_HELP)
    work_files = st.file_uploader("Canvas zip, or single Word and Excel files", type=["zip", "docx", "xlsx", "xlsm"],
                                  accept_multiple_files=True, key="any-work")

    st.subheader("3. What to look at (optional)")
    st.write("Leave this empty and the AI works it out from the assignment. It uses the same list for every student.")
    question, question_errors = assignment_text(state.get("any-text", ""), as_files(question_files))
    for problem in question_errors:
        st.error(problem)
    b1, b2, b3 = st.columns(3)
    suggest = b1.button("Let the AI suggest a list", width="stretch", disabled=not (ai_ready and question))
    b2.button("Use the course framework", width="stretch", on_click=set_tasks, args=(FRAMEWORK_TASKS,),
              help="Problem framing, analytical design, data strategy, insight synthesis.")
    b3.button("Clear", width="stretch", on_click=set_tasks, args=([],))
    edited = st.data_editor(state.tasks, num_rows="dynamic", width="stretch", hide_index=True,
                            key=f"tasks-{state.tasks_version}",
                            column_config={"Points": st.column_config.NumberColumn(min_value=1, max_value=100, step=1)})
    state.tasks_now = edited
    rows = [row for row in edited.to_dict("records")
            if pd.notna(row["What to look at"]) and str(row["What to look at"]).strip()]
    tasks = [CaseTask(str(row["What to look at"]).strip(), int(row["Points"]) if pd.notna(row["Points"]) else 0,
                      str(row["What earns credit"]) if pd.notna(row["What earns credit"]) else "") for row in rows]
    case = Case("", question, tasks)

    if suggest:
        try:
            with st.spinner("Reading the assignment..."):
                set_tasks(suggest_tasks(case, ai.provider, ai_settings.make_client(ai), ai.model))
            st.rerun()
        except GraderUnavailable as exc:
            st.error(str(exc))

    problems = case.problems()
    if work_files and problems:
        st.warning(" ".join(problems))
    if st.button("Grade everyone", type="primary", disabled=not (work_files and ai_ready) or bool(problems)):
        client = ai_settings.make_client(ai)
        bar = st.progress(0.0, text="Reading the assignment...")
        try:
            if not case.tasks:
                case.tasks = suggest_tasks(case, ai.provider, client, ai.model)
                set_tasks(case.tasks)
            state.any_rows = grade_everyone(case, as_files(work_files), ai.provider, client, ai.model,
                                            lambda i, n: bar.progress(i / n, text=f"Graded {i} of {n}"))
            state.any_graded_on = ", ".join(f"{t.title} ({t.points})" for t in case.tasks)
            st.rerun()  # so the table above shows the list that was used
        except (GraderUnavailable, ValueError, OSError) as exc:
            bar.empty()
            st.error(str(exc))
    if state.get("any_rows"):
        show_results(state.any_rows, "any", f"Every student was graded on: {state.any_graded_on}.")


# ---------- create ----------
elif page == CREATE:
    st.header("Create a practice assignment")
    st.write("Need a new question? The app writes an open-ended business problem and makes the data for it.")
    if "seed" not in state:
        state.seed = new_seed()
    col1, col2 = st.columns([3, 1], vertical_alignment="bottom")
    module_id = col1.selectbox("Course module", list(MODULES), format_func=lambda m: MODULES[m][0])
    if col2.button("New version", width="stretch", help="Makes a new problem with new data."):
        state.seed = new_seed()
    assignment = build(module_id, state.seed)
    code = assignment.code
    if state.get("created_code") != code:  # fill in the code on the other pages, once per new assignment
        state.created_code = state["batch-code"] = code
    st.info(f"Assignment code: **{code}**. Keep it. You need it to grade.")
    st.write("Post this one question and workbook on Canvas. Everyone in the class gets the same.")
    show_assignment(assignment, "create")

    with st.expander("Rubric and answer key (instructor only)"):
        st.table(pd.DataFrame([{"Criterion": c.title, "Points": c.points, "What earns credit": c.description}
                               for c in assignment.rubric]))
        st.markdown(f"**Answer key:** {assignment.reference_notes}")
    if module_id == "M2":
        with st.expander("Try it with a pretend class"):
            st.write("Six made-up students. Download this, then upload it on the **Grade a practice assignment** page.")
            st.download_button("Download pretend class (.zip)", demo_class_zip(assignment),
                               f"demo-class-{code.lower()}.zip", mime="application/zip", key="demo-zip")


# ---------- grade a practice assignment ----------
elif page == GRADE:
    st.header("Grade a practice assignment")
    st.write(f"Only for assignments made by this app. For anything else, use **{ANY}**.")
    batch_code = st.text_input("1. Assignment code", key="batch-code", placeholder="M2-48213")
    ups = st.file_uploader("2. Student work", type=["zip", "xlsx", "xlsm", "csv"], accept_multiple_files=True,
                           key="batch-files", help="The zip from Canvas, or single workbooks.")
    if st.button("3. Grade everyone", type="primary", disabled=not (batch_code and ups)):
        try:
            parse_code(batch_code)
            bar = st.progress(0.0, text="Grading...")
            state.batch_rows = grade_files(batch_code, read_uploads(as_files(ups)), **grading_kwargs(),
                                           progress=lambda i, n: bar.progress(i / n, text=f"Graded {i} of {n}"))
            bar.empty()
        except (ValueError, OSError) as exc:
            st.error(str(exc))
    if state.get("batch_rows"):
        show_results(state.batch_rows, "batch")


# ---------- AI settings ----------
elif page == SETTINGS:
    st.header("AI settings")
    st.write("You only need this page once, to turn the AI on or change which AI is used.")
    if state.get("api_flash"):
        st.success(state.pop("api_flash"))

    names = list(ai_settings.PROVIDERS)
    # With nothing set up yet, open on Groq so the key box is the first thing people see.
    chose_offline = state.ai.get("provider") == "offline"
    default = ai.provider if (ai.provider != "offline" or chose_offline) else "groq"
    choice = st.radio("AI provider", names, index=names.index(default), horizontal=True,
                      format_func=lambda p: ai_settings.PROVIDERS[p]["label"])
    info = ai_settings.PROVIDERS[choice]
    current = ai_settings.resolve({**state.ai, "provider": choice})

    if choice == "offline":
        st.info("Submissions will be graded by fixed rules only: numbers, formulas and errors are checked, "
                "but clarity and written answers get placeholder scores.")
        if st.button("Use offline grading", type="primary"):
            state.ai["provider"] = "offline"
            st.rerun()
    else:
        if current.api_key:
            st.caption(f"Current key: {ai_settings.mask(current.api_key)} (from {current.source}). "
                       "Leave the box empty to keep it.")
        else:
            st.caption(f"No key yet. Get one at {info['key_url']}")
        with st.form("api-form"):
            new_key = st.text_input("API key", type="password", placeholder="Paste your key here",
                                    help="Stored only for this browser session unless you tick 'Remember'.")
            model = st.text_input("Model", value=current.model or info["default_model"])
            local = is_local()
            remember = st.checkbox("Remember on this computer", value=local, disabled=not local,
                                   help="Saves the key in your home folder, readable only by you. "
                                        "Only available when the app runs on this same computer.")
            c1, c2 = st.columns(2)
            test = c1.form_submit_button("Test connection", width="stretch")
            save = c2.form_submit_button("Save and use", type="primary", width="stretch")

        candidate = ai_settings.AISettings(choice, new_key.strip() or current.api_key, model.strip(),
                                           "this session")
        if test or save:
            with st.spinner("Checking the key..."):
                ok, message = ai_settings.test_connection(candidate)
            (st.success if ok else st.error)(message)
            if save and ok:
                entry = state.ai.setdefault(choice, {})
                state.ai["provider"] = choice
                if new_key.strip():
                    entry["api_key"] = new_key.strip()
                entry["model"] = model.strip()
                if remember and local:
                    ai_settings.save(choice, new_key.strip() or current.api_key, model.strip())
                state.api_flash = f"Saved. The AI grader is on: {model.strip()}."
                st.rerun()
            elif save:
                st.warning("Not saved, because the connection test failed.")

    if ai_settings.load_saved():
        st.divider()
        if st.button("Forget the key saved on this computer"):
            ai_settings.forget()
            state.ai = {}
            st.rerun()
    st.caption("Keys are sent only to the provider you choose. They are never shown in full, written to the "
               "project folder, or committed to GitHub.")
