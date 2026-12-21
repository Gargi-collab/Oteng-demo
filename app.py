"""Excel Coach: the web app.

Run with:  streamlit run app.py

The menu on the left shows one page at a time. Each page is one `if page == ...` block below.
"""

from __future__ import annotations

import pandas as pd
import streamlit as st

from excel_coach import settings as ai_settings
from excel_coach.batch import export_feedback, export_results, grade_zip, results_frame
from excel_coach.case_samples import SAMPLE_CASE, sample_case_zip
from excel_coach.cases import STARTER_TASKS, Case, CaseTask, grade_case_zip
from excel_coach.grading import grade_submission
from excel_coach.modules import MODULES, build, from_code, new_seed
from excel_coach.modules.base import parse_code
from excel_coach.samples import demo_class_zip
from excel_coach.workbooks import csv_bundle, file_stub, starter_workbook

st.set_page_config(page_title="Excel Coach", layout="wide")
state = st.session_state

CREATE, GRADE, CASE, STUDENT, SETTINGS = (
    "Create an assignment", "Grade a class", "Grade a case", "Student view", "AI settings")

# Streamlit forgets what was typed on a page once you leave it. Re-saving these keeps them.
for key in ("batch-code", "student-code", "student-id", "case-title", "case-text", "case-framework"):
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
    page = st.radio("Menu", [CREATE, GRADE, CASE, STUDENT, SETTINGS], key="page", label_visibility="collapsed")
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


def show_results(rows, key_prefix: str) -> None:
    """The result screen for a whole class: three numbers, one short table, two downloads."""
    df = results_frame(rows)
    graded = df[df["Status"] == "Graded"]
    st.subheader("Results")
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
    st.caption("Open a student to read their feedback.")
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


CANVAS_HELP = "In Canvas, open the assignment and choose **Download Submissions**. Upload that zip here as it is."


# ---------- create ----------
if page == CREATE:
    st.header("Create an assignment")
    st.write("The app writes an open-ended business problem and makes the data for it.")
    if "seed" not in state:
        state.seed = new_seed()
    col1, col2 = st.columns([3, 1], vertical_alignment="bottom")
    module_id = col1.selectbox("Course module", list(MODULES), format_func=lambda m: MODULES[m][0])
    if col2.button("New version", width="stretch", help="Makes a new problem with new data."):
        state.seed = new_seed()
    personalized = st.toggle("Give every student different data", value=False,
                             help="Off: post one workbook on Canvas for everyone. On: each student opens Student view "
                                  "and enters the code and their ID to download their own data.")
    assignment = build(module_id, state.seed)
    code = assignment.code + ("-P" if personalized else "")
    if state.get("created_code") != code:  # fill in the code on the other pages, once per new assignment
        state.created_code = state["batch-code"] = state["student-code"] = code
    st.info(f"Assignment code: **{code}**. Keep it. You need it to grade.")
    if personalized:
        st.caption("Below is one example version. Each student's numbers will differ.")
    show_assignment(assignment, "create")

    with st.expander("Rubric and answer key (instructor only)"):
        st.table(pd.DataFrame([{"Criterion": c.title, "Points": c.points, "What earns credit": c.description}
                               for c in assignment.rubric]))
        st.markdown(f"**Answer key{' (example version)' if personalized else ''}:** {assignment.reference_notes}")
    if module_id == "M2":
        with st.expander("Try it with a pretend class"):
            st.write("Six made-up students. Download this, then upload it on the **Grade a class** page.")
            builder = (lambda s: from_code(code, s)) if personalized else None
            st.download_button("Download pretend class (.zip)", demo_class_zip(assignment, builder),
                               f"demo-class-{code.lower()}.zip", mime="application/zip", key="demo-zip")


# ---------- grade a class ----------
elif page == GRADE:
    st.header("Grade a class")
    st.write(CANVAS_HELP)
    batch_code = st.text_input("1. Assignment code", key="batch-code", placeholder="M2-48213")
    zip_up = st.file_uploader("2. Zip of student workbooks", type=["zip"], key="batch-zip")
    if st.button("3. Grade everyone", type="primary", disabled=not (batch_code and zip_up)):
        try:
            parse_code(batch_code)
            bar = st.progress(0.0, text="Grading...")
            state.batch_rows = grade_zip(batch_code, zip_up.getvalue(), **grading_kwargs(),
                                         progress=lambda i, n: bar.progress(i / n, text=f"Graded {i} of {n}"))
            bar.empty()
        except (ValueError, OSError) as exc:
            st.error(str(exc))
    if state.get("batch_rows"):
        show_results(state.batch_rows, "batch")


# ---------- grade a case ----------
elif page == CASE:
    st.header("Grade a case")
    st.write("For written cases in Word, Excel, or both. You set the tasks and points, and the AI grades against them.")

    def fill_sample() -> None:
        state["case-title"], state["case-text"] = SAMPLE_CASE.title, SAMPLE_CASE.instructions
        state["case-framework"] = SAMPLE_CASE.framework

    if "case_tasks" not in state:
        state.case_tasks = pd.DataFrame([{"Task": t.title, "Points": t.points, "What earns credit": t.looks_for}
                                         for t in STARTER_TASKS])
    if new_visit and "case_tasks_now" in state:
        state.case_tasks = state.case_tasks_now

    st.subheader("1. The case")
    b1, b2 = st.columns(2)
    b1.button("Fill in a made-up sample case", on_click=fill_sample, width="stretch")
    b2.download_button("Download sample student work (.zip)", sample_case_zip(), "sample-case-class.zip",
                       mime="application/zip", width="stretch")
    st.text_input("Case name", key="case-title", placeholder="Case 1")
    st.text_area("Instructions students were given", key="case-text", height=160)
    with st.expander("Course framework (optional)"):
        st.text_area("Paste the parts of the framework the AI should follow", key="case-framework", height=160)

    st.subheader("2. Tasks and points")
    st.caption("Starter wording. Click any cell to change it so it matches your rubric.")
    edited = st.data_editor(state.case_tasks, num_rows="dynamic", width="stretch", hide_index=True, key="case-editor",
                            column_config={"Points": st.column_config.NumberColumn(min_value=1, max_value=100, step=1)})
    state.case_tasks_now = edited
    tasks = [CaseTask(str(r["Task"]).strip(), int(r["Points"]),
                      "" if pd.isna(r["What earns credit"]) else str(r["What earns credit"]))
             for _, r in edited.iterrows()
             if pd.notna(r["Task"]) and str(r["Task"]).strip() and pd.notna(r["Points"])]
    case = Case(state.get("case-title", ""), state.get("case-text", ""), tasks, state.get("case-framework", ""))

    st.subheader("3. Student work")
    st.write(CANVAS_HELP)
    case_zip = st.file_uploader("Zip of Word and Excel files", type=["zip"], key="case-zip")
    if not ai_ready:
        st.info("Cases need the AI grader, because there is no answer key to check against. "
                "Turn it on in **AI settings**.")
    problems = case.problems()
    if case_zip and problems:
        st.warning(" ".join(problems))
    if st.button("Grade everyone", type="primary", disabled=not (case_zip and ai_ready) or bool(problems)):
        try:
            bar = st.progress(0.0, text="Grading...")
            state.case_rows = grade_case_zip(case, case_zip.getvalue(), ai.provider, ai_settings.make_client(ai),
                                             ai.model, lambda i, n: bar.progress(i / n, text=f"Graded {i} of {n}"))
            bar.empty()
        except (ValueError, OSError) as exc:
            st.error(str(exc))
    if state.get("case_rows"):
        show_results(state.case_rows, "case")


# ---------- student view ----------
elif page == STUDENT:
    st.header("Student view")
    st.write("Get the data for an assignment, or check one finished workbook.")
    c1, c2 = st.columns(2)
    code_in = c1.text_input("Assignment code", key="student-code", placeholder="M2-48213")
    student_in = c2.text_input("Student ID", key="student-id", placeholder="asu1234",
                               help="Only needed when the code ends in -P.")
    student_assignment = None
    if code_in:
        try:
            _, _, needs_id = parse_code(code_in)
            if needs_id and not student_in:
                st.info("This assignment gives every student their own data. Enter your student ID.")
            else:
                student_assignment = from_code(code_in, student_in or None)
        except ValueError as exc:
            st.error(str(exc))

    if student_assignment:
        with st.expander("Your assignment and data", expanded=True):
            show_assignment(student_assignment, "student")
        upload = st.file_uploader("Upload your finished workbook", type=None,
                                  help="Excel workbook (.xlsx). Other formats will be explained and rejected.")
        if upload is not None and st.button("Check my work", type="primary"):
            with st.spinner("Reading your workbook..."):
                result = grade_submission(student_assignment, upload.name, upload.getvalue(), **grading_kwargs())
            if not result.validation.ok:
                st.error("Your file could not be graded yet:")
                for err in result.validation.errors:
                    st.markdown(f"- {err}")
            else:
                for warn in result.validation.warnings:
                    st.warning(warn)
                for note in result.report.notes:
                    st.caption(note)
                st.markdown(result.report.to_markdown())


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
