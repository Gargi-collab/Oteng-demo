"""Excel Coach: the web app.

Run with:  streamlit run app.py
"""

from __future__ import annotations

import pandas as pd
import streamlit as st

from excel_coach.batch import export_feedback, export_results, grade_zip, results_frame
from excel_coach import settings as ai_settings
from excel_coach.grading import grade_submission
from excel_coach.modules import MODULES, build, from_code, new_seed
from excel_coach.modules.base import parse_code
from excel_coach.samples import demo_class_zip
from excel_coach.workbooks import csv_bundle, file_stub, starter_workbook

st.set_page_config(page_title="Excel Coach", layout="wide")

# ---------- AI settings (see the "API settings" tab) ----------
if "ai" not in st.session_state:
    st.session_state.ai = {}
ai = ai_settings.resolve(st.session_state.ai)


def is_local() -> bool:
    """True when the browser is on the same computer as the app, so saving a key to disk is safe."""
    host = (st.context.headers.get("Host") or "").split(":")[0].strip("[]").lower()
    return host in ("localhost", "127.0.0.1", "::1")


# ---------- sidebar ----------
with st.sidebar:
    st.title("Excel Coach")
    st.caption("Open-ended Excel assignments, graded on results rather than one method.")
    ai_ready = ai.provider != "offline" and bool(ai.api_key)
    if ai_ready:
        st.success(f"AI grader on: {ai.label}")
    else:
        st.warning("AI grader off. Add a free Groq key in the **API settings** tab to turn it on. "
                   "Until then, the offline rule-based grader is used.")
    use_ai = st.toggle("Use AI grader", value=ai_ready, disabled=not ai_ready)
    st.divider()
    st.markdown(
        "**How it works**\n\n"
        "1. Instructor creates an assignment and shares its code.\n"
        "2. Students download their data, build the answer however they like, and upload the .xlsx.\n"
        "3. The grader checks the numbers, sees whether the work is live, and writes feedback.\n"
        "4. Instructors can grade a whole class from one zip."
    )


def grading_kwargs() -> dict:
    """How to grade right now: which provider, with which client and model."""
    if not (use_ai and ai_ready):
        return {"use_ai": False}
    return {"provider": ai.provider, "client": ai_settings.make_client(ai), "model": ai.model}


tab_create, tab_submit, tab_batch, tab_api = st.tabs(
    ["Create assignment", "Student submission", "Grade a class (zip)", "API settings"])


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


# ---------- instructor: create ----------
with tab_create:
    st.header("Create an assignment")
    col1, col2, col3 = st.columns([2, 1, 1.4])
    module_id = col1.selectbox("Course module", list(MODULES), format_func=lambda m: MODULES[m][0])
    if "seed" not in st.session_state:
        st.session_state.seed = new_seed()
    if col2.button("New random version", width="stretch"):
        st.session_state.seed = new_seed()
    personalized = col3.toggle("Different data per student", value=True,
                               help="Every student gets their own numbers, so answers cannot be copied.")
    assignment = build(module_id, st.session_state.seed)
    code = assignment.code + ("-P" if personalized else "")
    st.info(f"Assignment code to share with students: **{code}**")
    if personalized:
        st.caption("Students enter this code and their student ID to get their own dataset. "
                   "Below is the base version, for your reference.")
    show_assignment(assignment, "create")

    with st.expander("Instructor view: rubric and reference answers"):
        st.table(pd.DataFrame([{"Criterion": c.title, "Points": c.points, "What earns credit": c.description}
                               for c in assignment.rubric]))
        st.markdown(f"**Reference notes (base version):** {assignment.reference_notes}")

    with st.expander("Try it with a demo class"):
        st.write("Download a zip of six fake submissions for this code (five workbooks built with "
                 "different methods and mistakes, plus one CSV that should be rejected). Then grade it "
                 "in the 'Grade a class' tab.")
        builder = (lambda s: from_code(code, s)) if personalized else None
        st.download_button("Download demo class zip", demo_class_zip(assignment, builder) if module_id == "M2"
                           else b"", f"demo-class-{code.lower()}.zip", mime="application/zip",
                           disabled=module_id != "M2", key="demo-zip")
        if module_id != "M2":
            st.caption("The demo class is available for Module 2.")


# ---------- student: submit ----------
with tab_submit:
    st.header("Submit your work")
    c1, c2 = st.columns(2)
    code_in = c1.text_input("Assignment code", placeholder="M2-48213-P")
    student_in = c2.text_input("Student ID", placeholder="asu1234")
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
        if upload is not None and st.button("Check and grade my work", type="primary"):
            with st.spinner("Reading your workbook..."):
                result = grade_submission(student_assignment, upload.name, upload.getvalue(), **grading_kwargs())
            if not result.validation.ok:
                st.error("Your file could not be graded yet:")
                for err in result.validation.errors:
                    st.markdown(f"- {err}")
            else:
                for warn in result.validation.warnings:
                    st.warning(warn)
                report = result.report
                for note in report.notes:
                    st.caption(note)
                st.markdown(report.to_markdown())


# ---------- instructor: batch ----------
with tab_batch:
    st.header("Grade a whole class")
    st.write("Upload a zip of submissions. Each file's name should start with the student ID followed by "
             "an underscore, for example `asu1234_final.xlsx`. Folders inside the zip are fine.")
    batch_code = st.text_input("Assignment code", key="batch-code", placeholder="M2-48213-P")
    zip_up = st.file_uploader("Zip of submissions", type=["zip"], key="batch-zip")
    if batch_code and zip_up is not None and st.button("Grade all", type="primary"):
        try:
            parse_code(batch_code)
            bar = st.progress(0.0, text="Grading...")
            rows = grade_zip(batch_code, zip_up.getvalue(), **grading_kwargs(),
                             progress=lambda i, n: bar.progress(i / n, text=f"Graded {i} of {n}"))
            st.session_state.batch_rows = rows
            bar.empty()
        except (ValueError, OSError) as exc:
            st.error(str(exc))

    rows = st.session_state.get("batch_rows")
    if rows:
        df = results_frame(rows)
        graded = df[df["Status"] == "Graded"]
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Submissions", len(df))
        m2.metric("Graded", len(graded))
        m3.metric("Average", f"{graded['Percent'].mean():.0f}%" if len(graded) else "n/a")
        m4.metric("Need a human look", int((df["Needs review"] == "yes").sum()))
        st.dataframe(df, width="stretch", hide_index=True)
        d1, d2 = st.columns(2)
        d1.download_button("Download gradebook (.xlsx)", export_results(rows), "gradebook.xlsx",
                           width="stretch")
        d2.download_button("Download feedback for every student (.zip)", export_feedback(rows),
                           "feedback.zip", mime="application/zip", width="stretch")
        for row in rows:
            res = row.result
            label = (f"{row.student}: {res.report.total:g}/{res.report.max_total}" if res.report
                     else f"{row.student}: rejected")
            with st.expander(label):
                if res.report:
                    st.markdown(res.report.to_markdown())
                    if res.report.review_reason:
                        st.caption(f"Review flag: {res.report.review_reason}")
                else:
                    for err in res.validation.errors:
                        st.markdown(f"- {err}")


# ---------- API settings ----------
with tab_api:
    st.header("API settings")
    st.write("Choose which AI grades submissions and paste its API key here. No Terminal commands needed.")
    if st.session_state.get("api_flash"):
        st.success(st.session_state.pop("api_flash"))

    names = list(ai_settings.PROVIDERS)
    # With nothing set up yet, open on Groq so the key box is the first thing people see.
    chose_offline = st.session_state.ai.get("provider") == "offline"
    default = ai.provider if (ai.provider != "offline" or chose_offline) else "groq"
    choice = st.radio("AI provider", names, index=names.index(default), horizontal=True,
                      format_func=lambda p: ai_settings.PROVIDERS[p]["label"])
    info = ai_settings.PROVIDERS[choice]
    current = ai_settings.resolve({**st.session_state.ai, "provider": choice})

    if choice == "offline":
        st.info("Submissions will be graded by fixed rules only: numbers, formulas and errors are checked, "
                "but clarity and written answers get placeholder scores.")
        if st.button("Use offline grading", type="primary"):
            st.session_state.ai["provider"] = "offline"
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
                entry = st.session_state.ai.setdefault(choice, {})
                st.session_state.ai["provider"] = choice
                if new_key.strip():
                    entry["api_key"] = new_key.strip()
                entry["model"] = model.strip()
                if remember and local:
                    ai_settings.save(choice, new_key.strip() or current.api_key, model.strip())
                st.session_state.api_flash = f"Saved. The AI grader is on: {model.strip()}."
                st.rerun()
            elif save:
                st.warning("Not saved, because the connection test failed.")

    if ai_settings.load_saved():
        st.divider()
        if st.button("Forget the key saved on this computer"):
            ai_settings.forget()
            st.session_state.ai = {}
            st.rerun()
    st.caption("Keys are sent only to the provider you choose. They are never shown in full, written to the "
               "project folder, or committed to GitHub.")
