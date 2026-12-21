"""Grade a whole class at once from a zip of submissions.

The zip can come from anywhere: a shared drive, an email folder, or Canvas
("Download Submissions"). The student is the start of the file name, up to the
first underscore (``asu1234_final.xlsx`` -> ``asu1234``).

Canvas puts the student's name there (``doejane_12345_67890_final.xlsx``).
"""

from __future__ import annotations

import io
import zipfile
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from pathlib import PurePosixPath
from typing import Callable

import pandas as pd

from .grading import SubmissionResult, active_provider, grade_submission
from .modules import from_code

MAX_FILES = 500
MAX_ENTRY_BYTES = 15 * 1024 * 1024


@dataclass
class BatchRow:
    student: str
    result: SubmissionResult


def student_from_filename(name: str) -> str:
    stem = PurePosixPath(name).stem
    return stem.split("_")[0].strip() or stem


def read_uploads(uploads: list[tuple[str, bytes]]) -> list[tuple[str, bytes]]:
    """Flatten what was dropped on the page: zips are opened, single files are kept as they are."""
    files = []
    for name, data in uploads:
        files += read_zip(data) if name.lower().endswith(".zip") else [(PurePosixPath(name).name, data)]
    return files


def read_zip(data: bytes) -> list[tuple[str, bytes]]:
    files = []
    if not zipfile.is_zipfile(io.BytesIO(data)):
        raise ValueError("That zip could not be opened. Download it from Canvas again.")
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        for info in zf.infolist():
            path = PurePosixPath(info.filename)
            if info.is_dir() or path.name.startswith((".", "~$")) or "__MACOSX" in path.parts:
                continue
            if len(files) >= MAX_FILES:
                raise ValueError(f"The zip has more than {MAX_FILES} files.")
            if info.file_size > MAX_ENTRY_BYTES:
                files.append((path.name, b""))  # validation will reject it with a clear message
                continue
            files.append((path.name, zf.read(info)))
    return files


def grade_zip(code: str, data: bytes, **options) -> list[BatchRow]:
    return grade_files(code, read_zip(data), **options)


def grade_files(code: str, files: list[tuple[str, bytes]], use_ai: bool | None = None, workers: int | None = None,
              progress: Callable[[int, int], None] | None = None, provider: str | None = None,
              client=None, model: str | None = None) -> list[BatchRow]:
    if workers is None:
        # Groq's free tier has tight per-minute limits, so grade one file at a time there.
        workers = 1 if use_ai is not False and (provider or active_provider()) == "groq" else 4
    assignment = from_code(code)

    def work(item: tuple[str, bytes]) -> BatchRow:
        name, content = item
        return BatchRow(student_from_filename(name), grade_submission(
            assignment, name, content, use_ai=use_ai, provider=provider, client=client, model=model))

    rows: list[BatchRow] = []
    with ThreadPoolExecutor(max_workers=max(1, workers)) as pool:
        for i, row in enumerate(pool.map(work, files), start=1):
            rows.append(row)
            if progress:
                progress(i, len(files))
    return sorted(rows, key=lambda r: r.student.lower())


def results_frame(rows: list[BatchRow]) -> pd.DataFrame:
    records = []
    for row in rows:
        res = row.result
        rep = res.report
        record = {
            "Student": row.student,
            "File": res.filename,
            "Status": "Graded" if rep else "Rejected",
            "Score": rep.total if rep else None,
            "Out of": rep.max_total if rep else None,
            "Percent": round(rep.percent, 1) if rep else None,
            "Needs review": ("yes" if rep.needs_review else "") if rep else "yes",
            "Why": rep.review_reason if rep else "File could not be graded",
            "Method": rep.method_detected if rep else "",
            "Feedback": rep.summary if rep else " ".join(res.validation.errors),
            "Warnings": " ".join(res.validation.warnings + (rep.notes if rep else [])),
            "Graded by": rep.grader if rep else "",
        }
        if rep:
            for c in rep.criteria:
                record[c.title] = c.points
        records.append(record)
    return pd.DataFrame(records)


def export_results(rows: list[BatchRow]) -> bytes:
    """Excel gradebook: one summary sheet plus a detailed feedback sheet."""
    df = results_frame(rows)
    detail = []
    for row in rows:
        rep = row.result.report
        if rep:
            for c in rep.criteria:
                detail.append({"Student": row.student, "Criterion": c.title, "Points": c.points,
                               "Max": c.max_points, "Comment": c.comment})
        else:
            detail.append({"Student": row.student, "Criterion": "Upload check", "Points": 0, "Max": None,
                           "Comment": " ".join(row.result.validation.errors)})
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Grades", index=False)
        pd.DataFrame(detail).to_excel(writer, sheet_name="Feedback", index=False)
    return buf.getvalue()


def export_feedback(rows: list[BatchRow]) -> bytes:
    """A zip of one Markdown feedback file per student, ready to send back."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for row in rows:
            res = row.result
            body = res.report.to_markdown() if res.report else (
                "**Your file could not be graded.**\n\n" + "\n".join(f"- {e}" for e in res.validation.errors))
            if res.validation.warnings:
                body += "\n\n**Notes about your upload**\n" + "\n".join(f"- {w}" for w in res.validation.warnings)
            zf.writestr(f"{row.student}_feedback.md", f"# Feedback for {row.student}\n\n{body}\n")
    return buf.getvalue()
