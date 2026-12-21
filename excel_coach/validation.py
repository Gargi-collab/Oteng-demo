"""Is this upload actually a usable Excel workbook?

Errors block grading. Warnings are passed along to the student and to the
grader, but the work still gets graded.
"""

from __future__ import annotations

import io
import zipfile
from dataclasses import dataclass, field
from pathlib import PurePath

from openpyxl import load_workbook

from .modules.base import Assignment

MAX_BYTES = 15 * 1024 * 1024
OLE_MAGIC = b"\xd0\xcf\x11\xe0"  # legacy .xls files and password-protected workbooks

EXTENSION_HELP = {
    ".csv": "CSV files can only hold plain values, not formulas, so we cannot see how you built "
            "your answer. Open it in Excel and use File > Save As > Excel Workbook (.xlsx).",
    ".xls": "This is the old Excel 97-2003 format. Use File > Save As > Excel Workbook (.xlsx).",
    ".numbers": "This is a Numbers file. In Numbers use File > Export To > Excel, and pick .xlsx.",
    ".ods": "This is an OpenDocument spreadsheet. Save it as Excel Workbook (.xlsx).",
    ".pdf": "A PDF is a picture of your work, not the workbook itself. Submit the .xlsx file.",
    ".docx": "This is a Word document. Submit the Excel workbook (.xlsx) instead.",
}


@dataclass
class ValidationResult:
    filename: str
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.errors


def workbook_texts(data: bytes) -> set[str]:
    """Every piece of text in a workbook, or an empty set if it cannot be read."""
    try:
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception:  # damaged or not Excel: validation explains why later
        return set()
    texts = {value.strip() for ws in wb.worksheets for row in ws.iter_rows(values_only=True)
             for value in row if isinstance(value, str)}
    wb.close()
    return texts


def validate_upload(filename: str, data: bytes, assignment: Assignment | None = None) -> ValidationResult:
    result = ValidationResult(filename=filename)
    ext = PurePath(filename).suffix.lower()

    if not data:
        result.errors.append("The file is empty.")
        return result
    if len(data) > MAX_BYTES:
        result.errors.append(f"The file is {len(data) / 1e6:.1f} MB. The limit is {MAX_BYTES // 1_000_000} MB.")
        return result
    if ext not in (".xlsx", ".xlsm"):
        result.errors.append(EXTENSION_HELP.get(ext, f"'{ext or 'no extension'}' is not an Excel workbook. "
                                                     "Please submit an .xlsx file."))
        return result
    if data[:4] == OLE_MAGIC:
        result.errors.append("This workbook is password protected or saved in the old .xls format "
                             "under a new name. Remove the password and save as .xlsx.")
        return result
    if not zipfile.is_zipfile(io.BytesIO(data)):
        result.errors.append("This file is named .xlsx but is not a real Excel workbook. It may have been "
                             "renamed from another format or damaged during upload.")
        return result
    try:
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=False)
    except Exception as exc:  # openpyxl raises a variety of errors for damaged files
        result.errors.append(f"Excel could not read this workbook ({type(exc).__name__}). Try re-saving it.")
        return result

    if ext == ".xlsm":
        result.warnings.append("Macro-enabled workbook. Macros are never run; only the cells are graded.")

    formulas = 0
    all_text: set[str] = set()
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for value in row:
                if isinstance(value, str):
                    if value.startswith("="):
                        formulas += 1
                    else:
                        all_text.add(value.strip())
    wb.close()

    if formulas == 0:
        result.warnings.append("No formulas were found. If you pasted values instead of building live "
                               "calculations, that will cost points. Pivot tables still count as live work.")

    if assignment and assignment.fingerprint_values:
        expected = set(assignment.fingerprint_values)
        overlap = len(expected & all_text) / len(expected)
        if overlap < 0.5:
            who = f" for '{assignment.student_key}'" if assignment.student_key else ""
            result.warnings.append(
                f"This workbook does not seem to contain the dataset issued{who} under assignment "
                f"{assignment.code} (only {overlap:.0%} of the expected IDs were found). "
                "Make sure you downloaded your own copy of the data."
            )
    return result
