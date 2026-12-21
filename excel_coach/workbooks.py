"""Turning an assignment into files students can download."""

from __future__ import annotations

import io
import re
import zipfile

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .modules.base import Assignment

HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def _plain(markdown: str) -> list[str]:
    lines = []
    for line in markdown.strip().splitlines():
        line = re.sub(r"^#+\s*", "", line)
        line = line.replace("**", "")
        lines.append(line)
    return lines


def starter_workbook(assignment: Assignment) -> bytes:
    """An .xlsx with an Instructions sheet followed by one sheet per data table."""
    wb = Workbook()
    info = wb.active
    info.title = "Instructions"
    info["A1"] = assignment.title
    info["A1"].font = Font(bold=True, size=14)
    info["A2"] = f"Assignment code: {assignment.code}"
    if assignment.student_key:
        info["A3"] = f"This dataset was generated for student: {assignment.student_key}"
    row = 5
    for line in _plain(assignment.prompt_markdown):
        info.cell(row=row, column=1, value=line).alignment = Alignment(wrap_text=True, vertical="top")
        row += 1
    info.column_dimensions["A"].width = 110

    for name, df in assignment.tables.items():
        ws = wb.create_sheet(name)
        ws.append(list(df.columns))
        for record in df.itertuples(index=False):
            ws.append(list(record))
        for col_idx, col in enumerate(df.columns, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill, cell.font = HEADER_FILL, HEADER_FONT
            width = max(len(str(col)), *(len(str(v)) for v in df[col].head(50))) + 2
            ws.column_dimensions[get_column_letter(col_idx)].width = min(width, 32)
            if "date" in col.lower():
                for r in range(2, len(df) + 2):
                    ws.cell(row=r, column=col_idx).number_format = "yyyy-mm-dd"
        ws.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def csv_bundle(assignment: Assignment) -> bytes:
    """A zip of one CSV per table plus the instructions, for anyone who prefers raw data."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("INSTRUCTIONS.md", f"# {assignment.title}\n\nAssignment code: {assignment.code}\n\n"
                    + assignment.prompt_markdown)
        for name, df in assignment.tables.items():
            zf.writestr(f"{name}.csv", df.to_csv(index=False))
    return buf.getvalue()


def file_stub(assignment: Assignment) -> str:
    stub = assignment.code.lower()
    if assignment.student_key:
        stub += f"-{assignment.student_key}"
    return stub
