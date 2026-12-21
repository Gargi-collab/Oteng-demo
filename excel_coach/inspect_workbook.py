"""Read a student's workbook and boil it down to evidence a grader can use.

We open the file twice: once to read formulas, once to read the values Excel
saved alongside them. If the file has formulas but no saved values (for
example it was produced by a script, not Excel), we ask LibreOffice to
recalculate it, when LibreOffice is installed.
"""

from __future__ import annotations

import io
import re
import shutil
import subprocess
import tempfile
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

FUNC_RE = re.compile(r"(?<![A-Z0-9_.$])((?:_XLFN\.|_XLWS\.)?[A-Z][A-Z0-9.]*)\(")
ROW_RE = re.compile(r"(\$?[A-Z]{1,3})\$?\d+")
ERROR_VALUES = {"#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"}
MAX_CELLS_PER_SHEET = 60_000


@dataclass
class NumericCell:
    sheet: str
    coord: str
    value: float
    live: bool  # produced by a formula or a pivot table, not typed in


@dataclass
class SheetSummary:
    name: str
    rows: int
    cols: int
    formulas: int
    has_pivot: bool
    charts: int


@dataclass
class WorkbookEvidence:
    sheets: list[SheetSummary]
    function_counts: Counter
    formula_patterns: dict[str, Counter]
    numeric_cells: list[NumericCell]
    text_values: set[str]
    error_cells: list[tuple[str, str, str]]
    formulas_total: int
    formulas_missing_values: int
    recalculated: bool
    has_power_query: bool
    preview: str
    notes: list[str] = field(default_factory=list)

    @property
    def functions_used(self) -> list[str]:
        return [name for name, _ in self.function_counts.most_common()]


def _clean_function(name: str) -> str:
    return name.replace("_XLFN.", "").replace("_XLWS.", "")


def _pattern(formula: str) -> str:
    """Collapse row numbers so =C2*D2 and =C3*D3 count as the same idea."""
    return ROW_RE.sub(lambda m: m.group(1) + "#", formula)


def libreoffice_available() -> bool:
    return shutil.which("soffice") is not None


def recalculate_with_libreoffice(data: bytes, timeout: int = 120) -> bytes | None:
    if not libreoffice_available():
        return None
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "in.xlsx"
        out = Path(tmp) / "out"
        src.write_bytes(data)
        try:
            subprocess.run(
                ["soffice", f"-env:UserInstallation=file://{tmp}/profile", "--headless", "--calc",
                 "--convert-to", "xlsx", "--outdir", str(out), str(src)],
                check=True, capture_output=True, timeout=timeout,
            )
        except (subprocess.SubprocessError, OSError):
            return None
        result = out / "in.xlsx"
        return result.read_bytes() if result.exists() else None


def _fmt(value) -> str:
    if isinstance(value, float):
        return f"{value:,.4f}".rstrip("0").rstrip(".")
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    return str(value)


def inspect_workbook(data: bytes, original_tables: dict[str, list[str]] | None = None,
                     allow_recalc: bool = True) -> WorkbookEvidence:
    """Extract evidence from an .xlsx file.

    ``original_tables`` maps sheet names we handed out to their column headers. The
    preview shows those sheets more briefly, focusing on columns the student added.
    """
    original_tables = original_tables or {}
    formulas_wb = load_workbook(io.BytesIO(data), data_only=False)
    values_wb = load_workbook(io.BytesIO(data), data_only=True)

    names = zipfile.ZipFile(io.BytesIO(data)).namelist()
    has_power_query = any(n.startswith("xl/queryTables/") or n == "xl/connections.xml" for n in names)

    # Do formulas have saved values? If not, try a recalculation pass.
    total, missing = 0, 0
    for ws in formulas_wb.worksheets:
        vws = values_wb[ws.title]
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    total += 1
                    if vws[cell.coordinate].value is None:
                        missing += 1
    recalculated = False
    notes: list[str] = []
    if total and missing / total > 0.5 and allow_recalc:
        recalced = recalculate_with_libreoffice(data)
        if recalced:
            values_wb = load_workbook(io.BytesIO(recalced), data_only=True)
            recalculated = True
            notes.append(
                "The file had formulas without saved results, so values were recalculated with "
                "LibreOffice. Functions LibreOffice does not support may show as #NAME?."
            )
        else:
            notes.append("The file has formulas without saved results and could not be recalculated.")

    sheets: list[SheetSummary] = []
    func_counts: Counter = Counter()
    patterns: dict[str, Counter] = {}
    numeric: list[NumericCell] = []
    texts: set[str] = set()
    errors: list[tuple[str, str, str]] = []
    preview_parts: list[str] = []

    for ws in formulas_wb.worksheets:
        vws = values_wb[ws.title]
        has_pivot = bool(getattr(ws, "_pivots", []))
        charts = len(getattr(ws, "_charts", []))
        sheet_formulas = 0
        sheet_patterns: Counter = Counter()
        grid: dict[tuple[int, int], str] = {}
        seen = 0
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                seen += 1
                if seen > MAX_CELLS_PER_SHEET:
                    break
                value = vws[cell.coordinate].value
                is_formula = isinstance(cell.value, str) and cell.value.startswith("=")
                if is_formula:
                    sheet_formulas += 1
                    upper = cell.value.upper()
                    for fn in FUNC_RE.findall(upper):
                        func_counts[_clean_function(fn)] += 1
                    sheet_patterns[_pattern(cell.value)] += 1
                if isinstance(value, bool):
                    pass
                elif isinstance(value, (int, float)):
                    numeric.append(NumericCell(ws.title, cell.coordinate, float(value), is_formula or has_pivot))
                elif isinstance(value, str):
                    stripped = value.strip()
                    if stripped in ERROR_VALUES:
                        errors.append((ws.title, cell.coordinate, stripped))
                    elif stripped:
                        texts.add(stripped.lower())
                shown = f"{cell.value} -> {_fmt(value)}" if is_formula else _fmt(cell.value)
                grid[(cell.row, cell.column)] = shown
        sheets.append(SheetSummary(ws.title, ws.max_row, ws.max_column, sheet_formulas, has_pivot, charts))
        patterns[ws.title] = sheet_patterns
        preview_parts.append(_sheet_preview(ws.title, grid, ws.max_row, ws.max_column, sheet_patterns,
                                            has_pivot, charts, original_tables.get(ws.title)))

    return WorkbookEvidence(
        sheets=sheets,
        function_counts=func_counts,
        formula_patterns=patterns,
        numeric_cells=numeric,
        text_values=texts,
        error_cells=errors,
        formulas_total=total,
        formulas_missing_values=missing,
        recalculated=recalculated,
        has_power_query=has_power_query,
        preview="\n\n".join(preview_parts)[:40_000],
        notes=notes,
    )


def _sheet_preview(name, grid, max_row, max_col, sheet_patterns, has_pivot, charts, original_cols) -> str:
    lines = [f"=== Sheet '{name}' ({max_row} rows x {max_col} cols"
             + (", contains a pivot table" if has_pivot else "")
             + (f", {charts} chart(s)" if charts else "") + ") ==="]
    if sheet_patterns:
        lines.append("Distinct formula patterns (row numbers shown as #):")
        for pat, count in sheet_patterns.most_common(15):
            lines.append(f"  {count:>4} x {pat}")
    # Sheets we handed out: show only a few rows, but every column the student added.
    if original_cols:
        show_rows = 8
        lines.append(f"(Original data sheet. Showing first {show_rows - 1} data rows.)")
    else:
        show_rows = 45
    show_cols = min(max_col, 16)
    for r in range(1, min(max_row, show_rows) + 1):
        cells = []
        for c in range(1, show_cols + 1):
            if (r, c) in grid:
                cells.append(f"{get_column_letter(c)}{r}: {grid[(r, c)]}")
        if cells:
            lines.append(" | ".join(cells))
    if max_row > show_rows:
        lines.append(f"... {max_row - show_rows} more rows not shown")
    return "\n".join(lines)
