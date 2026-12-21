"""Automatic, method-agnostic checks.

These checks never ask "did you use VLOOKUP?". They ask "are the right
numbers somewhere in this workbook, and were they calculated rather than
typed?" The results feed both graders as hard evidence.
"""

from __future__ import annotations

import bisect
from collections import Counter
from dataclasses import dataclass

from .inspect_workbook import WorkbookEvidence
from .modules.base import AnswerSet, Assignment

LOOKUP_FUNCS = {"VLOOKUP", "HLOOKUP", "XLOOKUP", "LOOKUP", "INDEX", "MATCH", "XMATCH"}
SUMMARY_FUNCS = {"SUMIFS", "SUMIF", "SUMPRODUCT", "GROUPBY", "PIVOTBY", "UNIQUE", "SORTBY", "SORT",
                 "LARGE", "MAXIFS", "GETPIVOTDATA", "AGGREGATE", "SUBTOTAL", "TAKE", "FILTER"}


@dataclass
class AnswerCheck:
    key: str
    label: str
    expected: int
    found: int
    found_live: int

    @property
    def coverage(self) -> float:
        return self.found / self.expected if self.expected else 0.0

    @property
    def live_share(self) -> float:
        return self.found_live / self.found if self.found else 0.0


@dataclass
class CheckReport:
    answers: list[AnswerCheck]
    method_summary: str
    error_cells: int
    error_samples: list[str]
    orphans_flagged: bool | None
    live_work: bool
    notes: list[str]

    def as_text(self) -> str:
        lines = ["Automatic checks (method-agnostic):"]
        for a in self.answers:
            lines.append(
                f"- {a.label}: found {a.found}/{a.expected} expected values ({a.coverage:.0%}); "
                f"{a.found_live} of those found were calculated live."
            )
        lines.append(f"- Methods detected: {self.method_summary}")
        lines.append(f"- Error cells visible (#N/A etc.): {self.error_cells}"
                     + (f" e.g. {', '.join(self.error_samples)}" if self.error_samples else ""))
        if self.orphans_flagged is not None:
            lines.append(f"- Unmatched rows flagged instead of erroring: {'yes' if self.orphans_flagged else 'no'}")
        lines.append(f"- Work appears live (formulas/pivots/queries): {'yes' if self.live_work else 'no'}")
        lines.extend(f"- Note: {n}" for n in self.notes)
        return "\n".join(lines)


def _match(answer: AnswerSet, cells, rel_tol: float) -> tuple[int, int]:
    """Count expected values that appear in the workbook, each cell used at most once."""
    pool: dict[float, list[bool]] = {}
    for cell in cells:
        pool.setdefault(round(cell.value, 2), []).append(cell.live)
    keys = sorted(pool)
    found = live = 0
    for target in answer.values:
        tol = max(answer.tolerance, abs(target) * rel_tol)
        lo = bisect.bisect_left(keys, target - tol)
        hit = None
        for k in keys[lo:]:
            if k > target + tol:
                break
            if pool[k]:
                hit = k
                break
        if hit is not None:
            # Prefer consuming a live cell when both exist.
            flags = pool[hit]
            idx = flags.index(True) if True in flags else 0
            is_live = flags.pop(idx)
            if not flags:
                keys.remove(hit)
            found += 1
            live += int(is_live)
    return found, live


def describe_methods(functions: Counter, evidence: WorkbookEvidence) -> str:
    parts = []
    lookup = [f for f in functions if f in LOOKUP_FUNCS]
    summary = [f for f in functions if f in SUMMARY_FUNCS]
    if lookup:
        parts.append("lookup/matching: " + ", ".join(sorted(lookup)))
    if summary:
        parts.append("summarizing: " + ", ".join(sorted(summary)))
    if any(s.has_pivot for s in evidence.sheets):
        parts.append("pivot table(s)")
    if evidence.has_power_query:
        parts.append("Power Query / data connection")
    if not parts:
        top = [f for f, _ in functions.most_common(6)]
        parts.append("basic formulas only: " + ", ".join(top) if top else "no formulas")
    return "; ".join(parts)


def run_checks(assignment: Assignment, evidence: WorkbookEvidence) -> CheckReport:
    original_sheets = set(assignment.tables)
    # Values in the untouched original columns are excluded, so raw data cannot be mistaken for answers.
    candidate_cells = [
        c for c in evidence.numeric_cells
        if c.live or c.sheet not in original_sheets
        or _column_index(c.coord) > len(assignment.tables[c.sheet].columns)
    ]
    answers = []
    for answer in assignment.answer_sets:
        rel = 1e-6 if len(answer.values) > 12 else 2e-4
        found, live = _match(answer, candidate_cells, rel)
        answers.append(AnswerCheck(answer.key, answer.label, len(answer.values), found, live))

    funcs = evidence.function_counts
    has_pivot = any(s.has_pivot for s in evidence.sheets)
    total_found = sum(a.found for a in answers)
    total_live = sum(a.found_live for a in answers)
    live_work = (total_found > 0 and total_live / total_found >= 0.6) or (
        total_found == 0 and (evidence.formulas_total > 0 or has_pivot or evidence.has_power_query)
    )

    notes = list(evidence.notes)
    orphans_flagged = None
    if assignment.orphan_keys:
        na_errors = sum(1 for _, _, e in evidence.error_cells if e == "#N/A")
        flag_words = {"not found", "missing", "unknown", "no match", "check code", "invalid", "n/a",
                      "not in list", "unmatched", "no price", "no rate", "error"}
        flagged_text = any(any(w in t for w in flag_words) for t in evidence.text_values)
        # Swapping the error for 0 or a blank hides the problem rather than flagging it,
        # so only a visible label counts.
        orphans_flagged = na_errors == 0 and flagged_text
        if na_errors:
            notes.append(f"{na_errors} cell(s) show #N/A, most likely the rows with unmatched codes.")

    samples = [f"{s}!{c} {e}" for s, c, e in evidence.error_cells[:4]]
    return CheckReport(
        answers=answers,
        method_summary=describe_methods(funcs, evidence),
        error_cells=len(evidence.error_cells),
        error_samples=samples,
        orphans_flagged=orphans_flagged,
        live_work=live_work,
        notes=notes,
    )


def _column_index(coord: str) -> int:
    col = "".join(ch for ch in coord if ch.isalpha())
    idx = 0
    for ch in col:
        idx = idx * 26 + (ord(ch.upper()) - 64)
    return idx
