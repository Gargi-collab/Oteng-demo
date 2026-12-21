"""A rule-based grader used when no AI model is configured.

It is deliberately simple and fully deterministic. Its scores come straight
from the automatic checks, so it is good at "are the numbers right" and weak
at judging clarity or written recommendations. Those submissions get flagged
for a human look.
"""

from __future__ import annotations

from ..checks import CheckReport
from ..inspect_workbook import WorkbookEvidence
from ..modules.base import Assignment
from .report import CriterionScore, GradeReport

NAME = "Offline rule-based grader"


def _band(fraction: float) -> str:
    if fraction >= 0.95:
        return "All expected values are present."
    if fraction >= 0.7:
        return "Most expected values are present, but some are missing or off."
    if fraction > 0:
        return "Only some of the expected values could be found. Recheck the calculation."
    return "None of the expected values could be found in the workbook."


def grade_offline(assignment: Assignment, evidence: WorkbookEvidence, checks: CheckReport) -> GradeReport:
    by_key = {a.key: a for a in checks.answers}
    scores: list[CriterionScore] = []
    strengths: list[str] = []
    steps: list[str] = []
    review = []

    for crit in assignment.rubric:
        if crit.key in by_key:
            a = by_key[crit.key]
            # Correct numbers that were typed in, rather than calculated, earn at most half credit.
            pts = crit.points * a.coverage * (0.5 + 0.5 * a.live_share)
            comment = f"{a.found}/{a.expected} found. {_band(a.coverage)}"
            if 0 < a.coverage < 0.9:
                review.append(f"{crit.title.lower()} only partly correct")
            if a.found and a.live_share < 0.95:
                comment += " Some correct values were typed in rather than calculated, so they earn half credit."
            (strengths if a.coverage >= 0.95 else steps).append(
                f"{crit.title}: {'correct' if a.coverage >= 0.95 else 'needs another look'}."
            )
        elif crit.key == "missing_keys":
            if checks.orphans_flagged:
                pts, comment = crit.points, "Unmatched codes are handled without raw errors."
            elif checks.error_cells == 0:
                pts, comment = crit.points * 0.5, "No raw errors, but no clear flag for unmatched codes was found."
                steps.append("Make unmatched codes obvious with a clear label such as 'Not found'.")
            else:
                pts, comment = 0, f"{checks.error_cells} error cell(s) are visible. Unmatched codes need handling."
                steps.append("Rows with unknown codes show errors. Catch them and label them clearly.")
        elif crit.key == "live_work":
            found = sum(a.found for a in checks.answers)
            live = sum(a.found_live for a in checks.answers)
            share = live / found if found else (1.0 if checks.live_work else 0.0)
            pts = crit.points * share
            comment = (f"Methods: {checks.method_summary}. "
                       + ("Results are calculated live." if share >= 0.95 else
                          f"Only {share:.0%} of the correct results are calculated; the rest look typed or pasted."))
            if share < 0.95:
                steps.append("Keep results as formulas or pivots so they update when the data changes.")
        elif crit.key == "insight":
            long_text = [t for t in evidence.text_values if len(t) >= 80]
            pts = crit.points * (0.6 if long_text else 0)
            comment = ("A written recommendation was found. Its quality needs a human or AI review."
                       if long_text else "No written recommendation was found.")
            review.append("written recommendation needs judgment")
        elif crit.key == "presentation":
            labelled = any(s.name not in assignment.tables and s.name != "Instructions" for s in evidence.sheets)
            pts = crit.points * (0.7 if labelled else 0.5)
            comment = "Clarity cannot be judged reliably by rules. Score is a placeholder."
        else:
            pts, comment = 0, "Not assessed by the offline grader."
        scores.append(CriterionScore(crit.key, crit.title, round(pts, 1), crit.points, comment))

    total = sum(s.points for s in scores)
    max_total = assignment.total_points
    summary = (f"Automatic score {total:.0f}/{max_total}. This was graded by rules only, without the AI "
               "grader, so clarity and written answers got placeholder scores.")
    return GradeReport(
        criteria=scores,
        summary=summary,
        strengths=strengths[:4],
        next_steps=steps[:4],
        method_detected=checks.method_summary,
        grader=NAME,
        checks=checks,
        needs_review=bool(review),
        review_reason="; ".join(review),
    )
