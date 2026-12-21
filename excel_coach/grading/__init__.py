"""One entry point that validates, inspects, checks and grades a single file.

Which AI grader runs is decided by EXCEL_COACH_PROVIDER ("groq", "claude" or
"offline"). If it is not set, we use Groq when GROQ_API_KEY is present, then
Claude when an Anthropic key is present, and otherwise the offline grader.
"""

from __future__ import annotations

import os
from dataclasses import dataclass

from ..checks import run_checks
from ..inspect_workbook import inspect_workbook
from ..modules.base import Assignment
from ..validation import ValidationResult, validate_upload
from . import claude, groq_grader
from .llm_common import GraderUnavailable
from .offline import grade_offline
from .report import CriterionScore, GradeReport

PROVIDERS = ("groq", "claude", "offline")


@dataclass
class SubmissionResult:
    filename: str
    validation: ValidationResult
    report: GradeReport | None


def active_provider() -> str:
    chosen = os.environ.get("EXCEL_COACH_PROVIDER", "").strip().lower()
    if chosen in PROVIDERS:
        return chosen
    if groq_grader.is_configured():
        return "groq"
    if claude.is_configured():
        return "claude"
    return "offline"


def provider_label(provider: str) -> str:
    if provider == "groq":
        return f"Groq ({groq_grader.model_name()})"
    if provider == "claude":
        return f"Claude ({os.environ.get('CLAUDE_MODEL', claude.DEFAULT_MODEL)})"
    return "Offline rule-based grader"


def grade_submission(assignment: Assignment, filename: str, data: bytes, use_ai: bool | None = None,
                     client=None, model: str | None = None, provider: str | None = None) -> SubmissionResult:
    validation = validate_upload(filename, data, assignment)
    if not validation.ok:
        return SubmissionResult(filename, validation, None)

    original = {name: list(df.columns) for name, df in assignment.tables.items()}
    evidence = inspect_workbook(data, original)
    checks = run_checks(assignment, evidence)

    provider = provider or active_provider()
    if use_ai is False:
        provider = "offline"
    if provider == "offline":
        return SubmissionResult(filename, validation, grade_offline(assignment, evidence, checks))

    grade = groq_grader.grade_with_groq if provider == "groq" else claude.grade_with_claude
    try:
        report = grade(assignment, evidence, checks, validation.warnings, client=client, model=model)
    except GraderUnavailable as exc:
        report = grade_offline(assignment, evidence, checks)
        report.notes.append(f"AI grading failed ({exc}). Fell back to the offline grader.")
        report.needs_review = True
        report.review_reason = (report.review_reason + "; " if report.review_reason else "") + str(exc)
    return SubmissionResult(filename, validation, report)


__all__ = ["CriterionScore", "GradeReport", "SubmissionResult", "active_provider", "grade_submission",
           "provider_label"]
