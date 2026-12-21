from __future__ import annotations

from dataclasses import dataclass, field

from ..checks import CheckReport


@dataclass
class CriterionScore:
    key: str
    title: str
    points: float
    max_points: int
    comment: str


@dataclass
class GradeReport:
    criteria: list[CriterionScore]
    summary: str
    strengths: list[str]
    next_steps: list[str]
    method_detected: str
    grader: str
    checks: CheckReport | None = None
    needs_review: bool = False
    review_reason: str = ""
    notes: list[str] = field(default_factory=list)
    method_label: str = "Method detected"

    @property
    def total(self) -> float:
        return round(sum(c.points for c in self.criteria), 1)

    @property
    def max_total(self) -> int:
        return sum(c.max_points for c in self.criteria)

    @property
    def percent(self) -> float:
        return 100 * self.total / self.max_total if self.max_total else 0.0

    def to_markdown(self) -> str:
        lines = [f"**Score: {self.total:g} / {self.max_total}** ({self.percent:.0f}%)", "", self.summary, ""]
        lines.append("| Criterion | Points | Comment |")
        lines.append("|---|---|---|")
        for c in self.criteria:
            comment = c.comment.replace("|", "/").replace("\n", " ")
            lines.append(f"| {c.title} | {c.points:g} / {c.max_points} | {comment} |")
        if self.strengths:
            lines += ["", "**What went well**"] + [f"- {s}" for s in self.strengths]
        if self.next_steps:
            lines += ["", "**What to work on**"] + [f"- {s}" for s in self.next_steps]
        lines += ["", f"_{self.method_label}: {self.method_detected}. Graded by: {self.grader}._"]
        return "\n".join(lines)
