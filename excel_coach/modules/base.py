"""Shared building blocks for assignment modules.

A module knows how to do three things:

1. Generate a synthetic dataset plus an open-ended business question.
2. Compute the reference answers for that dataset (never shown to students).
3. Describe a rubric that rewards correct results, not one specific method.

Everything is driven by a seed, so an assignment can always be rebuilt
exactly from its code. That is what lets the grader regenerate the
question, data and answers without storing anything. Everyone in a class gets
the same assignment.
"""

from __future__ import annotations

import hashlib
import random
from dataclasses import dataclass, field

import pandas as pd


@dataclass(frozen=True)
class Criterion:
    key: str
    title: str
    points: int
    description: str


@dataclass
class AnswerSet:
    """A group of numbers we expect to find somewhere in a good submission.

    We do not care which cell or sheet they live in. Open-ended means the
    student decides the layout, so the grader searches the whole workbook.
    """

    key: str
    label: str
    values: list[float]
    tolerance: float = 0.01


@dataclass
class Assignment:
    module_id: str
    module_title: str
    seed: int
    scenario: str
    title: str
    prompt_markdown: str
    tables: dict[str, pd.DataFrame]
    answer_sets: list[AnswerSet]
    rubric: list[Criterion]
    # Keys (IDs) in the main table that have no match in the lookup table.
    # A strong submission handles these gracefully instead of showing #N/A.
    orphan_keys: list[str] = field(default_factory=list)
    # Values that identify this exact dataset, used to spot work done for a
    # different assignment.
    fingerprint_values: list[str] = field(default_factory=list)
    reference_notes: str = ""

    @property
    def code(self) -> str:
        return f"{self.module_id}-{self.seed}"

    @property
    def total_points(self) -> int:
        return sum(c.points for c in self.rubric)


def parse_code(code: str) -> tuple[str, int]:
    """Turn an assignment code like ``M2-48213`` back into its parts."""
    parts = code.strip().upper().split("-")
    if len(parts) != 2 or not parts[1].isdigit():
        raise ValueError(f"'{code}' is not a valid assignment code. It should look like M2-48213.")
    return parts[0], int(parts[1])


def rng_for(seed: int) -> random.Random:
    """A random generator that always gives the same results for the same seed."""
    return random.Random(int.from_bytes(hashlib.sha256(f"{seed}:".encode()).digest()[:8], "big"))
