"""Assignment modules. Add a new course module by writing a file with a
``generate(seed, student_key=None, scenario=None)`` function and listing it here."""

from __future__ import annotations

import random
from typing import Callable

from . import lookups, summaries
from .base import Assignment, normalize_student_key, parse_code

MODULES: dict[str, tuple[str, Callable[..., Assignment]]] = {
    lookups.MODULE_ID: (lookups.MODULE_TITLE, lookups.generate),
    summaries.MODULE_ID: (summaries.MODULE_TITLE, summaries.generate),
}


def new_seed() -> int:
    return random.SystemRandom().randint(10000, 99999)


def build(module_id: str, seed: int, student: str | None = None) -> Assignment:
    if module_id not in MODULES:
        raise ValueError(f"Unknown module '{module_id}'. Available: {', '.join(MODULES)}")
    key = normalize_student_key(student) if student else None
    if student is not None and not key:
        raise ValueError("A personalized assignment needs a student ID with letters or numbers.")
    return MODULES[module_id][1](seed, key)


def from_code(code: str, student: str | None = None) -> Assignment:
    """Rebuild an assignment from its code. Personalized codes need the student ID."""
    module_id, seed, personalized = parse_code(code)
    if personalized and not student:
        raise ValueError("This assignment gives every student their own data, so a student ID is required.")
    return build(module_id, seed, student if personalized else None)


__all__ = ["MODULES", "Assignment", "build", "from_code", "new_seed"]
