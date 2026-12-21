"""Assignment modules. Add a new course module by writing a file with a
``generate(seed, scenario=None)`` function and listing it here."""

from __future__ import annotations

import random
from typing import Callable

from . import lookups, summaries
from .base import Assignment, parse_code

MODULES: dict[str, tuple[str, Callable[..., Assignment]]] = {
    lookups.MODULE_ID: (lookups.MODULE_TITLE, lookups.generate),
    summaries.MODULE_ID: (summaries.MODULE_TITLE, summaries.generate),
}


def new_seed() -> int:
    return random.SystemRandom().randint(10000, 99999)


def build(module_id: str, seed: int) -> Assignment:
    if module_id not in MODULES:
        raise ValueError(f"Unknown module '{module_id}'. Available: {', '.join(MODULES)}")
    return MODULES[module_id][1](seed)


def from_code(code: str) -> Assignment:
    """Rebuild an assignment, with exactly the same question and data, from its code."""
    return build(*parse_code(code))


__all__ = ["MODULES", "Assignment", "build", "from_code", "new_seed"]
