"""Same work, same grade.

An AI model can answer the same question slightly differently each time. That is
not fair to students, so the first answer is kept and reused whenever exactly the
same request comes up again: same work, same assignment, same grading list, same
instructions and same model. Changing any of those is a new request.

Answers live in the running app's memory. They are gone after a restart, so the
downloaded gradebook is the official record.
"""

from __future__ import annotations

import copy
import hashlib
import json
from threading import Lock
from typing import Callable

MAX_KEPT = 5_000

_kept: dict[str, tuple[dict, str]] = {}
_lock = Lock()


def ask_once(request: list, ask: Callable[[], tuple[dict, str]]) -> tuple[dict, str]:
    """Return the kept answer for this request, or ask the AI and keep what it says. Failures are never kept."""
    key = hashlib.sha256(json.dumps(request, sort_keys=True).encode()).hexdigest()
    with _lock:
        found = _kept.get(key)
    if found is None:
        answer = ask()
        with _lock:
            if len(_kept) >= MAX_KEPT:
                _kept.pop(next(iter(_kept)))
            found = _kept.setdefault(key, answer)  # if two runs raced, both use the first answer
    return copy.deepcopy(found)


def forget_all() -> None:
    with _lock:
        _kept.clear()
