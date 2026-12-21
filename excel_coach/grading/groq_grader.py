"""AI grader on Groq (the default; Groq has a free tier).

Set GROQ_API_KEY to turn it on. Pick a model with GROQ_MODEL. If the chosen
model does not support strict JSON schemas, we retry once in plain JSON
mode, so most Groq chat models work.

Free-tier accounts have tight per-minute token limits, so by default we
send a shortened workbook dump (GROQ_MAX_PREVIEW_CHARS) and the batch
grader runs one submission at a time.
"""

from __future__ import annotations

import json
import os

import groq

from ..checks import CheckReport
from ..inspect_workbook import WorkbookEvidence
from ..modules.base import Assignment
from .memory import ask_once
from .llm_common import SCHEMA, SYSTEM_PROMPT, GraderUnavailable, build_user_message, parse_json_reply, to_report
from .report import GradeReport

DEFAULT_MODEL = "openai/gpt-oss-120b"
DEFAULT_PREVIEW_CHARS = 12_000


class RequestTooLarge(GraderUnavailable):
    """The submission is longer than this Groq plan accepts in one request."""


def is_configured() -> bool:
    return bool(os.environ.get("GROQ_API_KEY"))


def model_name() -> str:
    return os.environ.get("GROQ_MODEL", DEFAULT_MODEL)


def ask_groq(system: str, user: str, schema: dict, client: groq.Groq | None = None, model: str | None = None,
             max_tokens: int = 4096, scores_key: str = "criteria") -> tuple[dict, str]:
    """Send one grading request and return (parsed JSON, model name). Raises GraderUnavailable on any failure.

    An identical request gets the identical answer, see memory.py.
    """
    model = model or model_name()
    return ask_once(["groq", model, system, user, schema],
                    lambda: _send(system, user, schema, client, model, max_tokens, scores_key))


def _send(system: str, user: str, schema: dict, client: groq.Groq | None, model: str, max_tokens: int,
          scores_key: str) -> tuple[dict, str]:
    client = client or groq.Groq(max_retries=4)
    messages = [
        {"role": "system", "content": system + "\n\nReply with one JSON object only, no other text, matching "
                                               "this JSON schema:\n" + json.dumps(schema)},
        {"role": "user", "content": user},
    ]
    common = {"model": model, "messages": messages, "max_completion_tokens": max_tokens,
              # Same work, same grade: no randomness, so repeat runs stay as close as the model allows.
              "temperature": 0, "seed": 300}
    strict = {"type": "json_schema", "json_schema": {"name": "grade_report", "schema": schema, "strict": True}}

    try:
        try:
            response = client.chat.completions.create(response_format=strict, **common)
        except groq.BadRequestError:
            # Model without strict schema support, or its JSON failed validation: try plain JSON mode once.
            response = client.chat.completions.create(response_format={"type": "json_object"}, **common)
    except groq.AuthenticationError as exc:
        raise GraderUnavailable("The Groq API key was rejected.") from exc
    except groq.RateLimitError as exc:
        raise GraderUnavailable("Groq's rate limit was reached (free tier limits are per minute and per day).") from exc
    except groq.NotFoundError as exc:
        raise GraderUnavailable(f"Groq does not offer the model '{common['model']}'. "
                                "Set GROQ_MODEL to a current model.") from exc
    except groq.APIStatusError as exc:
        if exc.status_code == 413:
            raise RequestTooLarge("The submission is too long for this Groq plan.") from exc
        raise GraderUnavailable(f"Groq returned an error ({exc.status_code}).") from exc
    except groq.APIConnectionError as exc:
        raise GraderUnavailable("Could not reach Groq.") from exc

    choice = response.choices[0]
    if choice.finish_reason == "length":
        raise GraderUnavailable("The AI grader's answer was cut off.")
    return parse_json_reply(choice.message.content, scores_key), response.model


def grade_with_groq(assignment: Assignment, evidence: WorkbookEvidence, checks: CheckReport,
                    warnings: list[str] | None = None, client: groq.Groq | None = None,
                    model: str | None = None) -> GradeReport:
    preview_chars = int(os.environ.get("GROQ_MAX_PREVIEW_CHARS", DEFAULT_PREVIEW_CHARS))
    user = build_user_message(assignment, evidence, checks, warnings or [], max_preview_chars=preview_chars)
    data, used = ask_groq(SYSTEM_PROMPT, user, SCHEMA, client=client, model=model)
    return to_report(assignment, checks, data, f"Groq ({used})")
