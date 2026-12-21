"""AI grader on Anthropic's Claude (optional; needs an Anthropic API key)."""

from __future__ import annotations

import os

import anthropic

from ..checks import CheckReport
from ..inspect_workbook import WorkbookEvidence
from ..modules.base import Assignment
from .memory import ask_once
from .llm_common import SCHEMA, SYSTEM_PROMPT, GraderUnavailable, build_user_message, parse_json_reply, to_report
from .report import GradeReport

DEFAULT_MODEL = "claude-opus-5-5"


def is_configured() -> bool:
    """True when credentials for the Anthropic API are present in the environment."""
    return bool(os.environ.get("ANTHROPIC_API_KEY") or os.environ.get("ANTHROPIC_AUTH_TOKEN"))


def ask_claude(system: str, user: str, schema: dict, client: anthropic.Anthropic | None = None,
               model: str | None = None, scores_key: str = "criteria") -> tuple[dict, str]:
    """Send one grading request and return (parsed JSON, model name). Raises GraderUnavailable on any failure.

    An identical request gets the identical answer, see memory.py.
    """
    model = model or os.environ.get("CLAUDE_MODEL", DEFAULT_MODEL)
    return ask_once(["claude", model, system, user, schema],
                    lambda: _send(system, user, schema, client, model, scores_key))


def _send(system: str, user: str, schema: dict, client: anthropic.Anthropic | None, model: str,
          scores_key: str) -> tuple[dict, str]:
    client = client or anthropic.Anthropic()
    try:
        response = client.beta.messages.create(
            model=model,
            max_tokens=16000,
            system=system,
            messages=[{"role": "user", "content": user}],
            output_config={"effort": "medium", "format": {"type": "json_schema", "schema": schema}},
            # If the model declines for policy reasons, let the API retry on its default fallback.
            betas=["server-side-fallback-2026-07-01"],
            fallbacks="default",
        )
    except anthropic.AuthenticationError as exc:
        raise GraderUnavailable("The Anthropic API key was rejected.") from exc
    except anthropic.RateLimitError as exc:
        raise GraderUnavailable("The AI grader is rate limited right now.") from exc
    except anthropic.APIStatusError as exc:
        raise GraderUnavailable(f"The AI grader returned an error ({exc.status_code}).") from exc
    except anthropic.APIConnectionError as exc:
        raise GraderUnavailable("Could not reach the AI grader.") from exc

    if response.stop_reason == "refusal":
        raise GraderUnavailable("The AI grader declined to grade this submission.")
    if response.stop_reason == "max_tokens":
        raise GraderUnavailable("The AI grader's answer was cut off.")
    text = next((b.text for b in response.content if b.type == "text"), None)
    return parse_json_reply(text, scores_key), response.model


def grade_with_claude(assignment: Assignment, evidence: WorkbookEvidence, checks: CheckReport,
                      warnings: list[str] | None = None, client: anthropic.Anthropic | None = None,
                      model: str | None = None) -> GradeReport:
    user = build_user_message(assignment, evidence, checks, warnings or [])
    data, used = ask_claude(SYSTEM_PROMPT, user, SCHEMA, client=client, model=model)
    return to_report(assignment, checks, data, f"Claude ({used})")
