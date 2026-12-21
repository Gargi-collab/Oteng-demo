"""AI provider settings: which grader to use, its API key and model.

Where a setting comes from, highest priority first:

1. What was typed into the app's "API settings" page during this browser session.
2. A key saved on this computer from that page (~/.excel_coach/config.json, readable
   only by you). Saving is offered only when the app is opened on the same computer
   it runs on, so a hosted copy never writes anyone's key to disk.
3. Environment variables (GROQ_API_KEY, ANTHROPIC_API_KEY, ...), as before.

Keys are never shown back in full, logged, or sent anywhere except the provider.
"""

from __future__ import annotations

import json
import os
import stat
from dataclasses import dataclass
from pathlib import Path

PROVIDERS = {
    "groq": {"label": "Groq (free tier)", "env_key": "GROQ_API_KEY", "env_model": "GROQ_MODEL",
             "default_model": "openai/gpt-oss-120b", "key_url": "https://console.groq.com/keys"},
    "claude": {"label": "Claude (Anthropic, paid)", "env_key": "ANTHROPIC_API_KEY", "env_model": "CLAUDE_MODEL",
               "default_model": "claude-opus-5-5", "key_url": "https://console.anthropic.com"},
    "offline": {"label": "Offline rules only (no AI)", "env_key": None, "env_model": None,
                "default_model": "", "key_url": ""},
}

CONFIG_PATH = Path(os.environ.get("EXCEL_COACH_CONFIG", Path.home() / ".excel_coach" / "config.json"))


@dataclass
class AISettings:
    provider: str
    api_key: str | None
    model: str
    source: str  # "this session", "saved on this computer", "environment", or "none"

    @property
    def ready(self) -> bool:
        return self.provider == "offline" or bool(self.api_key)

    @property
    def label(self) -> str:
        if self.provider == "offline" or not self.api_key:
            return "Offline rule-based grader"
        name = "Groq" if self.provider == "groq" else "Claude"
        return f"{name} ({self.model})"


def mask(key: str | None) -> str:
    if not key:
        return "none"
    return f"...{key[-4:]}" if len(key) > 8 else "set"


def load_saved() -> dict:
    try:
        data = json.loads(CONFIG_PATH.read_text())
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save(provider: str, api_key: str | None, model: str | None) -> None:
    data = load_saved()
    data["provider"] = provider
    if provider in ("groq", "claude"):
        entry = data.setdefault(provider, {})
        if api_key:
            entry["api_key"] = api_key
        if model:
            entry["model"] = model
    CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    CONFIG_PATH.write_text(json.dumps(data, indent=2))
    os.chmod(CONFIG_PATH, stat.S_IRUSR | stat.S_IWUSR)  # owner read/write only


def forget() -> None:
    try:
        CONFIG_PATH.unlink()
    except FileNotFoundError:
        pass


def resolve(session: dict | None = None) -> AISettings:
    """Work out the active settings from the session, the saved file, then the environment."""
    session = session or {}
    saved = load_saved()

    provider = session.get("provider") or saved.get("provider") or os.environ.get("EXCEL_COACH_PROVIDER", "")
    provider = provider.strip().lower()
    if provider not in PROVIDERS:
        if os.environ.get("GROQ_API_KEY"):
            provider = "groq"
        elif os.environ.get("ANTHROPIC_API_KEY") or os.environ.get("ANTHROPIC_AUTH_TOKEN"):
            provider = "claude"
        else:
            provider = "groq" if saved.get("groq", {}).get("api_key") else "offline"
    if provider == "offline":
        return AISettings("offline", None, "", "none")

    info = PROVIDERS[provider]
    saved_entry = saved.get(provider, {})
    env_key = os.environ.get(info["env_key"]) or (
        os.environ.get("ANTHROPIC_AUTH_TOKEN") if provider == "claude" else None)
    sess_entry = session.get(provider, {})

    if sess_entry.get("api_key"):
        key, source = sess_entry["api_key"], "this session"
    elif saved_entry.get("api_key"):
        key, source = saved_entry["api_key"], "saved on this computer"
    elif env_key:
        key, source = env_key, "environment"
    else:
        key, source = None, "none"
    model = (sess_entry.get("model") or saved_entry.get("model") or os.environ.get(info["env_model"], "")
             or info["default_model"])
    return AISettings(provider, key, model, source)


def make_client(settings: AISettings):
    """Build an API client for the chosen provider, or None for offline grading."""
    if settings.provider == "offline" or not settings.api_key:
        return None
    if settings.provider == "groq":
        import groq

        return groq.Groq(api_key=settings.api_key, max_retries=4)
    import anthropic

    return anthropic.Anthropic(api_key=settings.api_key)


def test_connection(settings: AISettings) -> tuple[bool, str]:
    """Check the key with a free, read-only call (listing models). Never spends tokens."""
    if settings.provider == "offline":
        return True, "Offline mode needs no key."
    if not settings.api_key:
        return False, "Enter an API key first."
    client = make_client(settings)
    try:
        if settings.provider == "groq":
            import groq

            try:
                ids = {m.id for m in client.models.list().data}
            except groq.AuthenticationError:
                return False, "Groq rejected this key. Copy it again from console.groq.com/keys."
            except groq.APIConnectionError:
                return False, "Could not reach Groq. Check your internet connection."
            except groq.APIStatusError as exc:
                return False, f"Groq returned an error ({exc.status_code})."
            if settings.model not in ids:
                skip = ("guard", "orpheus", "whisper", "tts", "playai")
                options = ", ".join(sorted(i for i in ids if not any(w in i for w in skip))[:8])
                return False, f"The key works, but Groq has no model '{settings.model}'. Try one of: {options}"
            return True, f"Connected to Groq. Model '{settings.model}' is available."

        import anthropic

        try:
            client.models.retrieve(settings.model)
        except anthropic.AuthenticationError:
            return False, "Anthropic rejected this key."
        except anthropic.NotFoundError:
            return False, f"The key works, but the model '{settings.model}' was not found."
        except anthropic.APIConnectionError:
            return False, "Could not reach Anthropic. Check your internet connection."
        except anthropic.APIStatusError as exc:
            return False, f"Anthropic returned an error ({exc.status_code})."
        return True, f"Connected to Anthropic. Model '{settings.model}' is available."
    finally:
        if client is not None and hasattr(client, "close"):
            client.close()
