"""Configuration with strict safety bounds for outlook-local-mcp."""

from __future__ import annotations

import os
from dataclasses import dataclass, field

# Hard upper bounds that cannot be exceeded even via env vars or tool args
HARD_MAX_RESULTS = 50
HARD_MAX_BODY_CHARS = 30_000
HARD_MAX_DAYS = 3650
HARD_MAX_SNIPPET_CHARS = 240
HARD_MAX_QUERY_CHARS = 300
HARD_MAX_RECIPIENTS = 20

DEFAULT_EXCLUDED_FOLDERS = frozenset(
    {
        "junk email",
        "junk e-mail",
        "spam",
        "deleted items",
        "нежелательная почта",
        "удаленные",
        "удалённые",
        "спам",
    }
)


def _env_int(name: str, default: int, minimum: int, maximum: int) -> int:
    raw = os.environ.get(name)
    if raw is None or not raw.strip():
        return default
    try:
        value = int(raw.strip())
    except ValueError:
        return default
    return max(minimum, min(value, maximum))


def _env_bool(name: str, default: bool) -> bool:
    raw = os.environ.get(name)
    if raw is None or not raw.strip():
        return default
    return raw.strip().lower() in {"1", "true", "yes", "on"}


def _env_folder_set(name: str) -> frozenset[str]:
    raw = os.environ.get(name)
    if raw is None or not raw.strip():
        return frozenset()
    return frozenset(part.strip().lower() for part in raw.split(",") if part.strip())


@dataclass(frozen=True)
class SecurityConfig:
    """Runtime security policy for the MCP server."""

    max_results: int = 20
    max_body_chars: int = 8_000
    default_days: int = 30
    snippet_chars: int = 200
    enable_drafts: bool = False
    redact_secrets: bool = True
    allowed_folders: frozenset[str] = field(default_factory=frozenset)
    excluded_folders: frozenset[str] = field(default_factory=lambda: DEFAULT_EXCLUDED_FOLDERS)

    @classmethod
    def from_env(cls) -> SecurityConfig:
        excluded = _env_folder_set("OUTLOOK_MCP_EXCLUDED_FOLDERS")
        if not excluded and "OUTLOOK_MCP_EXCLUDED_FOLDERS" not in os.environ:
            excluded = DEFAULT_EXCLUDED_FOLDERS

        return cls(
            max_results=_env_int("OUTLOOK_MCP_MAX_RESULTS", 20, 1, HARD_MAX_RESULTS),
            max_body_chars=_env_int("OUTLOOK_MCP_MAX_BODY_CHARS", 8_000, 500, HARD_MAX_BODY_CHARS),
            default_days=_env_int("OUTLOOK_MCP_DEFAULT_DAYS", 30, 1, HARD_MAX_DAYS),
            snippet_chars=_env_int("OUTLOOK_MCP_SNIPPET_CHARS", 200, 50, HARD_MAX_SNIPPET_CHARS),
            enable_drafts=_env_bool("OUTLOOK_MCP_ENABLE_DRAFTS", False),
            redact_secrets=_env_bool("OUTLOOK_MCP_REDACT_SECRETS", True),
            allowed_folders=_env_folder_set("OUTLOOK_MCP_ALLOWED_FOLDERS"),
            excluded_folders=excluded,
        )

    def is_folder_permitted(self, folder_name: str) -> bool:
        """Check whether a folder is allowed by the allowlist / denylist."""
        normalized = folder_name.strip().lower()
        if not normalized:
            return False
        if self.allowed_folders:
            return normalized in self.allowed_folders
        return normalized not in self.excluded_folders
