"""Backend protocol and OS auto-detection for local Outlook access."""

from __future__ import annotations

import sys
from typing import Protocol

from ..config import SecurityConfig
from ..models import DraftResult, EmailDetail, EmailSummary, FolderInfo


class OutlookBackendError(RuntimeError):
    """Raised when local Outlook cannot be reached or queried."""


class OutlookBackend(Protocol):
    """Interface implemented by platform-specific local Outlook backends."""

    def list_folders(self) -> list[FolderInfo]:
        """List accessible mail folders."""
        ...

    def search_emails(
        self,
        *,
        query: str | None = None,
        folder: str | None = None,
        sender: str | None = None,
        days: int = 30,
        unread_only: bool = False,
        limit: int = 20,
    ) -> list[EmailSummary]:
        """Search emails locally and return lightweight summaries."""
        ...

    def get_email(self, email_id: str) -> EmailDetail:
        """Fetch full details for a single email by its local Outlook ID."""
        ...

    def create_draft(
        self,
        *,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        reply_to_email_id: str | None = None,
    ) -> DraftResult:
        """Create and save a draft in Outlook. MUST NEVER send."""
        ...


def create_default_backend(config: SecurityConfig) -> OutlookBackend:
    """Instantiate the appropriate local Outlook backend for the current OS."""
    if sys.platform == "win32":
        from .windows_com import WindowsCOMBackend

        return WindowsCOMBackend(config)
    if sys.platform == "darwin":
        from .macos_applescript import MacOSAppleScriptBackend

        return MacOSAppleScriptBackend(config)
    raise OutlookBackendError(
        f"Unsupported OS '{sys.platform}'. Local Outlook desktop integration supports Windows (COM) and macOS (Legacy Outlook JXA)."
    )
