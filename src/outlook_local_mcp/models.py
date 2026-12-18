"""Data models for Outlook entities returned by backends."""

from __future__ import annotations

from dataclasses import dataclass, field


@dataclass(frozen=True)
class FolderInfo:
    id: str
    name: str
    path: str
    total_count: int
    unread_count: int


@dataclass(frozen=True)
class AttachmentInfo:
    """Metadata only — attachment bytes are never automatically read."""

    name: str
    size_bytes: int
    content_type: str = ""


@dataclass(frozen=True)
class EmailSummary:
    id: str
    subject: str
    sender_name: str
    sender_email: str
    received_at: str
    folder: str
    is_read: bool
    has_attachments: bool
    snippet: str = ""


@dataclass(frozen=True)
class EmailDetail:
    id: str
    subject: str
    sender_name: str
    sender_email: str
    to: list[str]
    cc: list[str]
    received_at: str
    folder: str
    is_read: bool
    body_text: str
    body_html: str = ""
    attachments: list[AttachmentInfo] = field(default_factory=list)


@dataclass(frozen=True)
class DraftResult:
    id: str
    subject: str
    to: list[str]
    cc: list[str]
    status: str = "saved_as_draft"
