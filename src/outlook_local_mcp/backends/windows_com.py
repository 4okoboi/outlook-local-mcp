"""Windows local Outlook backend using Win32 COM (pywin32).

Requirements:
- Windows 10/11 with Classic Microsoft Outlook desktop app (`OUTLOOK.EXE`) installed.
- `pywin32` package installed.
- Zero network calls: talks solely to the local Outlook MAPI session via COM.
"""

from __future__ import annotations

from contextlib import contextmanager
from datetime import datetime, timedelta, timezone
from typing import Any, Iterator

from ..config import SecurityConfig
from ..models import AttachmentInfo, DraftResult, EmailDetail, EmailSummary, FolderInfo
from . import OutlookBackendError

# Outlook MAPI constants
_OL_FOLDER_INBOX = 6
_OL_MAIL_ITEM = 0
_OL_CLASS_MAIL = 43  # MailItem
_OL_TYPE_TO = 1
_OL_TYPE_CC = 2
_MAX_SCAN_ITEMS = 2_000  # Safety cap per folder scan to avoid freezing Outlook


def _safe_str(value: Any) -> str:
    if value is None:
        return ""
    try:
        return str(value)
    except Exception:
        return ""


def _format_com_datetime(dt: Any) -> str:
    if dt is None:
        return ""
    try:
        if isinstance(dt, datetime):
            return dt.isoformat()
        return str(dt)
    except Exception:
        return ""


def _to_naive_utc_comparable(dt: Any) -> datetime | None:
    """Convert pywintypes.datetime or datetime to naive UTC datetime for comparison."""
    if dt is None:
        return None
    try:
        if isinstance(dt, datetime):
            if dt.tzinfo is not None:
                return dt.astimezone(timezone.utc).replace(tzinfo=None)
            return dt
    except Exception:
        return None
    return None


def _extract_sender_email(item: Any) -> str:
    """Resolve SMTP email address safely (handles Exchange X.500 addresses)."""
    try:
        sender_type = _safe_str(getattr(item, "SenderEmailType", "")).upper()
        if sender_type == "EX":
            sender = getattr(item, "Sender", None)
            if sender is not None:
                ex_user = sender.GetExchangeUser()
                if ex_user is not None and getattr(ex_user, "PrimarySmtpAddress", None):
                    return _safe_str(ex_user.PrimarySmtpAddress)
        return _safe_str(getattr(item, "SenderEmailAddress", ""))
    except Exception:
        return _safe_str(getattr(item, "SenderEmailAddress", ""))


class WindowsCOMBackend:
    """Local Outlook COM backend for Windows Classic Outlook."""

    def __init__(self, config: SecurityConfig) -> None:
        self._config = config

    @contextmanager
    def _namespace(self) -> Iterator[tuple[Any, Any]]:
        try:
            import pythoncom  # type: ignore[import-not-found]
            import win32com.client  # type: ignore[import-not-found]
        except ImportError as exc:
            raise OutlookBackendError(
                "pywin32 is required on Windows. Install with: pip install pywin32"
            ) from exc

        pythoncom.CoInitialize()
        try:
            try:
                outlook = win32com.client.Dispatch("Outlook.Application")
                namespace = outlook.GetNamespace("MAPI")
            except Exception as exc:
                raise OutlookBackendError(
                    "Could not connect to Classic Microsoft Outlook via COM. "
                    "Make sure Classic Outlook (OUTLOOK.EXE) is installed and running. "
                    "Note: 'New Outlook for Windows' (olk.exe) does not support COM."
                ) from exc
            yield outlook, namespace
        finally:
            pythoncom.CoUninitialize()

    def _walk_mail_folders(self, parent: Any, prefix: str = "", depth: int = 0) -> list[tuple[Any, FolderInfo]]:
        if depth > 6:
            return []
        collected: list[tuple[Any, FolderInfo]] = []
        try:
            subfolders = parent.Folders
            count = subfolders.Count
        except Exception:
            return collected

        for idx in range(1, count + 1):
            try:
                folder = subfolders.Item(idx)
                # DefaultItemType == 0 means MailItem folder
                if getattr(folder, "DefaultItemType", -1) != _OL_MAIL_ITEM:
                    continue
                name = _safe_str(getattr(folder, "Name", ""))
                path = f"{prefix}/{name}" if prefix else name
                if self._config.is_folder_permitted(name):
                    info = FolderInfo(
                        id=_safe_str(getattr(folder, "EntryID", "")),
                        name=name,
                        path=path,
                        total_count=int(getattr(folder.Items, "Count", 0)),
                        unread_count=int(getattr(folder, "UnReadItemCount", 0)),
                    )
                    collected.append((folder, info))
                collected.extend(self._walk_mail_folders(folder, path, depth + 1))
            except Exception:
                continue
        return collected

    def _resolve_target_folders(self, namespace: Any, folder_name: str | None) -> list[tuple[Any, str]]:
        if folder_name:
            requested = folder_name.strip().lower()
            if not self._config.is_folder_permitted(folder_name):
                raise OutlookBackendError(f"Access to folder '{folder_name}' is blocked by security policy.")
            matches: list[tuple[Any, str]] = []
            for store_idx in range(1, namespace.Folders.Count + 1):
                root = namespace.Folders.Item(store_idx)
                for folder, info in self._walk_mail_folders(root, _safe_str(root.Name)):
                    if info.name.lower() == requested or info.path.lower() == requested:
                        matches.append((folder, info.path))
            if not matches:
                raise OutlookBackendError(f"Folder '{folder_name}' not found.")
            return matches

        # Default to the primary Inbox if permitted
        inbox = namespace.GetDefaultFolder(_OL_FOLDER_INBOX)
        inbox_name = _safe_str(getattr(inbox, "Name", "Inbox"))
        if not self._config.is_folder_permitted(inbox_name):
            raise OutlookBackendError(
                f"Default folder '{inbox_name}' is not permitted by OUTLOOK_MCP_ALLOWED_FOLDERS."
            )
        return [(inbox, inbox_name)]

    def list_folders(self) -> list[FolderInfo]:
        with self._namespace() as (_, namespace):
            result: list[FolderInfo] = []
            for store_idx in range(1, namespace.Folders.Count + 1):
                root = namespace.Folders.Item(store_idx)
                for _, info in self._walk_mail_folders(root, _safe_str(root.Name)):
                    result.append(info)
            return result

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
        query_lower = query.lower() if query else None
        sender_lower = sender.lower() if sender else None
        cutoff = datetime.now(timezone.utc).replace(tzinfo=None) - timedelta(days=days)

        with self._namespace() as (_, namespace):
            targets = self._resolve_target_folders(namespace, folder)
            summaries: list[EmailSummary] = []

            for com_folder, folder_path in targets:
                items = com_folder.Items
                try:
                    items.Sort("[ReceivedTime]", True)
                except Exception:
                    pass

                scanned = 0
                total = getattr(items, "Count", 0)
                for idx in range(1, total + 1):
                    if len(summaries) >= limit or scanned >= _MAX_SCAN_ITEMS:
                        break
                    scanned += 1
                    try:
                        item = items.Item(idx)
                        if getattr(item, "Class", None) != _OL_CLASS_MAIL:
                            continue

                        received_dt = _to_naive_utc_comparable(getattr(item, "ReceivedTime", None))
                        if received_dt is not None and received_dt < cutoff:
                            # Sorted newest-first, so we can stop scanning this folder
                            break

                        is_unread = bool(getattr(item, "UnRead", False))
                        if unread_only and not is_unread:
                            continue

                        sender_name = _safe_str(getattr(item, "SenderName", ""))
                        sender_email = _extract_sender_email(item)
                        if sender_lower:
                            if sender_lower not in sender_name.lower() and sender_lower not in sender_email.lower():
                                continue

                        subject = _safe_str(getattr(item, "Subject", ""))
                        body_preview = _safe_str(getattr(item, "Body", ""))[:1000]
                        if query_lower:
                            haystack = f"{subject}\n{sender_name}\n{sender_email}\n{body_preview}".lower()
                            if query_lower not in haystack:
                                continue

                        attachments = getattr(item, "Attachments", None)
                        has_attachments = bool(attachments and getattr(attachments, "Count", 0) > 0)

                        summaries.append(
                            EmailSummary(
                                id=_safe_str(getattr(item, "EntryID", "")),
                                subject=subject,
                                sender_name=sender_name,
                                sender_email=sender_email,
                                received_at=_format_com_datetime(getattr(item, "ReceivedTime", None)),
                                folder=folder_path,
                                is_read=not is_unread,
                                has_attachments=has_attachments,
                                snippet=body_preview[: self._config.snippet_chars],
                            )
                        )
                    except Exception:
                        continue

            return summaries[:limit]

    def get_email(self, email_id: str) -> EmailDetail:
        with self._namespace() as (_, namespace):
            try:
                item = namespace.GetItemFromID(email_id)
            except Exception as exc:
                raise OutlookBackendError(f"Email not found for id '{email_id}'.") from exc

            if getattr(item, "Class", None) != _OL_CLASS_MAIL:
                raise OutlookBackendError("Requested Outlook item is not an email message.")

            parent_name = _safe_str(getattr(getattr(item, "Parent", None), "Name", ""))
            if parent_name and not self._config.is_folder_permitted(parent_name):
                raise OutlookBackendError(f"Access to folder '{parent_name}' is blocked by security policy.")

            to_list: list[str] = []
            cc_list: list[str] = []
            try:
                recipients = item.Recipients
                for idx in range(1, recipients.Count + 1):
                    rec = recipients.Item(idx)
                    addr = _safe_str(getattr(rec, "Address", "")) or _safe_str(getattr(rec, "Name", ""))
                    rec_type = getattr(rec, "Type", 0)
                    if rec_type == _OL_TYPE_TO:
                        to_list.append(addr)
                    elif rec_type == _OL_TYPE_CC:
                        cc_list.append(addr)
            except Exception:
                pass

            attachments: list[AttachmentInfo] = []
            try:
                att_col = item.Attachments
                for idx in range(1, att_col.Count + 1):
                    att = att_col.Item(idx)
                    attachments.append(
                        AttachmentInfo(
                            name=_safe_str(getattr(att, "FileName", "")) or _safe_str(getattr(att, "DisplayName", "")),
                            size_bytes=int(getattr(att, "Size", 0)),
                        )
                    )
            except Exception:
                pass

            return EmailDetail(
                id=_safe_str(getattr(item, "EntryID", email_id)),
                subject=_safe_str(getattr(item, "Subject", "")),
                sender_name=_safe_str(getattr(item, "SenderName", "")),
                sender_email=_extract_sender_email(item),
                to=to_list,
                cc=cc_list,
                received_at=_format_com_datetime(getattr(item, "ReceivedTime", None)),
                folder=parent_name,
                is_read=not bool(getattr(item, "UnRead", False)),
                body_text=_safe_str(getattr(item, "Body", "")),
                body_html=_safe_str(getattr(item, "HTMLBody", "")),
                attachments=attachments,
            )

    def create_draft(
        self,
        *,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        reply_to_email_id: str | None = None,
    ) -> DraftResult:
        with self._namespace() as (outlook, namespace):
            if reply_to_email_id:
                try:
                    original = namespace.GetItemFromID(reply_to_email_id)
                    draft = original.Reply()
                except Exception as exc:
                    raise OutlookBackendError(f"Could not create reply draft for '{reply_to_email_id}'.") from exc
                if to:
                    draft.To = "; ".join(to)
                if subject:
                    draft.Subject = subject
                existing_body = _safe_str(getattr(draft, "Body", ""))
                draft.Body = f"{body}\n\n{existing_body}" if existing_body else body
            else:
                draft = outlook.CreateItem(_OL_MAIL_ITEM)
                draft.To = "; ".join(to)
                draft.Subject = subject
                draft.Body = body

            if cc:
                draft.CC = "; ".join(cc)

            # SECURITY: Save as draft ONLY. Never call draft.Send().
            draft.Save()

            return DraftResult(
                id=_safe_str(getattr(draft, "EntryID", "")),
                subject=_safe_str(getattr(draft, "Subject", subject)),
                to=to,
                cc=cc or [],
                status="saved_as_draft",
            )
