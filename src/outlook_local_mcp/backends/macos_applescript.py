"""macOS local Outlook backend using JXA (osascript -l JavaScript).

Requirements:
- macOS with Legacy (Classic) Microsoft Outlook for Mac installed and running.
  (New Outlook for Mac does not support AppleScript/JXA.)
- Automation permission granted for your terminal/MCP host to control Microsoft Outlook.
- Zero network calls: talks solely to local Microsoft Outlook via osascript.
- All user inputs are passed as a JSON CLI argument (never interpolated into code).
"""

from __future__ import annotations

import json
import subprocess
from typing import Any

from ..config import SecurityConfig
from ..models import AttachmentInfo, DraftResult, EmailDetail, EmailSummary, FolderInfo
from . import OutlookBackendError

_OSASCRIPT_TIMEOUT_SECONDS = 30

_JXA_LIST_FOLDERS = r"""
function run(argv) {
  const app = Application("Microsoft Outlook");
  const folders = app.mailFolders();
  const out = [];
  for (let i = 0; i < folders.length; i++) {
    try {
      const f = folders[i];
      out.push({
        id: String(f.id()),
        name: String(f.name()),
        total_count: Number(f.messages().length),
        unread_count: Number(f.unreadCount())
      });
    } catch (e) {}
  }
  return JSON.stringify(out);
}
"""

_JXA_SEARCH_EMAILS = r"""
function run(argv) {
  const params = JSON.parse(argv[0]);
  const app = Application("Microsoft Outlook");
  const cutoffMs = Date.now() - (params.days * 86400 * 1000);
  const queryLower = params.query ? params.query.toLowerCase() : null;
  const senderLower = params.sender ? params.sender.toLowerCase() : null;
  const targetFolder = params.folder ? params.folder.toLowerCase() : null;
  const allowed = params.allowed_folders || [];
  const excluded = params.excluded_folders || [];

  function folderPermitted(name) {
    const lower = name.toLowerCase();
    if (allowed.length > 0) return allowed.indexOf(lower) !== -1;
    return excluded.indexOf(lower) === -1;
  }

  let folders = [];
  if (targetFolder) {
    const all = app.mailFolders();
    for (let i = 0; i < all.length; i++) {
      try {
        if (String(all[i].name()).toLowerCase() === targetFolder) {
          folders.push(all[i]);
        }
      } catch (e) {}
    }
  } else {
    folders = [app.inbox()];
  }

  const results = [];
  const maxScan = 1000;

  for (let fi = 0; fi < folders.length; fi++) {
    const f = folders[fi];
    let fname = "";
    try { fname = String(f.name()); } catch (e) { continue; }
    if (!folderPermitted(fname)) continue;

    let msgs = [];
    try { msgs = f.messages(); } catch (e) { continue; }

    let scanned = 0;
    for (let i = msgs.length - 1; i >= 0 && results.length < params.limit && scanned < maxScan; i--) {
      scanned++;
      try {
        const m = msgs[i];
        const received = m.timeReceived();
        if (received && received.getTime() < cutoffMs) continue;

        const isRead = Boolean(m.isRead());
        if (params.unread_only && isRead) continue;

        const senderObj = m.sender() || {};
        const senderName = String(senderObj.name || "");
        const senderEmail = String(senderObj.address || "");
        if (senderLower) {
          if (senderName.toLowerCase().indexOf(senderLower) === -1 &&
              senderEmail.toLowerCase().indexOf(senderLower) === -1) {
            continue;
          }
        }

        const subject = String(m.subject() || "");
        let plain = "";
        try { plain = String(m.plainTextContent() || ""); } catch (e) {}

        if (queryLower) {
          const hay = (subject + "\n" + senderName + "\n" + senderEmail + "\n" + plain.slice(0, 1000)).toLowerCase();
          if (hay.indexOf(queryLower) === -1) continue;
        }

        let hasAtt = false;
        try { hasAtt = m.attachments().length > 0; } catch (e) {}

        results.push({
          id: String(m.id()),
          subject: subject,
          sender_name: senderName,
          sender_email: senderEmail,
          received_at: received ? received.toISOString() : "",
          folder: fname,
          is_read: isRead,
          has_attachments: hasAtt,
          snippet: plain.slice(0, params.snippet_chars)
        });
      } catch (e) {}
    }
  }
  return JSON.stringify(results);
}
"""

_JXA_GET_EMAIL = r"""
function run(argv) {
  const params = JSON.parse(argv[0]);
  const app = Application("Microsoft Outlook");
  const m = app.messages.byId(Number(params.email_id));
  if (!m.exists()) {
    return JSON.stringify({ error: "not_found" });
  }
  const senderObj = m.sender() || {};
  let folderName = "";
  try { folderName = String(m.folder().name()); } catch (e) {}

  const toList = [];
  try {
    const recs = m.toRecipients();
    for (let i = 0; i < recs.length; i++) {
      const addr = recs[i].emailAddress();
      toList.push(String(addr.address || addr.name || ""));
    }
  } catch (e) {}

  const ccList = [];
  try {
    const recs = m.ccRecipients();
    for (let i = 0; i < recs.length; i++) {
      const addr = recs[i].emailAddress();
      ccList.push(String(addr.address || addr.name || ""));
    }
  } catch (e) {}

  const attachments = [];
  try {
    const atts = m.attachments();
    for (let i = 0; i < atts.length; i++) {
      attachments.push({
        name: String(atts[i].name() || ""),
        size_bytes: Number(atts[i].fileSize() || 0),
        content_type: String(atts[i].contentType() || "")
      });
    }
  } catch (e) {}

  let bodyText = "";
  try { bodyText = String(m.plainTextContent() || ""); } catch (e) {}
  let bodyHtml = "";
  try { bodyHtml = String(m.content() || ""); } catch (e) {}

  const received = m.timeReceived();
  return JSON.stringify({
    id: String(m.id()),
    subject: String(m.subject() || ""),
    sender_name: String(senderObj.name || ""),
    sender_email: String(senderObj.address || ""),
    to: toList,
    cc: ccList,
    received_at: received ? received.toISOString() : "",
    folder: folderName,
    is_read: Boolean(m.isRead()),
    body_text: bodyText,
    body_html: bodyHtml,
    attachments: attachments
  });
}
"""

_JXA_CREATE_DRAFT = r"""
function run(argv) {
  const params = JSON.parse(argv[0]);
  const app = Application("Microsoft Outlook");
  const msg = app.OutgoingMessage({
    subject: params.subject,
    plainTextContent: params.body
  });
  app.outgoingMessages.push(msg);

  for (let i = 0; i < params.to.length; i++) {
    msg.toRecipients.push(app.ToRecipient({ emailAddress: { address: params.to[i] } }));
  }
  for (let i = 0; i < params.cc.length; i++) {
    msg.ccRecipients.push(app.CcRecipient({ emailAddress: { address: params.cc[i] } }));
  }
  // SECURITY: Never call msg.send() — keep strictly as draft.
  return JSON.stringify({
    id: String(msg.id()),
    subject: params.subject,
    to: params.to,
    cc: params.cc,
    status: "saved_as_draft"
  });
}
"""


class MacOSAppleScriptBackend:
    """Local Outlook JXA backend for macOS Legacy Outlook."""

    def __init__(self, config: SecurityConfig) -> None:
        self._config = config

    def _run_jxa(self, script: str, payload: dict[str, Any] | None = None) -> Any:
        cmd = ["osascript", "-l", "JavaScript", "-"]
        if payload is not None:
            cmd.append(json.dumps(payload, ensure_ascii=False))

        try:
            proc = subprocess.run(
                cmd,
                input=script,
                text=True,
                capture_output=True,
                timeout=_OSASCRIPT_TIMEOUT_SECONDS,
                check=False,
            )
        except FileNotFoundError as exc:
            raise OutlookBackendError("osascript not found (expected macOS).") from exc
        except subprocess.TimeoutExpired as exc:
            raise OutlookBackendError(
                f"Outlook JXA query timed out after {_OSASCRIPT_TIMEOUT_SECONDS}s."
            ) from exc

        if proc.returncode != 0:
            err = proc.stderr.strip() or "Unknown osascript error"
            raise OutlookBackendError(
                "Could not query Microsoft Outlook on macOS via JXA. "
                "Ensure Legacy Outlook is running and Automation permission is granted. "
                f"Details: {err}"
            )

        output = proc.stdout.strip()
        if not output:
            return []
        try:
            return json.loads(output)
        except json.JSONDecodeError as exc:
            raise OutlookBackendError(f"Unexpected non-JSON response from Outlook JXA: {output[:200]}") from exc

    def list_folders(self) -> list[FolderInfo]:
        raw = self._run_jxa(_JXA_LIST_FOLDERS)
        folders: list[FolderInfo] = []
        for item in raw:
            name = str(item.get("name", ""))
            if not self._config.is_folder_permitted(name):
                continue
            folders.append(
                FolderInfo(
                    id=str(item.get("id", "")),
                    name=name,
                    path=name,
                    total_count=int(item.get("total_count", 0)),
                    unread_count=int(item.get("unread_count", 0)),
                )
            )
        return folders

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
        if folder and not self._config.is_folder_permitted(folder):
            raise OutlookBackendError(f"Access to folder '{folder}' is blocked by security policy.")

        raw = self._run_jxa(
            _JXA_SEARCH_EMAILS,
            {
                "query": query,
                "folder": folder,
                "sender": sender,
                "days": days,
                "unread_only": unread_only,
                "limit": limit,
                "snippet_chars": self._config.snippet_chars,
                "allowed_folders": sorted(self._config.allowed_folders),
                "excluded_folders": sorted(self._config.excluded_folders),
            },
        )
        return [
            EmailSummary(
                id=str(item.get("id", "")),
                subject=str(item.get("subject", "")),
                sender_name=str(item.get("sender_name", "")),
                sender_email=str(item.get("sender_email", "")),
                received_at=str(item.get("received_at", "")),
                folder=str(item.get("folder", "")),
                is_read=bool(item.get("is_read", False)),
                has_attachments=bool(item.get("has_attachments", False)),
                snippet=str(item.get("snippet", "")),
            )
            for item in raw[:limit]
        ]

    def get_email(self, email_id: str) -> EmailDetail:
        if not email_id.isdigit():
            raise OutlookBackendError("On macOS Outlook, email_id must be a numeric message ID.")

        raw = self._run_jxa(_JXA_GET_EMAIL, {"email_id": email_id})
        if isinstance(raw, dict) and raw.get("error") == "not_found":
            raise OutlookBackendError(f"Email not found for id '{email_id}'.")

        folder_name = str(raw.get("folder", ""))
        if folder_name and not self._config.is_folder_permitted(folder_name):
            raise OutlookBackendError(f"Access to folder '{folder_name}' is blocked by security policy.")

        attachments = [
            AttachmentInfo(
                name=str(att.get("name", "")),
                size_bytes=int(att.get("size_bytes", 0)),
                content_type=str(att.get("content_type", "")),
            )
            for att in raw.get("attachments", [])
        ]
        return EmailDetail(
            id=str(raw.get("id", email_id)),
            subject=str(raw.get("subject", "")),
            sender_name=str(raw.get("sender_name", "")),
            sender_email=str(raw.get("sender_email", "")),
            to=[str(x) for x in raw.get("to", [])],
            cc=[str(x) for x in raw.get("cc", [])],
            received_at=str(raw.get("received_at", "")),
            folder=folder_name,
            is_read=bool(raw.get("is_read", False)),
            body_text=str(raw.get("body_text", "")),
            body_html=str(raw.get("body_html", "")),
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
        raw = self._run_jxa(
            _JXA_CREATE_DRAFT,
            {
                "to": to,
                "cc": cc or [],
                "subject": subject,
                "body": body,
            },
        )
        return DraftResult(
            id=str(raw.get("id", "")),
            subject=str(raw.get("subject", subject)),
            to=list(raw.get("to", to)),
            cc=list(raw.get("cc", cc or [])),
            status="saved_as_draft",
        )
