from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any


@dataclass
class ConnectionStatus:
    ok: bool
    connector_type: str
    message: str = ""
    detected_emails: list[str] = field(default_factory=list)
    detected_domains: list[str] = field(default_factory=list)
    details: dict[str, Any] = field(default_factory=dict)


@dataclass
class MailFolderInfo:
    store_id: str
    store_name: str
    folder_id: str
    folder_path: str
    folder_role: str  # "inbox" | "sent" | "archive" | "other"
    item_count: int = 0


@dataclass
class RawAttachmentMeta:
    att_index: int
    filename: str
    ext: str
    size_bytes: int = 0
    content_id: str = ""
    is_inline_noise: bool = False


@dataclass
class RawMailHeader:
    message_uid: str
    connector_type: str
    store_id: str
    folder_id: str
    entry_id: str
    internet_msg_id: str
    in_reply_to: str
    conversation_topic: str
    subject: str
    sender_name: str
    sender_email: str
    to_recipients: list[dict[str, str]] = field(default_factory=list)
    cc_recipients: list[dict[str, str]] = field(default_factory=list)
    received_at_iso: str = ""
    is_unread: bool = False
    importance: int = 1
    has_attachments: bool = False
    preview_text: str = ""
    raw_meta: dict[str, Any] = field(default_factory=dict)


@dataclass
class RawMailDetail:
    header: RawMailHeader
    body_text: str = ""
    body_html: str = ""
    body_status: str = "hydrated"  # "preview_only" | "hydrated" | "oom_guarded"
    attachments: list[RawAttachmentMeta] = field(default_factory=list)


@dataclass
class ExtractedTaskSpec:
    title: str
    task_type: str = "todo"  # "todo" | "appointment" | "reply_sla" | "followup"
    priority: str = "normal"  # "urgent" | "high" | "normal" | "low"
    due_at_iso: str = ""
    remind_before_minutes: int = 30
    evidence: str = ""


@dataclass
class AnalysisResult:
    summary: str
    category: str = "customer_request"
    priority: str = "normal"
    needs_user_reply: bool = False
    expects_their_reply: bool = False
    extracted_po_or_refs: list[str] = field(default_factory=list)
    tasks: list[ExtractedTaskSpec] = field(default_factory=list)
    suggested_reply: str = ""
    source: str = "offline_rule"  # "ai" | "offline_rule"


@dataclass
class BatchExportReport:
    ok: bool
    saved_files: list[str] = field(default_factory=list)
    skipped_items: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    target_dir: str = ""
