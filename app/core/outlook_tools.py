"""Validated read-only Outlook tool service for the agent."""

from datetime import datetime
from typing import Callable

from app.core.outlook import OutlookEmailReader


IGNORE_SENDERS = ("noreply", "no-reply", "newsletter", "marketing", "donotreply")
IGNORE_SUBJECTS = (
    "電子報", "優惠", "促銷", "驗證碼", "otp", "自動回覆", "automatic reply", "out of office",
)


def _filtered_metadata(email: dict) -> bool:
    sender = f"{email.get('sender', '')} {email.get('sender_email', '')}".casefold()
    subject = str(email.get("subject", "") or "").casefold()
    return any(term in sender for term in IGNORE_SENDERS) or any(term in subject for term in IGNORE_SUBJECTS)


def _serialize(value):
    if isinstance(value, datetime):
        return value.astimezone(__import__("datetime").timezone.utc).isoformat()
    if isinstance(value, dict):
        return {key: _serialize(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [_serialize(item) for item in value]
    return value


class OutlookTools:
    """Expose one Outlook operation per tool."""

    def __init__(self, reader_factory: Callable[[], OutlookEmailReader] | None = None) -> None:
        self.reader_factory = reader_factory or OutlookEmailReader

    def list_folders(self, arguments: dict | None = None, parent_folder: str | None = None) -> dict:
        arguments = arguments or {}
        parent = arguments.get("parent_folder", parent_folder)
        if parent is not None and not isinstance(parent, str):
            raise ValueError("parent_folder must be a string")
        return {"folders": _serialize(self.reader_factory().list_folders(parent))}

    def search_emails(self, arguments: dict | None = None, **kwargs) -> dict:
        arguments = dict(arguments or {})
        arguments.update({key: value for key, value in kwargs.items() if value is not None})
        for name in ("folder", "sender", "subject", "cursor"):
            if arguments.get(name) is not None and not isinstance(arguments[name], str):
                raise ValueError(f"{name} must be a string")
        unread = arguments.get("unread")
        if unread is not None and not isinstance(unread, bool):
            raise ValueError("unread must be a boolean")
        page_size = arguments.get("page_size", 25)
        if not isinstance(page_size, int) or isinstance(page_size, bool):
            raise ValueError("page_size must be an integer")
        result = self.reader_factory().search_emails(
            folder=arguments.get("folder"),
            date_start=arguments.get("date_start"),
            date_end=arguments.get("date_end"),
            sender=arguments.get("sender"),
            subject=arguments.get("subject"),
            unread=unread,
            page_size=page_size,
            cursor=arguments.get("cursor"),
        )
        messages = result["messages"]
        result["messages"] = [message for message in messages if not _filtered_metadata(message)]
        result["filtered_count"] = len(messages) - len(result["messages"])
        return _serialize(result)

    def get_email(self, arguments: dict | None = None, **kwargs) -> dict:
        arguments = dict(arguments or {})
        arguments.update({key: value for key, value in kwargs.items() if value is not None})
        message_id = arguments.get("message_id") or arguments.get("entry_id")
        store_id = arguments.get("store_id")
        body_limit = arguments.get("body_limit", 12000)
        if not isinstance(message_id, str):
            raise ValueError("message_id is required")
        if store_id is not None and not isinstance(store_id, str):
            raise ValueError("store_id must be a string")
        if not isinstance(body_limit, int) or isinstance(body_limit, bool):
            raise ValueError("body_limit must be an integer")
        result = self.reader_factory().get_email(message_id, store_id, body_limit)
        if _filtered_metadata(result) or (
            "plain_text_body" in result
            and not result.get("truncated")
            and len(result["plain_text_body"].strip()) < 10
        ):
            return {"error": "filtered_email", "message": "Email excluded by preprocessing rules."}
        return _serialize(result)
