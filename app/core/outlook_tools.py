"""Validated read-only Outlook tool service for the agent."""

from datetime import datetime
from typing import Callable

from app.core.outlook import OutlookEmailReader


IGNORE_SENDERS = ("noreply", "no-reply", "newsletter", "marketing", "donotreply")
IGNORE_SUBJECTS = (
    "電子報", "優惠", "促銷", "驗證碼", "otp", "自動回覆", "automatic reply", "out of office",
)
IGNORE_MESSAGE_IDS = frozenset({
    (
        "0000000070FCD61ED0B2B648975A7CEF6B1A8D1C07001AFBF26929353641999BA40AD08F7686000001FB19C10000888B75C086ECF547B147F4C82E2D770C0003574F5F800000"
    ).casefold(),
})


def _ignored_message_id(message_id: str) -> bool:
    return message_id.casefold() in IGNORE_MESSAGE_IDS


def _filtered_metadata(email: dict) -> bool:
    sender = f"{email.get('sender', '')} {email.get('sender_email', '')}".casefold()
    subject = str(email.get("subject", "") or "").casefold()
    message_id = str(email.get("message_id", "") or "")
    return (
        _ignored_message_id(message_id)
        or any(term in sender for term in IGNORE_SENDERS)
        or any(term in subject for term in IGNORE_SUBJECTS)
    )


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
        self._email_references: dict[str, tuple[str, str | None]] = {}
        self._next_email_reference = 1

    def _create_email_reference(self, message: dict) -> str:
        reference = f"email-{self._next_email_reference}"
        self._next_email_reference += 1
        message_id = str(message.get("message_id", "") or "")
        store_id = str(message.get("store_id", "") or "") or None
        self._email_references[reference] = (message_id, store_id)
        return reference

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
        visible_messages = []
        filtered_count = 0
        for message in messages:
            if _filtered_metadata(message):
                filtered_count += 1
                continue
            visible = dict(message)
            reference = self._create_email_reference(message)
            visible.pop("message_id", None)
            visible.pop("store_id", None)
            visible["reference"] = reference
            visible_messages.append(visible)
        result["messages"] = visible_messages
        result["filtered_count"] = filtered_count
        return _serialize(result)

    def get_email(self, arguments: dict | None = None, **kwargs) -> dict:
        arguments = dict(arguments or {})
        arguments.update({key: value for key, value in kwargs.items() if value is not None})
        reference = arguments.get("reference")
        message_id = arguments.get("message_id") or arguments.get("entry_id")
        store_id = arguments.get("store_id")
        if reference is not None:
            if not isinstance(reference, str):
                raise ValueError("reference must be a string")
            resolved = self._email_references.get(reference)
            if resolved is None:
                raise ValueError("Unknown email reference")
            message_id, store_id = resolved
        body_limit = arguments.get("body_limit", 128000)
        if not isinstance(message_id, str):
            raise ValueError("message_id is required")
        if store_id is not None and not isinstance(store_id, str):
            raise ValueError("store_id must be a string")
        if not isinstance(body_limit, int) or isinstance(body_limit, bool):
            raise ValueError("body_limit must be an integer")
        if _ignored_message_id(message_id):
            return {"error": "filtered_email", "message": "Email excluded by preprocessing rules."}
        result = self.reader_factory().get_email(message_id, store_id, body_limit)
        if _filtered_metadata(result) or (
            "plain_text_body" in result
            and not result.get("truncated")
            and len(result["plain_text_body"].strip()) < 10
        ):
            return {"error": "filtered_email", "message": "Email excluded by preprocessing rules."}
        visible = dict(result)
        visible.pop("message_id", None)
        visible.pop("store_id", None)
        if reference is not None:
            visible["reference"] = reference
        return _serialize(visible)
