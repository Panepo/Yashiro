"""Bounded read-only access to classic Outlook."""

from datetime import datetime, timezone
from typing import Iterable, TypedDict

import win32com.client


class EmailSummary(TypedDict):
    entry_id: str
    sender: str
    subject: str
    date: datetime


class FolderSummary(TypedDict):
    name: str
    entry_id: str
    store_id: str
    parent_entry_id: str | None


class EmailMetadata(TypedDict):
    message_id: str
    store_id: str
    sender: str
    sender_email: str
    recipients: list[str]
    subject: str
    received_time: datetime
    unread: bool
    attachment_count: int


class EmailDetails(TypedDict):
    message_id: str
    store_id: str
    sender: str
    sender_email: str
    recipients: list[str]
    subject: str
    received_time: datetime
    plain_text_body: str
    attachments: list[dict]
    truncated: bool


def _as_utc(value: datetime) -> datetime:
    if value.tzinfo is not None:
        return value.astimezone(timezone.utc)
    return value.replace(tzinfo=timezone.utc)


def _plain_datetime(value) -> datetime:
    if isinstance(value, datetime):
        return _as_utc(value)
    if isinstance(value, str):
        try:
            parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
            return _as_utc(parsed)
        except ValueError:
            pass
    raise ValueError("Invalid Outlook date")


class OutlookEmailReader:
    """Access the default Outlook Inbox on the thread that created this object.

    Entry IDs identify Outlook items in the Inbox's store; they can change when
    messages are moved to another store. COM errors are passed to the caller.
    """

    def __init__(self) -> None:
        outlook = win32com.client.Dispatch("Outlook.Application")
        self._namespace = outlook.GetNamespace("MAPI")
        self._inbox = self._namespace.GetDefaultFolder(6)

    def _folders(self, folder):
        yield folder
        for subfolder in folder.Folders:
            yield from self._folders(subfolder)

    def list_emails(self) -> list[EmailSummary]:
        """Return Inbox and subfolder mail summaries, newest received first."""
        summaries: list[EmailSummary] = []
        for folder in self._folders(self._inbox):
            items = folder.Items
            items.Sort("[ReceivedTime]", True)
            message = items.GetFirst()
            while message is not None:
                if message.Class == 43:
                    received_time = message.ReceivedTime
                    if received_time.tzinfo is not None:
                        received_time = received_time.replace(tzinfo=None).astimezone(timezone.utc)
                    summaries.append({
                        "entry_id": message.EntryID,
                        "sender": message.SenderName,
                        "subject": message.Subject,
                        "date": received_time,
                    })
                message = items.GetNext()
        summaries.sort(
            key=lambda email: (
                email["date"].replace(tzinfo=timezone.utc)
                if email["date"].tzinfo is None
                else email["date"].astimezone(timezone.utc)
            ),
            reverse=True,
        )
        return summaries

    def list_folders(self, parent_folder: str | None = None) -> list[FolderSummary]:
        """List the default Inbox hierarchy, optionally from a named/identified folder."""
        if parent_folder:
            parent = self._resolve_folder(parent_folder)
        else:
            parent = self._inbox

        folder_summaries: list[FolderSummary] = []
        for folder in self._folders(parent):
            folder_summaries.append({
                "name": str(getattr(folder, "Name", "")),
                "entry_id": str(getattr(folder, "EntryID", "") or ""),
                "store_id": str(getattr(folder, "StoreID", "") or getattr(parent, "StoreID", "") or ""),
                "parent_entry_id": None,
            })
        return folder_summaries

    def _resolve_folder(self, folder_id: str):
        folder_id = folder_id.strip()
        if not folder_id:
            return self._inbox
        for folder in self._folders(self._inbox):
            if folder_id in (
                str(getattr(folder, "EntryID", "") or ""),
                str(getattr(folder, "Name", "") or ""),
            ):
                return folder
        raise ValueError(f"Outlook folder was not found: {folder_id}")

    def search_emails(
        self,
        folder: str | None = None,
        date_start: str | datetime | None = None,
        date_end: str | datetime | None = None,
        sender: str | None = None,
        subject: str | None = None,
        unread: bool | None = None,
        page_size: int = 25,
        cursor: str | int | None = None,
    ) -> dict:
        """Search a folder with bounded pagination and metadata-only results."""
        if not isinstance(page_size, int) or isinstance(page_size, bool) or not 1 <= page_size <= 100:
            raise ValueError("page_size must be an integer between 1 and 100")
        start = _plain_datetime(date_start) if date_start else None
        end = _plain_datetime(date_end) if date_end else None
        if start and end and start > end:
            raise ValueError("date_start must be before or equal to date_end")
        try:
            offset = max(0, int(cursor)) if cursor not in (None, "") else 0
        except (TypeError, ValueError) as exc:
            raise ValueError("Invalid continuation cursor") from exc

        target = self._resolve_folder(folder) if folder else self._inbox
        items = target.Items
        items.Sort("[ReceivedTime]", True)
        messages: list[EmailMetadata] = []
        message = items.GetFirst()
        scanned = 0
        while message is not None:
            if getattr(message, "Class", None) == 43:
                received = getattr(message, "ReceivedTime", None)
                if not isinstance(received, datetime):
                    message = items.GetNext()
                    continue
                received_utc = _as_utc(received)
                sender_name = str(getattr(message, "SenderName", "") or "")
                subject_name = str(getattr(message, "Subject", "") or "")
                matches = (not start or received_utc >= start) and (not end or received_utc <= end)
                matches = matches and (not sender or sender.casefold() in sender_name.casefold())
                matches = matches and (not subject or subject.casefold() in subject_name.casefold())
                if unread is not None:
                    matches = matches and bool(getattr(message, "Unread", False)) == unread
                if matches:
                    if scanned >= offset:
                        recipients: list[str] = []
                        recipient_collection = getattr(message, "Recipients", None)
                        if recipient_collection is not None:
                            try:
                                recipient = recipient_collection.GetFirst()
                                while recipient is not None:
                                    name = str(getattr(recipient, "Name", "") or "")
                                    if name:
                                        recipients.append(name)
                                    recipient = recipient_collection.GetNext()
                            except Exception:
                                recipients = []
                        attachments = getattr(message, "Attachments", None)
                        attachment_count = 0
                        try:
                            attachment_count = len(attachments)
                        except Exception:
                            pass
                        messages.append({
                            "message_id": str(getattr(message, "EntryID", "") or ""),
                            "store_id": str(getattr(target, "StoreID", "") or getattr(self._inbox, "StoreID", "") or ""),
                            "sender": sender_name,
                            "sender_email": str(getattr(message, "SenderEmailAddress", "") or ""),
                            "recipients": recipients,
                            "subject": subject_name,
                            "received_time": received_utc,
                            "unread": bool(getattr(message, "Unread", False)),
                            "attachment_count": attachment_count,
                        })
                        scanned += 1
                        if len(messages) >= page_size:
                            break
                    else:
                        scanned += 1
            message = items.GetNext()

        next_cursor: str | None = None
        truncated = False
        if len(messages) >= page_size and message is not None:
            following = items.GetNext()
            truncated = following is not None
        if truncated:
            next_cursor = str(scanned)
        return {
            "messages": messages,
            "next_cursor": next_cursor,
            "truncated": truncated,
        }

    def get_email(self, message_id: str, store_id: str | None = None, body_limit: int = 12000) -> EmailDetails:
        """Return one plain-text email and attachment metadata; never return HTML."""
        if not isinstance(message_id, str) or not message_id.strip():
            raise ValueError("message_id is required")
        if not isinstance(body_limit, int) or isinstance(body_limit, bool) or not 1 <= body_limit <= 100000:
            raise ValueError("body_limit must be an integer between 1 and 100000")
        target_store = store_id or str(getattr(self._inbox, "StoreID", "") or "")
        message = self._namespace.GetItemFromID(message_id, target_store)
        if message.Class != 43:
            raise ValueError(f"Outlook item is not an email: {message_id}")

        recipients: list[str] = []
        recipient_collection = getattr(message, "Recipients", None)
        if recipient_collection is not None:
            recipient = recipient_collection.GetFirst()
            while recipient is not None:
                name = str(getattr(recipient, "Name", "") or "")
                if name:
                    recipients.append(name)
                recipient = recipient_collection.GetNext()

        attachments: list[dict] = []
        attachment_collection = getattr(message, "Attachments", None)
        if attachment_collection is not None:
            try:
                for index in range(1, attachment_collection.Count + 1):
                    attachment = attachment_collection.Item(index)
                    attachments.append({
                        "name": str(getattr(attachment, "FileName", "") or ""),
                        "size": getattr(attachment, "Size", None),
                    })
            except Exception:
                pass

        body = str(getattr(message, "Body", "") or "")
        truncated = len(body) > body_limit
        return {
            "message_id": message_id,
            "store_id": target_store,
            "sender": str(getattr(message, "SenderName", "") or ""),
            "sender_email": str(getattr(message, "SenderEmailAddress", "") or ""),
            "recipients": recipients,
            "subject": str(getattr(message, "Subject", "") or ""),
            "received_time": _as_utc(message.ReceivedTime),
            "plain_text_body": body[:body_limit],
            "attachments": attachments,
            "truncated": truncated,
        }

    def read_email(self, entry_id: str) -> str:
        """Return the plain-text body for an item ID from this Inbox's store.

        Attachments and HTML formatting are not included. Missing items and COM
        failures raise Outlook errors; a non-mail item raises ValueError.
        """
        message = self._namespace.GetItemFromID(entry_id, self._inbox.StoreID)
        if message.Class != 43:
            raise ValueError(f"Outlook item is not an email: {entry_id}")
        return message.Body

