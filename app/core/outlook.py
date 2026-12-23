"""Read messages from the default Inbox in classic Outlook."""

from datetime import datetime, timezone
from typing import TypedDict

import win32com.client


class EmailSummary(TypedDict):
    entry_id: str
    sender: str
    subject: str
    date: datetime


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

    def read_email(self, entry_id: str) -> str:
        """Return the plain-text body for an item ID from this Inbox's store.

        Attachments and HTML formatting are not included. Missing items and COM
        failures raise Outlook errors; a non-mail item raises ValueError.
        """
        message = self._namespace.GetItemFromID(entry_id, self._inbox.StoreID)
        if message.Class != 43:
            raise ValueError(f"Outlook item is not an email: {entry_id}")
        return message.Body

    def move_to_trash(self, entry_id: str) -> None:
        """Move an email from the Inbox to the Deleted Items folder."""
        message = self._namespace.GetItemFromID(entry_id, self._inbox.StoreID)
        if message.Class != 43:
            raise ValueError(f"Outlook item is not an email: {entry_id}")
        trash = self._namespace.GetDefaultFolder(3)
        message.Move(trash)
