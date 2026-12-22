"""Read messages from the default Inbox in classic Outlook."""

from datetime import datetime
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

    def list_emails(self) -> list[EmailSummary]:
        """Return Inbox mail summaries, newest received first."""
        items = self._inbox.Items
        items.Sort("[ReceivedTime]", True)
        summaries: list[EmailSummary] = []
        message = items.GetFirst()
        while message is not None:
            if message.Class == 43:
                summaries.append({
                    "entry_id": message.EntryID,
                    "sender": message.SenderName,
                    "subject": message.Subject,
                    "date": message.ReceivedTime,
                })
            message = items.GetNext()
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
