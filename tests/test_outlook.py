from datetime import datetime
from types import SimpleNamespace
from unittest.mock import Mock, patch

import pytest

pytest.importorskip("win32com.client")

from app.core.outlook import OutlookEmailReader


@pytest.fixture
def outlook():
    namespace = Mock()
    inbox = namespace.GetDefaultFolder.return_value
    inbox.StoreID = "store-id"
    with patch("app.core.outlook.win32com.client.Dispatch") as dispatch:
        dispatch.return_value.GetNamespace.return_value = namespace
        reader = OutlookEmailReader()
    dispatch.assert_called_once_with("Outlook.Application")
    dispatch.return_value.GetNamespace.assert_called_once_with("MAPI")
    namespace.GetDefaultFolder.assert_called_once_with(6)
    return reader, namespace, inbox


def test_list_emails_skips_non_mail_items(outlook):
    reader, _, inbox = outlook
    received = datetime(2026, 12, 21, 12, 0)
    message = SimpleNamespace(
        Class=43, EntryID="entry-id", SenderName="Sender",
        Subject="Subject", ReceivedTime=received,
    )
    items = inbox.Items
    items.GetFirst.return_value = SimpleNamespace(Class=26)
    items.GetNext.side_effect = [message, None]

    assert reader.list_emails() == [{
        "entry_id": "entry-id", "sender": "Sender",
        "subject": "Subject", "date": received,
    }]
    items.Sort.assert_called_once_with("[ReceivedTime]", True)


def test_list_emails_empty_inbox(outlook):
    reader, _, inbox = outlook
    inbox.Items.GetFirst.return_value = None

    assert reader.list_emails() == []


def test_read_email_uses_store_and_returns_full_body(outlook):
    reader, namespace, _ = outlook
    namespace.GetItemFromID.return_value = SimpleNamespace(
        Class=43, Body="First line\nSecond line",
    )

    assert reader.read_email("entry-id") == "First line\nSecond line"
    namespace.GetItemFromID.assert_called_once_with("entry-id", "store-id")


def test_read_email_rejects_non_mail_and_propagates_errors(outlook):
    reader, namespace, _ = outlook
    namespace.GetItemFromID.return_value = SimpleNamespace(Class=26)
    with pytest.raises(ValueError, match="not an email"):
        reader.read_email("non-mail-id")

    namespace.GetItemFromID.side_effect = RuntimeError("item not found")
    with pytest.raises(RuntimeError, match="item not found"):
        reader.read_email("missing-id")
