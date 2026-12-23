from datetime import datetime
from types import SimpleNamespace
from unittest.mock import Mock, call, patch

import pytest

pytest.importorskip("win32com.client")

from app.core.outlook import OutlookEmailReader


@pytest.fixture
def outlook():
    namespace = Mock()
    inbox = namespace.GetDefaultFolder.return_value
    inbox.StoreID = "store-id"
    inbox.Folders = []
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


def test_list_emails_includes_nested_subfolders_newest_first(outlook):
    reader, _, inbox = outlook
    first = datetime(2026, 12, 21, 12, 0)
    second = datetime(2026, 12, 22, 12, 0)
    third = datetime(2026, 12, 23, 12, 0)
    folder = Mock()
    nested = Mock()
    folder.Folders = [nested]
    nested.Folders = []
    inbox.Folders = [folder]
    inbox_message = SimpleNamespace(
        Class=43, EntryID="inbox-id", SenderName="Inbox",
        Subject="Inbox subject", ReceivedTime=first,
    )
    folder_message = SimpleNamespace(
        Class=43, EntryID="folder-id", SenderName="Folder",
        Subject="Folder subject", ReceivedTime=third,
    )
    nested_message = SimpleNamespace(
        Class=43, EntryID="nested-id", SenderName="Nested",
        Subject="Nested subject", ReceivedTime=second,
    )
    inbox.Items.GetFirst.return_value = inbox_message
    inbox.Items.GetNext.return_value = None
    folder.Items.GetFirst.return_value = folder_message
    folder.Items.GetNext.return_value = None
    nested.Items.GetFirst.return_value = nested_message
    nested.Items.GetNext.return_value = None

    assert [
        email["entry_id"] for email in reader.list_emails()
    ] == ["folder-id", "nested-id", "inbox-id"]
    inbox.Items.Sort.assert_called_once_with("[ReceivedTime]", True)
    folder.Items.Sort.assert_called_once_with("[ReceivedTime]", True)
    nested.Items.Sort.assert_called_once_with("[ReceivedTime]", True)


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


def test_move_to_trash_moves_mail_to_deleted_items(outlook):
    reader, namespace, _ = outlook
    message = Mock(Class=43)
    namespace.GetItemFromID.return_value = message
    trash = namespace.GetDefaultFolder.return_value

    reader.move_to_trash("entry-id")

    namespace.GetItemFromID.assert_called_once_with("entry-id", "store-id")
    assert call(3) in namespace.GetDefaultFolder.call_args_list
    message.Move.assert_called_once_with(trash)


def test_move_to_trash_rejects_non_mail(outlook):
    reader, namespace, _ = outlook
    namespace.GetItemFromID.return_value = SimpleNamespace(Class=26)

    with pytest.raises(ValueError, match="not an email"):
        reader.move_to_trash("non-mail-id")
