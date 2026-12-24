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
    inbox.Name = "Inbox"
    inbox.EntryID = "inbox-entry"
    inbox.StoreID = "store-id"
    inbox.Folders = []
    namespace.Stores = [SimpleNamespace(GetRootFolder=lambda: inbox)]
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


def test_list_folders_is_bounded_to_requested_hierarchy(outlook):
    reader, _, inbox = outlook
    inbox.Name = "Inbox"
    inbox.EntryID = "inbox-entry"
    child = Mock(Name="Projects", EntryID="projects-entry", StoreID="store-id")
    child.Folders = []
    inbox.Folders = [child]

    folders = reader.list_folders()

    assert [folder["name"] for folder in folders] == ["Inbox", "Projects"]
    assert folders[1]["entry_id"] == "projects-entry"


def test_list_and_search_folders_in_attached_local_store(outlook):
    reader, namespace, inbox = outlook
    project = Mock(Name="Project_GetacVoice", EntryID="project-id", StoreID="local-store")
    project.Folders = []
    local_root = Mock(Name="local", EntryID="local-root", StoreID="local-store")
    local_root.Folders = [project]
    namespace.Stores.append(SimpleNamespace(GetRootFolder=lambda: local_root))
    project.Items.GetFirst.return_value = SimpleNamespace(
        Class=43, EntryID="local-message", SenderName="Alice",
        Subject="Project update", ReceivedTime=datetime(2026, 12, 22),
        Recipients=None, Attachments=None,
    )
    project.Items.GetNext.return_value = None

    folders = reader.list_folders()
    assert [folder["path"] for folder in folders] == [
        "Inbox", "local", "local\\Project_GetacVoice",
    ]
    assert reader.list_folders("local")[1]["path"] == "local\\Project_GetacVoice"
    result = reader.search_emails(folder="local\\Project_GetacVoice")
    assert result["messages"][0]["message_id"] == "local-message"
    assert result["messages"][0]["store_id"] == "local-store"
    inbox.Items.GetFirst.assert_not_called()

    namespace.GetItemFromID.return_value = SimpleNamespace(
        Class=43, Body="Project message body", ReceivedTime=datetime(2026, 12, 22),
        Recipients=None, Attachments=None,
    )
    assert reader.get_email("local-message", result["messages"][0]["store_id"], body_limit=100)["plain_text_body"] == "Project message body"
    namespace.GetItemFromID.assert_called_once_with("local-message", "local-store")


def test_duplicate_folder_names_require_a_full_path(outlook):
    reader, namespace, inbox = outlook
    inbox.Folders = [Mock(Name="Projects", EntryID="inbox-projects", StoreID="store-id", Folders=[])]
    local_project = Mock(Name="Projects", EntryID="local-projects", StoreID="local-store", Folders=[])
    local_root = Mock(Name="local", EntryID="local-root", StoreID="local-store", Folders=[local_project])
    namespace.Stores.append(SimpleNamespace(GetRootFolder=lambda: local_root))

    with pytest.raises(ValueError, match="ambiguous"):
        reader.list_folders("Projects")
    assert reader.list_folders("local\\Projects")[0]["entry_id"] == "local-projects"
    assert reader.list_folders("inbox-projects")[0]["path"] == "Inbox\\Projects"


def test_search_emails_applies_filters_and_pagination(outlook):
    reader, _, inbox = outlook
    inbox.StoreID = "store-id"
    first = SimpleNamespace(
        Class=43,
        EntryID="one",
        SenderName="Alice",
        SenderEmailAddress="alice@example.com",
        Subject="Release",
        ReceivedTime=datetime(2026, 12, 22, 10, 0),
        Unread=True,
        Recipients=SimpleNamespace(
            Count=2,
            Item=lambda index: [SimpleNamespace(Name="Alice"), SimpleNamespace(Name="Bob")][index - 1],
        ),
        Attachments=None,
    )
    second = SimpleNamespace(
        Class=43,
        EntryID="two",
        SenderName="Bob",
        Subject="Planning",
        ReceivedTime=datetime(2026, 12, 21, 10, 0),
        Unread=False,
        Recipients=None,
        Attachments=None,
    )
    items = inbox.Items
    items.GetFirst.return_value = first
    items.GetNext.side_effect = [second, None]

    result = reader.search_emails(sender="Alice", page_size=1)

    assert [message["message_id"] for message in result["messages"]] == ["one"]
    assert result["messages"][0]["sender_email"] == "alice@example.com"
    assert result["messages"][0]["recipients"] == ["Alice", "Bob"]
    assert result["truncated"] is True
    assert result["next_cursor"] == "1"


def test_get_email_returns_plain_body_and_attachment_metadata(outlook):
    reader, namespace, _ = outlook
    recipient_collection = SimpleNamespace(
        Count=2,
        Item=lambda index: [SimpleNamespace(Name="Alice"), SimpleNamespace(Name="Bob")][index - 1],
    )
    attachment_collection = Mock(Count=1)
    attachment_collection.Item.return_value = SimpleNamespace(FileName="brief.txt", Size=12)
    namespace.GetItemFromID.return_value = SimpleNamespace(
        Class=43,
        SenderName="Alice",
        SenderEmailAddress="alice@example.com",
        Recipients=recipient_collection,
        Subject="Release",
        ReceivedTime=datetime(2026, 12, 22, 10, 0),
        Attachments=attachment_collection,
        Body="A release update",
    )

    result = reader.get_email("entry-id", "store-id", body_limit=100)

    assert result["recipients"] == ["Alice", "Bob"]
    assert result["sender_email"] == "alice@example.com"
    assert result["attachments"] == [{"name": "brief.txt", "size": 12}]
    assert result["plain_text_body"] == "A release update"


