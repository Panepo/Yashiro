from types import SimpleNamespace

import pytest

from app.core.outlook_tools import OutlookTools


def test_outlook_tools_validate_arguments():
    tools = OutlookTools(reader_factory=lambda: SimpleNamespace(
        list_folders=lambda parent: [{"name": "Inbox", "entry_id": "inbox", "store_id": "store", "parent_entry_id": None}],
        search_emails=lambda **kwargs: {"messages": [], "next_cursor": None, "truncated": False},
        get_email=lambda *args: {"message_id": args[0], "store_id": args[1], "truncated": False},
    ))

    assert tools.list_folders({"parent_folder": "Inbox"})["folders"][0]["name"] == "Inbox"
    assert tools.search_emails({"page_size": 10})["truncated"] is False
    assert tools.get_email({"message_id": "entry", "store_id": "store"})["message_id"] == "entry"

    with pytest.raises(ValueError, match="unread must be a boolean"):
        tools.search_emails({"unread": "yes"})


def test_search_filters_metadata_without_losing_pagination():
    messages = [
        {"sender": "Notices", "sender_email": "NEWSLETTER@example.com", "subject": "News"},
        {"sender": "Alice", "sender_email": "alice@example.com", "subject": "Release"},
        {"sender": "Bob", "sender_email": "bob@example.com", "subject": "Automatic Reply: update"},
        {"sender": "Carol", "sender_email": "carol@example.com", "subject": "驗證碼"},
    ]
    tools = OutlookTools(reader_factory=lambda: SimpleNamespace(
        search_emails=lambda **kwargs: {"messages": messages, "next_cursor": "4", "truncated": True},
    ))

    result = tools.search_emails({"subject": "update"})

    assert result["messages"] == [messages[1]]
    assert result["filtered_count"] == 3
    assert result["next_cursor"] == "4"
    assert result["truncated"] is True


@pytest.mark.parametrize("email", [
    {"sender": "Marketing", "subject": "Update", "plain_text_body": "A useful long body", "truncated": False},
    {"sender": "Alice", "subject": "Your OTP", "plain_text_body": "A useful long body", "truncated": False},
    {"sender": "Alice", "subject": "Update", "plain_text_body": "Thanks", "truncated": False},
])
def test_get_email_rejects_filtered_messages(email):
    tools = OutlookTools(reader_factory=lambda: SimpleNamespace(get_email=lambda *args: email))

    result = tools.get_email({"message_id": "entry"})

    assert result["error"] == "filtered_email"
    assert "plain_text_body" not in result


def test_get_email_keeps_truncated_short_body():
    email = {"sender": "Alice", "subject": "Update", "plain_text_body": "Short", "truncated": True}
    tools = OutlookTools(reader_factory=lambda: SimpleNamespace(get_email=lambda *args: email))

    assert tools.get_email({"message_id": "entry", "body_limit": 5}) == email
