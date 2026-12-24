from types import SimpleNamespace

import pytest

from app.core.outlook_tools import IGNORE_MESSAGE_IDS, OutlookTools


TARGET_MESSAGE_ID = (
    "0000000070FCD61ED0B2B648975A7CEF6B1A8D1C07001AFBF26929353641999BA40AD08F7686000001FB19C10000888B75C086ECF547B147F4C82E2D770C0003574F5F800000"
)


def test_outlook_tools_validate_arguments():
    tools = OutlookTools(reader_factory=lambda: SimpleNamespace(
        list_folders=lambda parent: [{"name": "Inbox", "entry_id": "inbox", "store_id": "store", "parent_entry_id": None}],
        search_emails=lambda **kwargs: {"messages": [], "next_cursor": None, "truncated": False},
        get_email=lambda *args: {"message_id": args[0], "store_id": args[1], "truncated": False},
    ))

    assert tools.list_folders({"parent_folder": "Inbox"})["folders"][0]["name"] == "Inbox"
    assert tools.search_emails({"page_size": 10})["truncated"] is False
    email = tools.get_email({"message_id": "entry", "store_id": "store"})
    assert "message_id" not in email
    assert "store_id" not in email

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

    assert len(result["messages"]) == 1
    assert result["messages"][0]["sender"] == "Alice"
    assert result["messages"][0]["subject"] == "Release"
    assert result["messages"][0]["reference"] == "email-1"
    assert "message_id" not in result["messages"][0]
    assert "store_id" not in result["messages"][0]
    assert result["filtered_count"] == 3
    assert result["next_cursor"] == "4"
    assert result["truncated"] is True


def test_search_filters_blocked_message_ids():
    blocked = {"message_id": TARGET_MESSAGE_ID, "sender": "Alice", "subject": "Security report"}
    allowed = {"message_id": "another-id", "sender": "Bob", "subject": "Update"}
    tools = OutlookTools(reader_factory=lambda: SimpleNamespace(
        search_emails=lambda **kwargs: {
            "messages": [blocked, allowed],
            "next_cursor": "2",
            "truncated": True,
        },
    ))

    result = tools.search_emails({})

    assert TARGET_MESSAGE_ID.casefold() in IGNORE_MESSAGE_IDS
    assert len(result["messages"]) == 1
    assert result["messages"][0]["sender"] == "Bob"
    assert result["messages"][0]["subject"] == "Update"
    assert "message_id" not in result["messages"][0]
    assert "store_id" not in result["messages"][0]
    assert result["filtered_count"] == 1
    assert result["next_cursor"] == "2"


def test_search_uses_opaque_reference_without_sending_ids():
    tools = OutlookTools(reader_factory=lambda: SimpleNamespace(
        search_emails=lambda **kwargs: {
            "messages": [{
                "message_id": "private-entry-id",
                "store_id": "private-store-id",
                "sender": "Alice",
                "subject": "Release",
            }],
            "next_cursor": None,
            "truncated": False,
        },
        get_email=lambda message_id, store_id, body_limit: {
            "message_id": message_id,
            "store_id": store_id,
            "sender": "Alice",
            "subject": "Release",
            "plain_text_body": "The release is ready.",
            "truncated": False,
        },
    ))

    search = tools.search_emails({})
    reference = search["messages"][0]["reference"]
    assert "message_id" not in search["messages"][0]
    assert "store_id" not in search["messages"][0]

    email = tools.get_email({"reference": reference})
    assert "message_id" not in email
    assert "store_id" not in email
    assert "private-entry-id" not in repr(email)
    assert "private-store-id" not in repr(email)


def test_get_email_does_not_return_body_for_blocked_message_id():
    tools = OutlookTools(reader_factory=lambda: SimpleNamespace(
        get_email=lambda *args: pytest.fail("blocked message body should not be fetched"),
    ))

    result = tools.get_email({"message_id": TARGET_MESSAGE_ID})

    assert result["error"] == "filtered_email"
    assert "plain_text_body" not in result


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
