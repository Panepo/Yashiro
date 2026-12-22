import json
from datetime import datetime, timedelta, timezone
from unittest.mock import patch

import pytest

pytest.importorskip("win32com.client")

from app.pipelines.checkEmail_daily import _plain_text, generate_daily_digest


def email(entry_id, subject, date):
    return {
        "entry_id": entry_id,
        "sender": "private-sender",
        "subject": subject,
        "date": date,
    }


def classification(category, priority, important, summary):
    return json.dumps({
        "category": category,
        "priority": priority,
        "important": important,
        "summary": summary,
    })


def test_digest_filters_sorts_and_extracts_todos(capsys):
    now = datetime(2026, 12, 21, 12, tzinfo=timezone.utc)
    emails = [
        email("1", "Newsletter", now - timedelta(hours=2)),
        email("2", "Deadline", now - timedelta(days=1)),
        email("3", "Meeting", (now - timedelta(hours=1)).astimezone().replace(tzinfo=None)),
        email("4", "Old", now - timedelta(days=1, microseconds=1)),
        email("5", "Future", now + timedelta(microseconds=1)),
    ]
    with (
        patch("app.pipelines.checkEmail_daily.datetime") as clock,
        patch("app.pipelines.checkEmail_daily.OutlookEmailReader") as reader,
        patch("app.pipelines.checkEmail_daily.LLMInference") as llm,
    ):
        clock.now.return_value = now
        reader.return_value.list_emails.return_value = emails
        reader.return_value.read_email.return_value = (
            "<html><body><p>Send the report &amp; figures.</p>"
            "<script>ignored</script><div>Due Friday.</div></body></html>"
        )
        llm.return_value.generate_response.side_effect = [
            classification("Updates", "low", False, "Newsletter update"),
            classification("Work", "high", True, "Deadline mentioned"),
            classification("Work", "medium", False, "Meeting mentioned"),
            '```json\n[{"title": "Send report", "details": "Include figures", '
            '"due_date": "Friday"}]\n```',
        ]

        generate_daily_digest()

    calls = llm.return_value.generate_response.call_args_list
    assert [json.loads(call.kwargs["messages"][0]["content"]) for call in calls[:3]] == [
        "Newsletter", "Deadline", "Meeting",
    ]
    todo_input = json.loads(calls[3].kwargs["messages"][0]["content"])
    assert todo_input["subject"] == "Deadline"
    assert todo_input["body"].split() == [
        "Send", "the", "report", "&", "figures.", "Due", "Friday.",
    ]
    assert "private-sender" not in str(calls)
    reader.return_value.read_email.assert_called_once_with("2")

    digest, todo_json = capsys.readouterr().out.split("\nTo-do JSON\n")
    assert digest.index("Newsletter") < digest.index("Deadline") < digest.index("Meeting")
    assert json.loads(todo_json) == [{
        "subject": "Deadline",
        "todos": [{"title": "Send report", "details": "Include figures", "due_date": "Friday"}],
    }]


def test_empty_inbox_does_not_invoke_llm(capsys):
    with (
        patch("app.pipelines.checkEmail_daily.OutlookEmailReader") as reader,
        patch("app.pipelines.checkEmail_daily.LLMInference") as llm,
    ):
        reader.return_value.list_emails.return_value = []
        generate_daily_digest()
    llm.assert_not_called()
    assert json.loads(capsys.readouterr().out.split("\nTo-do JSON\n")[1]) == []


def test_subject_and_sender_rules_override_classification(capsys):
    now = datetime.now(timezone.utc) - timedelta(seconds=1)
    blocked = email("1", "通知：您被攔截的郵件明細", now)
    advertisement = email("2", "Daily news", now)
    advertisement["sender"] = "DIGITIMES Newsletter"
    ordinary = email("3", "Project task", now)
    with (
        patch("app.pipelines.checkEmail_daily.OutlookEmailReader") as reader,
        patch("app.pipelines.checkEmail_daily.LLMInference") as llm,
    ):
        reader.return_value.list_emails.return_value = [blocked, advertisement, ordinary]
        reader.return_value.read_email.return_value = "Please respond."
        llm.return_value.generate_response.side_effect = [
            classification("Security", "high", True, "Blocked email report"),
            classification("News", "low", False, "News update"),
            classification("Work", "high", True, "Project task"),
            '[{"title": "Respond", "details": "", "due_date": null}]',
        ]
        generate_daily_digest()

    reader.return_value.read_email.assert_called_once_with("3")
    digest, todo_json = capsys.readouterr().out.split("\nTo-do JSON\n")
    assert "Notification | low | 通知：您被攔截的郵件明細" in digest
    assert "Advertisement | low | Daily news" in digest
    assert json.loads(todo_json)[0]["subject"] == "Project task"


def test_advertisement_rule_does_not_override_importance(capsys):
    recent = email("1", "Action needed", datetime.now(timezone.utc) - timedelta(seconds=1))
    recent["sender"] = "digitimes"
    with (
        patch("app.pipelines.checkEmail_daily.OutlookEmailReader") as reader,
        patch("app.pipelines.checkEmail_daily.LLMInference") as llm,
    ):
        reader.return_value.list_emails.return_value = [recent]
        reader.return_value.read_email.return_value = "Please respond."
        llm.return_value.generate_response.side_effect = [
            classification("Work", "high", True, "Action needed"), "[]",
        ]
        generate_daily_digest()
    reader.return_value.read_email.assert_called_once_with("1")
    assert "Advertisement | high | Action needed" in capsys.readouterr().out


@pytest.mark.parametrize("response", [
    "not json",
    '{"category": "Work", "priority": "urgent", "important": true, "summary": "Task"}',
    '{"category": "Work", "priority": "high", "important": "true", "summary": "Task"}',
])
def test_invalid_classification_fails_without_reading_bodies(response):
    with (
        patch("app.pipelines.checkEmail_daily.OutlookEmailReader") as reader,
        patch("app.pipelines.checkEmail_daily.LLMInference") as llm,
    ):
        reader.return_value.list_emails.return_value = [
            email("1", "Task", datetime.now(timezone.utc) - timedelta(seconds=1)),
        ]
        llm.return_value.generate_response.return_value = response
        with pytest.raises(ValueError, match="invalid"):
            generate_daily_digest()
        reader.return_value.read_email.assert_not_called()


def test_invalid_todo_is_not_printed_as_success(capsys):
    with (
        patch("app.pipelines.checkEmail_daily.OutlookEmailReader") as reader,
        patch("app.pipelines.checkEmail_daily.LLMInference") as llm,
    ):
        reader.return_value.list_emails.return_value = [
            email("1", "Task", datetime.now(timezone.utc) - timedelta(seconds=1)),
        ]
        reader.return_value.read_email.return_value = "Please complete the task."
        llm.return_value.generate_response.side_effect = [
            classification("Work", "high", True, "Task"),
            '[{"title": "Task", "details": ""}]',
        ]
        with pytest.raises(ValueError, match="invalid to-do item"):
            generate_daily_digest()
        assert "To-do JSON" not in capsys.readouterr().out


def test_plain_text_is_not_modified():
    body = "Cost is < 5 and contact user@example.com\nSecond line & more"
    assert _plain_text(body) == body
