import json
from datetime import datetime, timedelta, timezone
from unittest.mock import patch

import pytest

pytest.importorskip("win32com.client")

from app.pipelines.checkEmail_week import WeeklyEmailChecker, generate_weekly_report


def email(subject, date):
    return {
        "entry_id": "private-id",
        "sender": "private-sender",
        "subject": subject,
        "date": date,
    }


def test_report_uses_only_subjects_within_last_seven_days(capsys):
    now = datetime(2026, 12, 21, 12, tzinfo=timezone.utc)
    emails = [
        email("Recent", now - timedelta(hours=2)),
        email("通知：您被攔截的郵件明細", now - timedelta(hours=3)),
        email("Boundary", now - timedelta(days=7)),
        email("Old", now - timedelta(days=7, microseconds=1)),
        email("Future", now + timedelta(microseconds=1)),
        email("Other timezone", now.astimezone(timezone(timedelta(hours=8)))),
        email("Local naive", (now - timedelta(hours=1)).astimezone().replace(tzinfo=None)),
    ]
    with (
        patch("app.pipelines.checkEmail_week.datetime") as clock,
        patch("app.pipelines.checkEmail_week.OutlookEmailReader") as reader,
        patch("app.pipelines.checkEmail_week.LLMInference") as llm,
    ):
        clock.now.return_value = now
        reader.return_value.list_emails.return_value = emails
        llm.return_value.generate_response.return_value = "Weekly report"

        result = WeeklyEmailChecker().generate()
        assert result == {"email_count": 5, "report": "Weekly report"}
        assert json.loads(json.dumps(result)) == result
        assert capsys.readouterr().out == ""

    kwargs = llm.return_value.generate_response.call_args.kwargs
    assert json.loads(kwargs["messages"][0]["content"]) == [
        "Recent",
        {"subject": "通知：您被攔截的郵件明細", "category": "Notification", "priority": "low"},
        "Boundary",
        "Other timezone",
        "Local naive",
    ]
    assert "private-id" not in str(kwargs)
    assert "private-sender" not in str(kwargs)


def test_no_recent_emails_does_not_call_llm():
    now = datetime(2026, 12, 21, 12, tzinfo=timezone.utc)
    with (
        patch("app.pipelines.checkEmail_week.datetime") as clock,
        patch("app.pipelines.checkEmail_week.OutlookEmailReader") as reader,
        patch("app.pipelines.checkEmail_week.LLMInference") as llm,
    ):
        clock.now.return_value = now
        reader.return_value.list_emails.return_value = [
            email("Old", now - timedelta(days=8)),
        ]

        assert generate_weekly_report() == {
            "email_count": 0, "report": "No inbox emails received in the last 7 days.",
        }
        llm.assert_not_called()


def test_outlook_errors_propagate():
    with patch("app.pipelines.checkEmail_week.OutlookEmailReader") as reader:
        reader.return_value.list_emails.side_effect = RuntimeError("Outlook unavailable")
        with pytest.raises(RuntimeError, match="Outlook unavailable"):
            generate_weekly_report()


def test_llm_errors_propagate():
    with (
        patch("app.pipelines.checkEmail_week.OutlookEmailReader") as reader,
        patch("app.pipelines.checkEmail_week.LLMInference") as llm,
    ):
        reader.return_value.list_emails.return_value = [
            email("Recent", datetime.now(timezone.utc)),
        ]
        llm.return_value.generate_response.side_effect = RuntimeError("LLM unavailable")
        with pytest.raises(RuntimeError, match="LLM unavailable"):
            generate_weekly_report()
