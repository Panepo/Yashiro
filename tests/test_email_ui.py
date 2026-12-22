import time
import tkinter as tk
from unittest.mock import patch

import pytest

pytest.importorskip("win32com.client")

from app.email_ui import EmailReportsApp


@pytest.fixture(scope="module")
def root():
    root = tk.Tk()
    root.withdraw()
    yield root
    root.destroy()


@pytest.fixture
def app(root):
    application = EmailReportsApp(root)
    yield application
    for child in root.winfo_children():
        child.destroy()


def run_report(app, button):
    button.invoke()
    assert app.running
    assert str(app.daily_button["state"]) == "disabled"
    assert str(app.weekly_button["state"]) == "disabled"
    deadline = time.monotonic() + 5
    while app.running and time.monotonic() < deadline:
        app.root.update()
        time.sleep(0.01)
    assert not app.running
    assert str(app.daily_button["state"]) == "normal"
    assert str(app.weekly_button["state"]) == "normal"
    return app.output.get("1.0", "end")


def test_daily_button_displays_formatted_emails_and_tasks(app):
    report = {
        "date": "2026-12-22",
        "emails": [{
            "subject": "Project update", "sender": "Alice",
            "category": "Work", "priority": "high", "important": True,
            "is_useful": True, "summary": "A project update.",
            "action_required": "Reply to Alice",
        }],
        "todos": [{
            "subject": "Project update",
            "todos": [{"title": "Send reply", "details": "Confirm timing", "due_date": "Friday"}],
        }],
    }
    with patch("app.email_ui.DailyEmailChecker.generate", return_value=report) as generate:
        output = run_report(app, app.daily_button)
    generate.assert_called_once_with()
    for text in ("Daily digest", "1 useful email", "1 task", "Project update", "Alice", "HIGH priority",
                 "A project update.", "Reply to Alice", "Send reply", "Confirm timing", "Due: Friday"):
        assert text in output
    assert '"emails"' not in output
    assert app.status.get() == "Daily digest ready"


def test_weekly_button_and_empty_daily_results(app):
    with patch("app.email_ui.WeeklyEmailChecker.generate", return_value={
        "email_count": 2, "report": "Projects and planning."
    }) as generate:
        output = run_report(app, app.weekly_button)
    generate.assert_called_once_with()
    assert "Weekly report" in output
    assert "2 emails" in output
    assert "Projects and planning." in output

    with patch("app.email_ui.DailyEmailChecker.generate", return_value={
        "date": "2026-12-22", "emails": [], "todos": []
    }):
        output = run_report(app, app.daily_button)
    assert "No useful emails" in output
    assert "No action items found." in output
    assert "Projects and planning." not in output


def test_failure_is_visible_and_can_be_retried(app):
    with patch("app.email_ui.WeeklyEmailChecker.generate", side_effect=RuntimeError("Outlook unavailable")):
        output = run_report(app, app.weekly_button)
    assert "RuntimeError: Outlook unavailable" in output
    assert app.status.get() == "Report failed"
    with patch("app.email_ui.WeeklyEmailChecker.generate", return_value={
        "email_count": 0, "report": "No inbox emails received in the last 7 days."
    }):
        output = run_report(app, app.weekly_button)
    assert "No inbox emails" in output
    assert app.status.get() == "Weekly report ready"
