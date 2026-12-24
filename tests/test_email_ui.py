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


def run_chat(app, prompt, result):
    def fake_run(prompt, history, results, cancel_event):
        results.put(("answer", result))

    with patch("app.email_ui._run_agent", side_effect=fake_run):
        app.send(prompt)
        deadline = time.monotonic() + 5
        while app.running and time.monotonic() < deadline:
            app.root.update()
            time.sleep(0.01)
    return app.output.get("1.0", "end")


def test_chat_displays_answer_and_sources(app):
    output = run_chat(app, "Find release email", {
        "answer": "Alice sent one release update.",
        "sources": [{
            "subject": "Release update",
            "sender": "Alice",
            "received_time": "2026-12-22T10:00:00+00:00",
            "message_id": "entry-id",
            "store_id": "store-id",
            "truncated": False,
        }],
        "truncated": False,
        "error": None,
    })
    assert "You: Find release email" in output
    assert "Alice sent one release update." in output
    assert "Release update" in output
    assert "entry-id" not in output
    assert "store-id" not in output
    assert app.status.get() == "Complete"


def test_assistant_answer_renders_markdown(app):
    output = run_chat(app, "Summarize", {
        "answer": "# Summary\nA **bold** and *clear* result with `code`.\n- First item",
        "sources": [],
        "truncated": False,
        "error": None,
    })
    heading_index = app.output.search("Summary", "1.0")
    bold_index = app.output.search("bold", "1.0")
    code_index = app.output.search("code", "1.0")
    assert "##" not in output
    assert "**bold**" not in output
    assert "• First item" in output
    assert "md_heading1" in app.output.tag_names(heading_index)
    assert "md_bold" in app.output.tag_names(bold_index)
    assert "md_code" in app.output.tag_names(code_index)
    assert "12" in app.output.tag_cget("assistant", "font")


def test_chat_failure_is_visible_and_retryable(app):
    output = run_chat(app, "Search inbox", {
        "answer": "Outlook is unavailable.",
        "sources": [],
        "truncated": False,
        "error": "unexpected",
    })
    assert "Outlook is unavailable." in output
    assert app.status.get() == "Failed"
    assert str(app.send_button["state"]) == "normal"
    assert app.history == []


def test_report_shortcuts_send_chat_prompts(app):
    app.daily_button.invoke()
    assert app.running
    assert app._last_prompt == "Summarize last week's email."
