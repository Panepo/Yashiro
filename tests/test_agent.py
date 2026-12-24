import json
from datetime import datetime, timedelta, timezone
from types import SimpleNamespace
from unittest.mock import patch

import pytest

from app.core.agent import OutlookAgent


class FakeBoundModel:
    def __init__(self, responses):
        self.responses = iter(responses)
        self.messages = []

    def invoke(self, messages):
        self.messages.append(messages)
        return next(self.responses)


class FakeLLM:
    def __init__(self, bound):
        self.bound = bound
        self.bound_tools = None

    def bind_tools(self, tools):
        self.bound_tools = tools
        return self.bound


def test_agent_executes_tool_calls_and_preserves_ids():
    tool_response = SimpleNamespace(
        content="",
        tool_calls=[{"id": "call-1", "name": "search_emails", "args": {"sender": "Alice", "page_size": 5}}],
    )
    final_response = SimpleNamespace(content="Found one release email.", tool_calls=[])
    bound = FakeBoundModel([tool_response, final_response])

    class Tools:
        def search_emails(self, arguments):
            assert arguments == {"sender": "Alice", "page_size": 5}
            return {"messages": [], "next_cursor": None, "truncated": False}

    agent = OutlookAgent(llm=FakeLLM(bound), outlook_tools=Tools())
    result = agent.run("Find email from Alice")

    assert result["answer"] == "Found one release email."
    assert result["error"] is None
    assert len(bound.messages) == 2


def test_agent_reports_tool_call_limit():
    repeated = SimpleNamespace(
        content="",
        tool_calls=[{"id": "call-1", "name": "list_folders", "args": {}}],
    )
    bound = FakeBoundModel([repeated] * 13)
    agent = OutlookAgent(llm=FakeLLM(bound), outlook_tools=SimpleNamespace(list_folders=lambda args: {"folders": []}), max_tool_calls=2)
    result = agent.run("List folders")

    assert "tool-call limit" in result["answer"]
    assert result["error"] == "tool_call_limit"


def test_agent_reports_unsupported_tools():
    class UnsupportedLLM:
        def bind_tools(self, tools):
            raise NotImplementedError("tool calling unavailable")

    agent = OutlookAgent(llm=UnsupportedLLM())
    result = agent.run("Summarize inbox")

    assert result["error"] == "tool_calling_unsupported"
    assert "does not support tool calling" in result["answer"]


def test_agent_reports_preprocessing_even_when_model_omits_it():
    responses = [
        SimpleNamespace(content="", tool_calls=[
            {"id": "search", "name": "search_emails", "args": {}},
            {"id": "get", "name": "get_email", "args": {"message_id": "entry"}},
        ]),
        SimpleNamespace(content="No messages found.", tool_calls=[]),
    ]
    tools = SimpleNamespace(
        search_emails=lambda args: {"messages": [], "filtered_count": 2, "next_cursor": None, "truncated": False},
        get_email=lambda args: {"error": "filtered_email", "message": "Email excluded by preprocessing rules."},
    )

    result = OutlookAgent(llm=FakeLLM(FakeBoundModel(responses)), outlook_tools=tools).run("Find messages")

    assert "2 search results" in result["answer"]
    assert "1 requested message" in result["answer"]


def test_agent_retries_once_when_final_response_is_empty():
    responses = [
        SimpleNamespace(content="", tool_calls=[{
            "id": "search",
            "name": "search_emails",
            "args": {},
        }]),
        SimpleNamespace(content="  ", tool_calls=[]),
        SimpleNamespace(content="No matching emails were found.", tool_calls=[]),
    ]
    bound = FakeBoundModel(responses)
    tools = SimpleNamespace(
        search_emails=lambda args: {
            "messages": [],
            "filtered_count": 4,
            "next_cursor": None,
            "truncated": False,
        },
    )

    result = OutlookAgent(llm=FakeLLM(bound), outlook_tools=tools).run(
        "Generate todos from today's emails."
    )

    assert result["answer"].startswith("No matching emails were found.")
    assert "4 search results" in result["answer"]
    assert len(bound.messages) == 3
    assert "previous response was empty" in bound.messages[-1][-1].content


def test_agent_reports_error_when_retry_is_also_empty():
    responses = [
        SimpleNamespace(content="", tool_calls=[]),
        SimpleNamespace(content=" \n", tool_calls=[]),
    ]
    result = OutlookAgent(
        llm=FakeLLM(FakeBoundModel(responses)),
        outlook_tools=SimpleNamespace(),
    ).run("Summarize inbox")

    assert result["error"] == "empty_response"
    assert "empty response after a retry" in result["answer"]


def test_current_datetime_tool_returns_local_time_and_refreshes_context():
    local_now = datetime(2026, 12, 23, 13, 42, tzinfo=timezone(timedelta(hours=8)))
    responses = [
        SimpleNamespace(content="", tool_calls=[{"id": "clock", "name": "get_current_datetime", "args": {}}]),
        SimpleNamespace(content="Today is December 23.", tool_calls=[]),
    ]
    bound = FakeBoundModel(responses)
    llm = FakeLLM(bound)
    agent = OutlookAgent(llm=llm, outlook_tools=SimpleNamespace())

    with patch("app.core.agent.datetime") as clock:
        clock.now.return_value.astimezone.return_value = local_now
        result = agent.run("Today's email", history=[{"type": "ai", "content": "Today is May 22, 2024."}])

    assert result["error"] is None
    assert any(tool["function"]["name"] == "get_current_datetime" for tool in llm.bound_tools)
    assert "2026-12-23T13:42:00+08:00" in bound.messages[0][0].content
    tool_message = bound.messages[-1][-1]
    assert tool_message.tool_call_id == "clock"
    assert json.loads(tool_message.content) == {
        "local_date": "2026-12-23",
        "local_datetime": "2026-12-23T13:42:00+08:00",
    }
