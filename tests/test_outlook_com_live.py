"""Opt-in test of reading one classic Outlook email through COM."""

import os
import sys

import pytest


def test_read_latest_inbox_message() -> None:
    import win32com.client

    outlook = win32com.client.Dispatch("Outlook.Application")
    inbox = outlook.GetNamespace("MAPI").GetDefaultFolder(6)
    items = inbox.Items
    items.Sort("[ReceivedTime]", True)
    message = items.GetFirst()
    while message is not None and message.Class != 43:
        message = items.GetNext()

    assert message is not None, "No email messages found in the default Inbox."
    print(f"Email title: {message.Subject}", flush=True)
    print(f"Email content:\n{message.Body}", flush=True)
