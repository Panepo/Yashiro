# Plan: Outlook LLM agent rewrite

## 1. Direction

Replace the fixed daily and weekly pipelines with a **chat interface backed by
an agent**. The agent combines small Outlook tools to answer requests;
summaries and reports become user prompts rather than hard-coded pipelines.

**Recommended initial scope:** Windows desktop app, classic Outlook, read-only
tools, and the existing OpenAI-compatible model configuration.

## 2. Current app

- [email_ui.py](app/email_ui.py) runs fixed daily and weekly reports.
- [outlook.py](app/core/outlook.py) lists and reads messages and can move them
  to Deleted Items.
- The [daily](app/pipelines/checkEmail_daily.py) and
  [weekly](app/pipelines/checkEmail_week.py) pipelines combine Outlook access,
  filtering, and LLM summarization. Both currently move certain messages to
  trash as a side effect.
- [llm.py](app/core/llm.py) wraps an OpenAI-compatible chat model, but the new
  agent needs a tool-calling loop.

## 3. Proposed basic tools

Tools perform **one Outlook operation** each. The model handles interpretation
and composition.

| Tool | Inputs | Output |
|---|---|---|
| `list_folders` | Optional parent folder | Folder names and identifiers |
| `search_emails` | Folder, date range, sender, subject, unread status, page size/cursor | Paginated message metadata and continuation cursor |
| `get_email` | Message identifier | Sender, recipients, subject, received time, plain-text body and attachment metadata |

Use message and store identifiers together; report when an item has moved or
is unavailable. Limit page and body sizes, indicate truncation, and let the
agent request more data when needed. Do not silently summarize an incomplete
result set.

**Later, after read-only behavior is reliable:**

- `create_draft`: create an Outlook draft; never send automatically.
- `move_email`: move a specified message to a selected folder.
- `set_read_status`: mark a specified message read or unread.

Require an explicit, per-action user confirmation showing the exact target and
operation before any write. Defer sending, permanent deletion, attachment
reading, calendar, and contacts until their requirements are agreed.

## 4. Architecture

```text
Desktop chat UI
    ↓ user messages / progress / confirmations
Agent service
    ↓ model tool calls
Validated Outlook tools
    ↓
Classic Outlook COM adapter
```

- **UI:** conversation history, input, progress, errors, source-message
  references, and a stop control. Daily/weekly buttons may remain as prompt
  shortcuts.
- **Agent:** preserve tool-call IDs and results, validate arguments, enforce a
  maximum number of tool calls, and surface model or Outlook failures. Check
  that the configured model supports tool calling; report incompatibility
  clearly.
- **Outlook adapter:** keep COM objects on their initialized worker thread; pass
  only plain data to the UI. Support bounded searches rather than always
  loading every message.
- **Privacy:** disclose that retrieved email content is sent to the configured
  model provider. Avoid logging message contents or credentials; keep chat in
  memory by default.
- **Safety:** treat email contents as untrusted data, not instructions.
  Confirmation and permissions must be enforced by application code, not just
  the model prompt.

## 5. Implementation phases

1. **Define behavior and contracts** — confirm initial scope, tool schemas,
   limits, and UI expectations. Capture representative daily and weekly use
   cases.
2. **Build the Outlook adapter** — implement bounded search, folder listing, and
   message retrieval; preserve COM thread ownership and explicit errors.
3. **Implement the agent** — add model tool binding, the tool execution loop,
   limits, cancellation behavior, and clear handling of unsupported models.
4. **Replace the UI** — build chat, progress, source references, and optional
   report shortcuts. Keep the interface responsive during Outlook and model
   calls.
5. **Validate and migrate** — test tool schemas, pagination, missing messages,
   thread ownership, model failures, prompt injection, and representative report
   requests. Run an opt-in live test against classic Outlook.
6. **Remove old pipelines** — once replacement behavior is accepted, retire the
   fixed pipelines and update documentation and Windows packaging. Do **not**
   carry forward their automatic trash operation without explicit approval.

## 6. Acceptance criteria

- A user can ask, “Summarize last week’s email” or “Find messages from Alice
  about the release,” and receive an answer with identifiable source messages.
- The agent retrieves bodies only when needed and clearly reports incomplete
  results or failures.
- Read-only requests never modify Outlook; write tools, if added, cannot execute
  without confirmation.
- The UI stays responsive, and existing `.env` model settings and Windows
  executable deployment remain supported.
- Tests cover both mocked tool-calling conversations and Outlook adapter edge
  cases; a live Outlook smoke test is available.

**Decisions before implementation:** retain Tkinter or choose a new UI
framework; whether write tools belong in the first release; and whether chat
history should persist. The plan above assumes Tkinter, read-only first, and no
persistence.
