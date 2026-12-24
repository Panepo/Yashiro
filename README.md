# Outlook Email Reports

Install the dependencies in `requirements.txt`, configure `CHAT_MODEL`,
`CHAT_BASE_URL`, and `CHAT_API_KEY` in `.env`, then run the desktop interface
from the project root:

```shell
poe dev
```

Classic Outlook must be configured with an accessible default inbox. Choose a
report shortcut or type a chat request. Requests run in the background and
results appear in the conversation. The assistant is read-only; it cannot move,
delete, send, mark, or create Outlook items.

Folder listing includes all stores attached to the active Outlook profile,
including local data files. Specify a folder or its full path to search it;
searches without a folder remain limited to the default Inbox and its subfolders.

The assistant receives the computer's local date, time, and UTC offset for
relative date requests such as "today". Check the computer's clock and time
zone if results use an unexpected date.

Email metadata and retrieved plain-text bodies are sent to the configured model
provider. Chat history stays in memory and is not persisted. The app does not
log message contents or credentials.

Before tool results reach the model, every email search (including explicit
searches) excludes messages whose Outlook sender name or sender address contains
`noreply`, `no-reply`, `newsletter`, `marketing`, or `donotreply`, or whose
subject contains `電子報`, `優惠`, `促銷`, `驗證碼`, `OTP`, `自動回覆`,
`Automatic reply`, or `Out of Office` (case-insensitive). Search pages report
the number filtered and retain their original continuation cursor. Outlook's
sender address may not be an SMTP address for internal Exchange senders.
When a body is retrieved, the same rules apply and complete bodies shorter than
10 characters after trimming surrounding whitespace are excluded. Truncated bodies are not excluded by
length. These rules can hide relevant mail, including verification codes and
short messages; short bodies are not filtered from metadata-only searches.

## Build a Windows executable

Install the application dependencies and the build dependency in the virtual
environment, then run the packaging script:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt -r requirements-build.txt
.\scripts\package_app.ps1
```

The script creates `dist\OutlookEmailReports.exe` and replaces any previous
executable with that name. To use a different Python interpreter or output
directory, pass `-Python` or `-OutputRoot` to the script. Build on Windows.

The executable looks for `.env` in the same folder as the executable, regardless
of where it is launched from. Place your configuration there separately; it is
not included in the executable. Environment variables also work. Classic
Outlook must be installed and configured on the machine running the executable.
