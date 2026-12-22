# Outlook Email Reports

Run the desktop interface from the project root on Windows:

```powershell
.\.venv\Scripts\python.exe -m app.email_ui
```

Install the dependencies in `requirements.txt` first, and configure `CHAT_MODEL`,
`CHAT_BASE_URL`, and `CHAT_API_KEY` in `.env`. Classic Outlook must be configured
with an accessible default inbox. Choose **Daily digest** or **Weekly report**;
reports run in the background and appear in the window.

The pipelines send email subjects to the configured model. The daily digest also
sends the bodies of important, useful messages to extract action items.

## Build a Windows executable

Install the application dependencies and the build dependency in the virtual
environment, then run the packaging script:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt -r requirements-build.txt
.\scripts\build_email_ui.ps1
```

The script creates `dist\OutlookEmailReports.exe` and replaces any previous
executable with that name. To use a different Python interpreter or output
directory, pass `-Python` or `-OutputRoot` to the script. Build on Windows.

The executable looks for `.env` in the same folder as the executable, regardless
of where it is launched from. Place your configuration there separately; it is
not included in the executable. Environment variables also work. Classic
Outlook must be installed and configured on the machine running the executable.
