"""Desktop interface for the Outlook email reports."""

import queue
import threading
import tkinter as tk
from tkinter import ttk
from typing import Callable

import pythoncom

from app.pipelines.checkEmail_daily import DailyDigest, DailyEmailChecker
from app.pipelines.checkEmail_week import WeeklyEmailChecker, WeeklyReport


Report = DailyDigest | WeeklyReport
RunResult = tuple[str, Report | Exception]


def _run_report(kind: str, results: queue.Queue[RunResult]) -> None:
    try:
        pythoncom.CoInitialize()
        try:
            report: Report
            if kind == "daily":
                report = DailyEmailChecker().generate()
            else:
                report = WeeklyEmailChecker().generate()
        finally:
            pythoncom.CoUninitialize()
    except Exception as exc:
        results.put((kind, exc))
    else:
        results.put((kind, report))


class EmailReportsApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.results: queue.Queue[RunResult] = queue.Queue()
        self.running = False

        root.title("Outlook Email Reports")
        root.geometry("900x720")
        root.minsize(620, 480)
        root.configure(bg="#eef2f7")

        header = tk.Frame(root, bg="#17243a", padx=28, pady=24)
        header.pack(fill="x")
        tk.Label(
            header, text="INBOX INTELLIGENCE", bg="#17243a", fg="#89b4fa",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w")
        tk.Label(
            header, text="Your email, in focus.", bg="#17243a", fg="white",
            font=("Segoe UI", 22, "bold"),
        ).pack(anchor="w", pady=(5, 2))
        tk.Label(
            header, text="Turn your Outlook inbox into a clear, actionable briefing.",
            bg="#17243a", fg="#c0cddd", font=("Segoe UI", 10),
        ).pack(anchor="w")

        controls = tk.Frame(root, bg="#eef2f7", padx=28, pady=18)
        controls.pack(fill="x")
        self.daily_button = self._button(controls, "Daily digest", lambda: self.start("daily"))
        self.daily_button.pack(side="left", padx=(0, 10))
        self.weekly_button = self._button(controls, "Weekly report", lambda: self.start("weekly"))
        self.weekly_button.pack(side="left")
        self.status = tk.StringVar(value="Ready to generate a report")
        tk.Label(
            controls, textvariable=self.status, bg="#eef2f7", fg="#52647b",
            font=("Segoe UI", 9), wraplength=250, justify="right",
        ).pack(side="right", padx=(10, 0))

        panel = tk.Frame(root, bg="white", highlightbackground="#dce4ee", highlightthickness=1)
        panel.pack(fill="both", expand=True, padx=28, pady=(0, 24))
        panel_header = tk.Frame(panel, bg="white", padx=22, pady=14)
        panel_header.pack(fill="x")
        tk.Label(
            panel_header, text="REPORT", bg="white", fg="#718198",
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")
        tk.Label(
            panel_header, text="Your results appear here", bg="white", fg="#9ba9b9",
            font=("Segoe UI", 9),
        ).pack(side="right")
        tk.Frame(panel, bg="#e8edf3", height=1).pack(fill="x")

        content = tk.Frame(panel, bg="white")
        content.pack(fill="both", expand=True, padx=(22, 8), pady=16)
        scrollbar = ttk.Scrollbar(content, orient="vertical")
        scrollbar.pack(side="right", fill="y")
        self.output = tk.Text(
            content, wrap="word", relief="flat", borderwidth=0, bg="white",
            fg="#26364a", font=("Segoe UI", 10), padx=2, pady=2,
            yscrollcommand=scrollbar.set, cursor="arrow",
        )
        self.output.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.output.yview)
        self.output.tag_configure("title", font=("Segoe UI", 18, "bold"), foreground="#17243a", spacing3=8)
        self.output.tag_configure("subtitle", font=("Segoe UI", 10), foreground="#718198", spacing3=14)
        self.output.tag_configure("section", font=("Segoe UI", 12, "bold"), foreground="#263d5e", spacing1=12, spacing3=8)
        self.output.tag_configure("item", font=("Segoe UI", 11, "bold"), foreground="#17243a", spacing1=8, spacing3=4)
        self.output.tag_configure("meta", font=("Segoe UI", 9), foreground="#657a92", spacing3=5)
        self.output.tag_configure("body", font=("Segoe UI", 10), foreground="#34465c", spacing3=8)
        self.output.tag_configure("accent", font=("Segoe UI", 10, "bold"), foreground="#376ac2")
        self.output.tag_configure("error", font=("Segoe UI", 10), foreground="#a63434", spacing3=8)
        self._show_welcome()

    @staticmethod
    def _button(parent: tk.Widget, text: str, command: Callable[[], None]) -> tk.Button:
        return tk.Button(
            parent, text=text, command=command, bg="#315fba", fg="white",
            activebackground="#264d9b", activeforeground="white", disabledforeground="#b7c8e7",
            relief="flat", padx=18, pady=9, font=("Segoe UI", 10, "bold"),
            cursor="hand2",
        )

    def _begin_output(self) -> None:
        self.output.config(state="normal")
        self.output.delete("1.0", "end")

    def _write(self, text: str, tag: str) -> None:
        self.output.insert("end", text, tag)

    def _end_output(self) -> None:
        self.output.config(state="disabled")
        self.output.yview_moveto(0)

    def _show_welcome(self) -> None:
        self._begin_output()
        self._write("A little more clarity, on demand.\n", "title")
        self._write("Choose a report above to get started.\n", "subtitle")
        self._write("Daily digest\n", "section")
        self._write("Review useful messages from the last 24 hours and any follow-up tasks.\n", "body")
        self._write("Weekly report\n", "section")
        self._write("Catch up on the themes and notable subjects from the last seven days.\n", "body")
        self._end_output()

    def start(self, kind: str) -> None:
        if self.running:
            return
        self.running = True
        self.daily_button.config(state="disabled")
        self.weekly_button.config(state="disabled")
        label = "daily digest" if kind == "daily" else "weekly report"
        self.status.set(f"Generating {label}...")
        self._begin_output()
        self._write(f"Preparing your {label}...\n", "title")
        self._write("This can take a little while. Please keep Outlook available.\n", "subtitle")
        self._end_output()
        threading.Thread(target=_run_report, args=(kind, self.results), daemon=True).start()
        self.root.after(100, self._check_results)

    def _check_results(self) -> None:
        try:
            kind, result = self.results.get_nowait()
        except queue.Empty:
            self.root.after(100, self._check_results)
            return

        self.running = False
        self.daily_button.config(state="normal")
        self.weekly_button.config(state="normal")
        self._begin_output()
        if isinstance(result, Exception):
            self.status.set("Report failed")
            self._write("Unable to generate report\n", "title")
            self._write(f"{type(result).__name__}: {result}\n", "error")
            self._write("Check Outlook and your model configuration, then try again.\n", "body")
        elif kind == "daily":
            self.status.set("Daily digest ready")
            self._render_daily(result)
        else:
            self.status.set("Weekly report ready")
            self._render_weekly(result)
        self._end_output()

    def _render_daily(self, report: DailyDigest) -> None:
        email_count = len(report["emails"])
        task_count = sum(len(group["todos"]) for group in report["todos"])
        self._write("Daily digest\n", "title")
        self._write(
            f'{report["date"]}  |  {email_count} useful email{"s" if email_count != 1 else ""}'
            f'  |  {task_count} task{"s" if task_count != 1 else ""}\n',
            "subtitle",
        )
        self._write("EMAILS\n", "section")
        if not report["emails"]:
            self._write("No useful emails found in the last 24 hours.\n", "body")
        for email in report["emails"]:
            self._write(f'{email["subject"]}\n', "item")
            self._write(f'{email["sender"]}  |  {email["category"]}  |  {email["priority"].upper()} priority\n', "meta")
            self._write(f'{email["summary"]}\n', "body")
            if email["action_required"] not in ("無", "none", "None", ""):
                self._write("Action: ", "accent")
                self._write(f'{email["action_required"]}\n', "body")

        self._write("TO-DO LIST\n", "section")
        if not task_count:
            self._write("No action items found.\n", "body")
        for group in report["todos"]:
            if not group["todos"]:
                continue
            self._write(f'{group["subject"]}\n', "item")
            for todo in group["todos"]:
                self._write(f'  • {todo["title"]}\n', "accent")
                if todo["details"]:
                    self._write(f'    {todo["details"]}\n', "body")
                if todo["due_date"]:
                    self._write(f'    Due: {todo["due_date"]}\n', "meta")

    def _render_weekly(self, report: WeeklyReport) -> None:
        count = report["email_count"]
        self._write("Weekly report\n", "title")
        self._write(f'{count} email{"s" if count != 1 else ""}  |  Last 7 days\n', "subtitle")
        self._write("YOUR BRIEFING\n", "section")
        self._write(f'{report["report"]}\n', "body")


def main() -> None:
    root = tk.Tk()
    EmailReportsApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
