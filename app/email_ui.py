"""Responsive Tkinter chat interface for the Outlook agent."""

import queue
import re
import threading
import tkinter as tk
from tkinter import ttk
from typing import Callable

import pythoncom

from app.core.agent import OutlookAgent
from app.core.outlook import OutlookEmailReader


AgentResult = tuple[str, dict]
ProgressResult = tuple[str, str]
_INLINE_MARKDOWN = re.compile(
    r"(\*\*.+?\*\*|__.+?__|`[^`]+`|\*[^*]+\*|_[^_]+_|\[[^\]]+\]\([^)]+\))"
)


def _run_agent(prompt: str, history: list[dict], results: queue.Queue, cancel_event: threading.Event) -> None:
    try:
        pythoncom.CoInitialize()
        try:
            agent = OutlookAgent(reader_factory=OutlookEmailReader)
            result = agent.run(
                prompt,
                history=history,
                cancel_event=cancel_event,
                progress=lambda text: results.put(("progress", text)),
            )
        finally:
            pythoncom.CoUninitialize()
    except Exception as exc:
        results.put(("answer", {"answer": f"{type(exc).__name__}: {exc}", "sources": [], "error": "unexpected"}))
    else:
        results.put(("answer", result))


class EmailReportsApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.results: queue.Queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.running = False
        self.history: list[dict] = []

        root.title("Outlook Email Agent")
        root.geometry("980x810")
        root.minsize(660, 520)
        root.configure(bg="#eef2f7")

        header = tk.Frame(root, bg="#17243a", padx=28, pady=20)
        header.pack(fill="x")
        tk.Label(
            header, text="OUTLOOK ASSISTANT", bg="#17243a", fg="#89b4fa",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w")
        tk.Label(
            header, text="Ask about your email.", bg="#17243a", fg="white",
            font=("Segoe UI", 21, "bold"),
        ).pack(anchor="w", pady=(4, 2))
        tk.Label(
            header,
            text="Read-only. Email content is sent to your configured model provider.",
            bg="#17243a", fg="#c0cddd", font=("Segoe UI", 9),
        ).pack(anchor="w")

        controls = tk.Frame(root, bg="#eef2f7", padx=28, pady=12)
        controls.pack(fill="x")
        self.daily_button = self._button(controls, "Generate todos", lambda: self.send("Generate todos from today's emails."))
        self.daily_button.pack(side="left", padx=(0, 8))
        self.weekly_button = self._button(controls, "Summarize last week", lambda: self.send("Summarize last week's email."))
        self.weekly_button.pack(side="left")
        self.status = tk.StringVar(value="Ready")
        tk.Label(
            controls, textvariable=self.status, bg="#eef2f7", fg="#52647b",
            font=("Segoe UI", 9),
        ).pack(side="right")

        panel = tk.Frame(root, bg="white", highlightbackground="#dce4ee", highlightthickness=1)
        panel.pack(fill="both", expand=True, padx=28, pady=(0, 10))
        content = tk.Frame(panel, bg="white")
        content.pack(fill="both", expand=True, padx=(16, 8), pady=12)
        scrollbar = ttk.Scrollbar(content, orient="vertical")
        scrollbar.pack(side="right", fill="y")
        self.output = tk.Text(
            content, wrap="word", relief="flat", borderwidth=0, bg="white",
            fg="#26364a", font=("Segoe UI", 11), padx=8, pady=8,
            yscrollcommand=scrollbar.set, cursor="arrow",
        )
        self.output.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.output.yview)
        self.output.tag_configure("user", font=("Segoe UI", 11, "bold"), foreground="#315fba", spacing3=6)
        self.output.tag_configure("assistant", font=("Segoe UI", 12), foreground="#26364a", spacing3=10)
        self.output.tag_configure("progress", font=("Segoe UI", 10), foreground="#657a92", spacing3=6)
        self.output.tag_configure("source", font=("Segoe UI", 10), foreground="#376ac2", spacing3=4)
        self.output.tag_configure("error", font=("Segoe UI", 11), foreground="#a63434", spacing3=8)
        self.output.tag_configure("md_heading1", font=("Segoe UI", 17, "bold"), spacing1=8, spacing3=5)
        self.output.tag_configure("md_heading2", font=("Segoe UI", 15, "bold"), spacing1=7, spacing3=4)
        self.output.tag_configure("md_heading3", font=("Segoe UI", 13, "bold"), spacing1=6, spacing3=3)
        self.output.tag_configure("md_bold", font=("Segoe UI", 12, "bold"))
        self.output.tag_configure("md_italic", font=("Segoe UI", 12, "italic"))
        self.output.tag_configure("md_code", font=("Consolas", 11), background="#eef2f7", foreground="#8b3a62")
        self.output.tag_configure("md_codeblock", font=("Consolas", 11), background="#f3f6fa", lmargin1=12, lmargin2=12)
        self.output.tag_configure("md_link", foreground="#315fba", underline=True)
        self.output.config(state="disabled")

        composer = tk.Frame(root, bg="#eef2f7", padx=28, pady=8)
        composer.pack(fill="x")
        self.input = tk.Entry(
            composer, font=("Segoe UI", 12), relief="flat",
            highlightbackground="#cbd5e1", highlightthickness=1,
        )
        self.input.pack(side="left", fill="x", expand=True, ipady=9, padx=(0, 8))
        self.input.bind("<Return>", lambda _event: self.send())
        self.send_button = self._button(composer, "Send", lambda: self.send())
        self.send_button.pack(side="left", padx=(0, 8))
        self.stop_button = tk.Button(
            composer, text="Stop", command=self.stop, bg="#6b7280", fg="white",
            activebackground="#4b5563", activeforeground="white", relief="flat",
            padx=14, pady=9, font=("Segoe UI", 10, "bold"), state="disabled",
        )
        self.stop_button.pack(side="left")
        self._append("progress", "Ask a question, for example: “Find messages from Alice about the release.”")

    @staticmethod
    def _button(parent: tk.Widget, text: str, command: Callable[[], None]) -> tk.Button:
        return tk.Button(
            parent, text=text, command=command, bg="#315fba", fg="white",
            activebackground="#264d9b", activeforeground="white", disabledforeground="#b7c8e7",
            relief="flat", padx=16, pady=9, font=("Segoe UI", 10, "bold"),
            cursor="hand2",
        )

    def _append(self, tag: str, text: str) -> None:
        self.output.config(state="normal")
        if tag == "assistant":
            self._append_markdown(text)
        else:
            self.output.insert("end", text.rstrip() + "\n\n", tag)
        self.output.config(state="disabled")
        self.output.yview_moveto(1)

    def _append_markdown(self, text: str) -> None:
        in_code_block = False
        for line in text.rstrip().splitlines():
            if line.strip().startswith("```"):
                in_code_block = not in_code_block
                continue
            if in_code_block:
                self.output.insert("end", line + "\n", ("assistant", "md_codeblock"))
                continue

            heading = re.match(r"^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$", line)
            if heading:
                level = min(len(heading.group(1)), 3)
                block_style = f"md_heading{level}"
                line = heading.group(2)
                self._insert_markdown_inline(line, block_style)
            else:
                list_item = re.match(r"^(\s*)([-*+]|\d+\.)\s+(.+)$", line)
                if list_item:
                    indent = "    " * (len(list_item.group(1)) // 2)
                    marker = "•" if list_item.group(2) in {"-", "*", "+"} else list_item.group(2)
                    self.output.insert("end", indent + marker + " ", "assistant")
                    line = list_item.group(3)
                self._insert_markdown_inline(line)
            self.output.insert("end", "\n", "assistant")
        self.output.insert("end", "\n", "assistant")

    def _insert_markdown_inline(self, text: str, block_style: str | None = None) -> None:
        styles = (("assistant", block_style) if block_style else ("assistant",))
        position = 0
        for match in _INLINE_MARKDOWN.finditer(text):
            if match.start() > position:
                self.output.insert("end", text[position:match.start()], styles)

            token = match.group()
            if token.startswith(("**", "__")):
                content, style = token[2:-2], "md_bold"
            elif token.startswith(("`",)):
                content, style = token[1:-1], "md_code"
            elif token.startswith(("*", "_")):
                content, style = token[1:-1], "md_italic"
            else:
                content, style = token[1:token.index("]")], "md_link"
            self.output.insert("end", content, (*styles, style))
            position = match.end()

        if position < len(text):
            self.output.insert("end", text[position:], styles)

    def send(self, prompt: str | None = None) -> None:
        if self.running:
            return
        text = prompt if prompt is not None else self.input.get().strip()
        if not text:
            return
        self._last_prompt = text
        self.input.delete(0, "end")
        self.running = True
        self.cancel_event.clear()
        self.status.set("Working...")
        self.daily_button.config(state="disabled")
        self.weekly_button.config(state="disabled")
        self.send_button.config(state="disabled")
        self.stop_button.config(state="normal")
        self._append("user", f"You: {text}")
        threading.Thread(
            target=_run_agent,
            args=(text, list(self.history), self.results, self.cancel_event),
            daemon=True,
        ).start()
        self.root.after(100, self._check_results)

    def stop(self) -> None:
        if self.running:
            self.cancel_event.set()
            self.status.set("Stopping...")

    def _check_results(self) -> None:
        try:
            kind, payload = self.results.get_nowait()
        except queue.Empty:
            if self.running:
                self.root.after(100, self._check_results)
            return

        if kind == "progress":
            self.status.set(str(payload))
            self.root.after(100, self._check_results)
            return

        self.running = False
        self.daily_button.config(state="normal")
        self.weekly_button.config(state="normal")
        self.send_button.config(state="normal")
        self.stop_button.config(state="disabled")
        result = payload
        answer = str(result.get("answer", "") or "")
        error = result.get("error")
        if error:
            self.status.set("Failed")
            self._append("error", answer)
        elif result.get("cancelled"):
            self.status.set("Stopped")
            self._append("progress", answer)
        else:
            self.status.set("Complete")
            self._append("assistant", answer)
        sources = result.get("sources", []) or []
        if sources:
            self._append("progress", "Sources:")
            for source in sources:
                subject = source.get("subject", "(no subject)")
                sender = source.get("sender", "(unknown sender)")
                received = source.get("received_time", "")
                message_id = source.get("message_id", "")
                store_id = source.get("store_id", "")
                truncation = " (body truncated)" if source.get("truncated") else ""
                self._append(
                    "source",
                    f"{subject} — {sender} — {received} — message_id={message_id}, store_id={store_id}{truncation}",
                )
        if result.get("truncated"):
            self._append("progress", "Warning: the result may be incomplete.")

        prompt = self.output_user_prompt
        if answer and not answer.startswith("Configured model"):
            self.history.append({"type": "human", "content": prompt})
            self.history.append({"type": "ai", "content": answer})

    @property
    def output_user_prompt(self) -> str:
        # Kept small: tests can inspect conversation state; send() is the authoritative source.
        return getattr(self, "_last_prompt", "")

    def start(self, kind: str) -> None:
        if kind == "daily":
            self.send("Generate todos from today's emails.")
        else:
            self.send("Summarize last week's email.")


def main() -> None:
    root = tk.Tk()
    EmailReportsApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
