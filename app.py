"""Interactive real-time AI assistant for Microsoft Word powered by Antigravity."""

from __future__ import annotations

import argparse
import ctypes
import ctypes.wintypes
import queue
import threading
import time
import tkinter as tk
from tkinter import messagebox, ttk
from typing import List, Optional, Tuple

from agy_client import DEFAULT_MODELS, AgyClient
from tray import SystemTrayIcon
from word_bridge import InlinePrompt, WordBridge


# Color palette (modern dark slate)
BG = "#14171f"
SURFACE = "#1c212c"
SURFACE_ALT = "#242b38"
BORDER = "#2f3747"
TEXT = "#e6ebf5"
TEXT_MUTED = "#94a0b8"
ACCENT = "#4f8cff"
ACCENT_HOVER = "#669cff"
GREEN = "#3dd68c"
AMBER = "#f5b841"
RED = "#ff6b6b"
USER_TAG = "#7ab0ff"
AI_TAG = "#5be3a5"

WM_HOTKEY = 0x0312
MOD_ALT = 0x0001
MOD_CONTROL = 0x0002
MOD_NOREPEAT = 0x4000
VK_SPACE = 0x20
VK_A = 0x41
HOTKEY_RUN_ID = 1
HOTKEY_TOGGLE_ID = 2
SINGLE_INSTANCE_MUTEX = "Local\\WordAIAssistantAntigravityMutex"
ERROR_ALREADY_EXISTS = 183


def acquire_single_instance_mutex():
    """Return a mutex handle if this is the only running instance, else None."""
    kernel32 = ctypes.windll.kernel32
    handle = kernel32.CreateMutexW(None, False, SINGLE_INSTANCE_MUTEX)
    if not handle:
        return None
    if kernel32.GetLastError() == ERROR_ALREADY_EXISTS:
        kernel32.CloseHandle(handle)
        return None
    return handle


def build_word_prompt(
    user_prompt: str,
    context_text: str = "",
    context_label: str = "",
    for_document_insert: bool = True,
) -> str:
    """Wrap the user's prompt so Antigravity responds cleanly and directly."""
    parts = [
        "You are an interactive writing and study assistant embedded inside Microsoft Word.",
        "Answer directly with plain, well-structured text suitable for a Word document.",
        "Do NOT call any file, terminal, browser, or workspace tools unless the user explicitly asks to inspect local files.",
    ]
    if for_document_insert:
        parts.append("Avoid unnecessary markdown fences or preamble like 'Sure, here is...'.")
    if context_text.strip():
        label = context_label or "Document context"
        parts.append(f"\n[{label}]:\n{context_text.strip()}\n")
    parts.append(f"\n[User request]:\n{user_prompt.strip()}")
    return "\n".join(parts)


class GlobalHotkeyListener:
    """Lightweight Windows global hotkey listener for Ctrl+Alt+Space and Ctrl+Alt+A."""

    def __init__(self, on_run, on_toggle) -> None:
        self._on_run = on_run
        self._on_toggle = on_toggle
        self._stop = threading.Event()
        self._thread_id: Optional[int] = None
        self.active = False
        self._thread = threading.Thread(target=self._run, name="HotkeyThread", daemon=True)
        self._thread.start()

    def _run(self) -> None:
        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32
        self._thread_id = kernel32.GetCurrentThreadId()
        mods = MOD_CONTROL | MOD_ALT | MOD_NOREPEAT
        run_ok = bool(user32.RegisterHotKey(None, HOTKEY_RUN_ID, mods, VK_SPACE))
        toggle_ok = bool(user32.RegisterHotKey(None, HOTKEY_TOGGLE_ID, mods, VK_A))
        self.active = run_ok or toggle_ok
        if not self.active:
            return
        msg = ctypes.wintypes.MSG()
        try:
            while not self._stop.is_set():
                ret = user32.GetMessageW(ctypes.byref(msg), None, 0, 0)
                if ret <= 0:
                    break
                if msg.message == WM_HOTKEY:
                    if msg.wParam == HOTKEY_RUN_ID:
                        self._on_run()
                    elif msg.wParam == HOTKEY_TOGGLE_ID:
                        self._on_toggle()
        finally:
            if run_ok:
                user32.UnregisterHotKey(None, HOTKEY_RUN_ID)
            if toggle_ok:
                user32.UnregisterHotKey(None, HOTKEY_TOGGLE_ID)
            self.active = False

    def stop(self) -> None:
        self._stop.set()
        if self._thread_id is not None:
            ctypes.windll.user32.PostThreadMessageW(self._thread_id, 0x0012, 0, 0)  # WM_QUIT
        if self._thread.is_alive():
            self._thread.join(timeout=1.0)


class WordAIAssistantApp:
    def __init__(self, root: tk.Tk, start_hidden: bool = True) -> None:
        self.root = root
        self.root.title("Word AI Assistant — Antigravity")
        self.root.geometry("460x720")
        self.root.minsize(380, 520)
        self.root.configure(bg=BG)

        self.word = WordBridge()
        self.agy = AgyClient()

        self.ui_queue: "queue.Queue[tuple]" = queue.Queue()
        self.models: List[Tuple[str, str]] = list(DEFAULT_MODELS)
        self.model_label_to_id = {label: mid for mid, label in self.models}

        self.streaming = False
        self.last_answer = ""
        self.word_connected = False
        self.word_doc_name = ""
        self.pending_context = ""
        self.pending_context_label = ""
        self._poll_busy = False
        self._stream_start_time = 0.0
        self._panel_visible = not start_hidden

        # Tk variables
        self.always_on_top_var = tk.BooleanVar(value=True)
        self.stream_to_word_var = tk.BooleanVar(value=True)
        self.auto_watch_var = tk.BooleanVar(value=True)
        self.insert_mode_var = tk.StringVar(value="cursor")
        self.model_var = tk.StringVar(value=self.models[0][1])

        self.root.attributes("-topmost", True)
        self._setup_styles()
        self._build_ui()

        self.hotkey = GlobalHotkeyListener(
            on_run=lambda: self.ui_queue.put(("hotkey_run", None)),
            on_toggle=lambda: self.ui_queue.put(("hotkey_toggle", None)),
        )
        self.tray = SystemTrayIcon(
            tooltip="Word AI Assistant — Background (Ctrl+Alt+Space / Ctrl+Alt+A)",
            on_toggle_panel=lambda: self.ui_queue.put(("hotkey_toggle", None)),
            on_toggle_watch=lambda: self.ui_queue.put(("toggle_watch", None)),
            on_new_chat=lambda: self.ui_queue.put(("new_chat", None)),
            on_quit=lambda: self.ui_queue.put(("quit", None)),
            get_watch_state=lambda: bool(self.auto_watch_var.get()),
            get_panel_visible=lambda: self._panel_visible,
        )

        # Start withdrawn (hidden in background tray) by default
        if start_hidden:
            self.root.withdraw()

        # Initial checks
        self.root.after(100, self._drain_ui_queue)
        self.root.after(400, self._poll_word_loop)
        self._load_models_async()
        self._append_system_message(
            "Running in the background! Type >> your prompt;; directly inside Word, "
            "press Ctrl+Alt+Space to run a selection/prompt, or Ctrl+Alt+A to toggle this panel."
        )
        if not self.agy.is_available():
            self._append_system_message(
                "Warning: `agy.exe` was not found. Make sure Antigravity CLI is installed and signed in."
            )

        self.root.protocol("WM_DELETE_WINDOW", self._hide_panel)

    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TCombobox", fieldbackground=SURFACE_ALT, background=SURFACE_ALT, foreground=TEXT, arrowcolor=TEXT)
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", SURFACE_ALT)],
            selectbackground=[("readonly", SURFACE_ALT)],
            selectforeground=[("readonly", TEXT)],
        )

    def _build_ui(self) -> None:
        # Header bar
        header = tk.Frame(self.root, bg=SURFACE, padx=12, pady=10, highlightbackground=BORDER, highlightthickness=1)
        header.pack(fill="x")

        title_row = tk.Frame(header, bg=SURFACE)
        title_row.pack(fill="x")

        tk.Label(
            title_row,
            text="Word AI Assistant",
            bg=SURFACE,
            fg=TEXT,
            font=("Segoe UI", 12, "bold"),
        ).pack(side="left")

        self.status_badge = tk.Label(
            title_row,
            text="● Checking Word…",
            bg=SURFACE,
            fg=AMBER,
            font=("Segoe UI", 9),
        )
        self.status_badge.pack(side="right")

        btn_row = tk.Frame(header, bg=SURFACE)
        btn_row.pack(fill="x", pady=(8, 0))

        self.btn_connect = self._make_button(btn_row, "Open / Attach Word", self._on_connect_word)
        self.btn_connect.pack(side="left")

        self._make_button(btn_row, "Quit", self._on_quit, bg=SURFACE_ALT, fg=RED).pack(side="right", padx=(6, 0))
        self._make_button(btn_row, "Hide", self._hide_panel).pack(side="right", padx=(6, 0))

        tk.Checkbutton(
            btn_row,
            text="Always on top",
            variable=self.always_on_top_var,
            command=self._on_toggle_topmost,
            bg=SURFACE,
            fg=TEXT_MUTED,
            selectcolor=SURFACE_ALT,
            activebackground=SURFACE,
            activeforeground=TEXT,
            font=("Segoe UI", 9),
            bd=0,
            highlightthickness=0,
        ).pack(side="right")

        # Controls card
        controls = tk.Frame(self.root, bg=SURFACE, padx=12, pady=8, highlightbackground=BORDER, highlightthickness=1)
        controls.pack(fill="x", padx=10, pady=(8, 4))

        model_row = tk.Frame(controls, bg=SURFACE)
        model_row.pack(fill="x")

        tk.Label(model_row, text="Model:", bg=SURFACE, fg=TEXT_MUTED, font=("Segoe UI", 9)).pack(side="left")
        self.model_combo = ttk.Combobox(
            model_row,
            textvariable=self.model_var,
            values=[label for _, label in self.models],
            state="readonly",
            font=("Segoe UI", 9),
        )
        self.model_combo.pack(side="left", fill="x", expand=True, padx=(8, 0))

        opt_row = tk.Frame(controls, bg=SURFACE)
        opt_row.pack(fill="x", pady=(8, 0))

        tk.Checkbutton(
            opt_row,
            text="Stream to Word",
            variable=self.stream_to_word_var,
            bg=SURFACE,
            fg=TEXT,
            selectcolor=SURFACE_ALT,
            activebackground=SURFACE,
            activeforeground=TEXT,
            font=("Segoe UI", 9),
            bd=0,
            highlightthickness=0,
        ).pack(side="left")

        tk.Checkbutton(
            opt_row,
            text="Watch >> … ;;",
            variable=self.auto_watch_var,
            bg=SURFACE,
            fg=TEXT,
            selectcolor=SURFACE_ALT,
            activebackground=SURFACE,
            activeforeground=TEXT,
            font=("Segoe UI", 9),
            bd=0,
            highlightthickness=0,
        ).pack(side="left", padx=(10, 0))

        mode_row = tk.Frame(controls, bg=SURFACE)
        mode_row.pack(fill="x", pady=(6, 0))
        tk.Label(mode_row, text="Insert:", bg=SURFACE, fg=TEXT_MUTED, font=("Segoe UI", 9)).pack(side="left")
        for text, val in [("At cursor", "cursor"), ("Replace sel", "replace"), ("Doc end", "end")]:
            tk.Radiobutton(
                mode_row,
                text=text,
                variable=self.insert_mode_var,
                value=val,
                bg=SURFACE,
                fg=TEXT_MUTED,
                selectcolor=SURFACE_ALT,
                activebackground=SURFACE,
                activeforeground=TEXT,
                font=("Segoe UI", 9),
                bd=0,
                highlightthickness=0,
            ).pack(side="left", padx=(8, 0))

        # Transcript area
        chat_frame = tk.Frame(self.root, bg=BG, padx=10, pady=4)
        chat_frame.pack(fill="both", expand=True)

        self.transcript = tk.Text(
            chat_frame,
            wrap="word",
            bg=SURFACE,
            fg=TEXT,
            insertbackground=TEXT,
            relief="flat",
            padx=10,
            pady=10,
            font=("Segoe UI", 10),
            highlightbackground=BORDER,
            highlightthickness=1,
            state="disabled",
        )
        scrollbar = tk.Scrollbar(chat_frame, command=self.transcript.yview, bg=SURFACE)
        self.transcript.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.transcript.pack(side="left", fill="both", expand=True)

        self.transcript.tag_configure("user_label", foreground=USER_TAG, font=("Segoe UI", 9, "bold"), spacing1=8)
        self.transcript.tag_configure("ai_label", foreground=AI_TAG, font=("Segoe UI", 9, "bold"), spacing1=8)
        self.transcript.tag_configure("sys_msg", foreground=TEXT_MUTED, font=("Segoe UI", 9, "italic"), spacing1=4, spacing3=4)
        self.transcript.tag_configure("body", foreground=TEXT, font=("Segoe UI", 10), spacing3=4)
        self.transcript.tag_configure("meta", foreground=TEXT_MUTED, font=("Segoe UI", 8), spacing3=6)
        self.transcript.tag_configure("err", foreground=RED, font=("Segoe UI", 9), spacing1=4, spacing3=4)

        # Quick Word action bar
        actions = tk.Frame(self.root, bg=BG, padx=10)
        actions.pack(fill="x", pady=(4, 2))

        self._make_button(actions, "Use Selection", self._on_use_selection).pack(side="left", padx=(0, 4))
        self._make_button(actions, "Use Doc", self._on_use_doc).pack(side="left", padx=(0, 4))
        self._make_button(actions, "Insert Last", lambda: self._on_insert_last("cursor")).pack(side="left", padx=(0, 4))
        self._make_button(actions, "Replace", lambda: self._on_insert_last("replace")).pack(side="left", padx=(0, 4))
        self._make_button(actions, "New Chat", self._on_new_chat).pack(side="right")

        # Attached context indicator
        self.context_bar = tk.Label(
            self.root,
            text="",
            bg=BG,
            fg=AMBER,
            font=("Segoe UI", 8),
            anchor="w",
            padx=12,
        )
        self.context_bar.pack(fill="x")

        # Prompt input area
        input_card = tk.Frame(self.root, bg=SURFACE, padx=10, pady=8, highlightbackground=BORDER, highlightthickness=1)
        input_card.pack(fill="x", padx=10, pady=(2, 10))

        self.prompt_box = tk.Text(
            input_card,
            height=3,
            wrap="word",
            bg=SURFACE_ALT,
            fg=TEXT,
            insertbackground=TEXT,
            relief="flat",
            padx=8,
            pady=6,
            font=("Segoe UI", 10),
        )
        self.prompt_box.pack(fill="x")
        self.prompt_box.bind("<Return>", self._on_enter_key)

        footer_row = tk.Frame(input_card, bg=SURFACE)
        footer_row.pack(fill="x", pady=(6, 0))

        self.footer_status = tk.Label(
            footer_row,
            text="Enter to send • Shift+Enter newline • >> prompt;; in Word",
            bg=SURFACE,
            fg=TEXT_MUTED,
            font=("Segoe UI", 8),
        )
        self.footer_status.pack(side="left")

        self.btn_stop = self._make_button(footer_row, "Stop", self._on_stop, bg=RED, fg="#ffffff")
        self.btn_send = self._make_button(footer_row, "Send", self._on_send_click, bg=ACCENT, fg="#ffffff", bold=True)
        self.btn_send.pack(side="right")

    def _make_button(
        self,
        parent: tk.Widget,
        text: str,
        command,
        bg: str = SURFACE_ALT,
        fg: str = TEXT,
        bold: bool = False,
    ) -> tk.Button:
        font = ("Segoe UI", 9, "bold" if bold else "normal")
        return tk.Button(
            parent,
            text=text,
            command=command,
            bg=bg,
            fg=fg,
            activebackground=ACCENT_HOVER if bg == ACCENT else BORDER,
            activeforeground="#ffffff",
            relief="flat",
            padx=9,
            pady=4,
            font=font,
            cursor="hand2",
            bd=0,
        )

    def _on_toggle_topmost(self) -> None:
        self.root.attributes("-topmost", bool(self.always_on_top_var.get()))

    def _on_connect_word(self) -> None:
        def _task() -> None:
            status = self.word.connect(create_if_missing=True)
            self.ui_queue.put(("word_status", status))
            if status.connected:
                self.ui_queue.put(("sys", f"Attached to Word document: {status.doc_name}"))
            else:
                self.ui_queue.put(("err", f"Could not attach to Word: {status.error}"))

        threading.Thread(target=_task, daemon=True).start()

    def _load_models_async(self) -> None:
        def _task() -> None:
            models = self.agy.list_models()
            self.ui_queue.put(("models", models))

        threading.Thread(target=_task, daemon=True).start()

    def _selected_model_id(self) -> str:
        return self.model_label_to_id.get(self.model_var.get(), "gemini-helium-medium")

    def _on_enter_key(self, event: tk.Event) -> str:
        if event.state & 0x0001:  # Shift held -> newline
            return ""
        self._on_send_click()
        return "break"

    def _on_use_selection(self) -> None:
        try:
            text = self.word.get_selection_text()
        except Exception as exc:
            self._append_error(f"Could not read selection: {exc}")
            return
        if not text:
            self._append_system_message("No text is currently selected in Word.")
            return
        self.pending_context = text
        self.pending_context_label = f"Selected text ({len(text)} chars)"
        self.context_bar.configure(text=f"Attached: {self.pending_context_label}  (sent with next prompt)")
        self.prompt_box.focus_set()

    def _on_use_doc(self) -> None:
        try:
            text = self.word.get_document_text(max_chars=12000)
        except Exception as exc:
            self._append_error(f"Could not read document: {exc}")
            return
        if not text:
            self._append_system_message("The active Word document is empty.")
            return
        self.pending_context = text
        self.pending_context_label = f"Document content ({len(text)} chars)"
        self.context_bar.configure(text=f"Attached: {self.pending_context_label}  (sent with next prompt)")
        self.prompt_box.focus_set()

    def _on_insert_last(self, mode: str) -> None:
        if not self.last_answer.strip():
            self._append_system_message("No answer yet to insert.")
            return
        try:
            self.word.insert_text(self.last_answer.strip(), mode=mode)
            self._append_system_message(f"Inserted last answer ({mode}).")
        except Exception as exc:
            self._append_error(f"Insert failed: {exc}")

    def _on_new_chat(self) -> None:
        if self.streaming:
            self._on_stop()
        self.agy.reset_conversation()
        self.pending_context = ""
        self.pending_context_label = ""
        self.context_bar.configure(text="")
        self._append_system_message("Started a new Antigravity conversation.")

    def _on_stop(self) -> None:
        self.agy.cancel()
        self.footer_status.configure(text="Stopping…")

    def _on_send_click(self) -> None:
        if self.streaming:
            return
        raw_prompt = self.prompt_box.get("1.0", "end").strip()
        if not raw_prompt:
            return
        self.prompt_box.delete("1.0", "end")

        ctx = self.pending_context
        ctx_label = self.pending_context_label
        self.pending_context = ""
        self.pending_context_label = ""
        self.context_bar.configure(text="")

        write_to_word = bool(self.stream_to_word_var.get()) and self.word_connected
        self._start_prompt_stream(
            display_prompt=raw_prompt,
            context_text=ctx,
            context_label=ctx_label,
            write_to_word=write_to_word,
            word_mode=self.insert_mode_var.get(),
            inline_prompt=None,
        )

    def _handle_hotkey(self) -> None:
        """Ctrl+Alt+Space: run current >> paragraph OR selected text directly inside Word."""
        if self.streaming or not self.word_connected:
            return
        try:
            para = self.word.get_current_paragraph_text()
            if para.startswith(">>"):
                prompt = para[2:].rstrip(";").strip()
                if prompt:
                    inline = self.word.scan_inline_prompt(prefix=">>", end_marker=";;")
                    if inline is not None:
                        self._trigger_inline_prompt(inline)
                        return
                    self._start_prompt_stream(
                        display_prompt=f"[Inline] {prompt}",
                        context_text="",
                        context_label="",
                        write_to_word=True,
                        word_mode="cursor",
                        inline_prompt=None,
                        actual_prompt=prompt,
                    )
                    return

            sel = self.word.get_selection_text()
            if sel:
                self._start_prompt_stream(
                    display_prompt=f"[Selection] {sel[:120]}{'…' if len(sel) > 120 else ''}",
                    context_text="",
                    context_label="",
                    write_to_word=True,
                    word_mode="cursor",
                    inline_prompt=None,
                    actual_prompt=sel,
                )
        except Exception as exc:
            self._append_error(f"Hotkey error: {exc}")

    def _trigger_inline_prompt(self, inline: InlinePrompt) -> None:
        if self.streaming:
            return
        self._start_prompt_stream(
            display_prompt=f"[Word inline] {inline.prompt}",
            context_text="",
            context_label="",
            write_to_word=True,
            word_mode="inline",
            inline_prompt=inline,
            actual_prompt=inline.prompt,
        )

    def _start_prompt_stream(
        self,
        display_prompt: str,
        context_text: str,
        context_label: str,
        write_to_word: bool,
        word_mode: str,
        inline_prompt: Optional[InlinePrompt],
        actual_prompt: Optional[str] = None,
    ) -> None:
        self.streaming = True
        self._stream_start_time = time.perf_counter()
        self.last_answer = ""
        self.btn_send.pack_forget()
        self.btn_stop.pack(side="right")

        model_id = self._selected_model_id()
        model_label = self.model_var.get()
        self.footer_status.configure(text=f"Streaming from {model_label}…")
        self.tray.update_tooltip(f"Word AI Assistant — Streaming from {model_label}…")

        self._append_user_message(display_prompt)
        self._append_ai_header(model_label)

        full_prompt = build_word_prompt(
            user_prompt=actual_prompt or display_prompt,
            context_text=context_text,
            context_label=context_label,
            for_document_insert=write_to_word,
        )

        def _worker() -> None:
            word_ready = False
            if write_to_word:
                try:
                    if inline_prompt is not None:
                        self.word.prepare_inline_stream(inline_prompt)
                    else:
                        self.word.begin_stream(mode=word_mode)
                    word_ready = True
                except Exception as exc:
                    self.ui_queue.put(("err", f"Word insert unavailable (streaming to panel only): {exc}"))

            def _on_delta(delta: str) -> None:
                self.ui_queue.put(("delta", delta))
                if word_ready:
                    try:
                        self.word.append_stream_text(delta)
                    except Exception:
                        pass

            def _on_done(result) -> None:
                if word_ready:
                    self.word.finish_stream(add_trailing_newline=True)
                self.ui_queue.put(("done", result))

            def _on_error(msg: str) -> None:
                if word_ready:
                    self.word.finish_stream(add_trailing_newline=False)
                self.ui_queue.put(("stream_err", msg))

            self.agy.stream_prompt(
                prompt=full_prompt,
                model=model_id,
                continue_conversation=True,
                on_delta=_on_delta,
                on_done=_on_done,
                on_error=_on_error,
            )

        threading.Thread(target=_worker, daemon=True).start()

    def _poll_word_loop(self) -> None:
        if not self._poll_busy:
            self._poll_busy = True

            def _task() -> None:
                try:
                    status = self.word.get_status()
                    self.ui_queue.put(("word_status", status))
                    if status.connected and self.auto_watch_var.get() and not self.streaming:
                        inline = self.word.scan_inline_prompt(prefix=">>", end_marker=";;")
                        if inline is not None:
                            self.ui_queue.put(("inline", inline))
                finally:
                    self.ui_queue.put(("poll_done", None))

            threading.Thread(target=_task, daemon=True).start()

        self.root.after(850, self._poll_word_loop)

    def _drain_ui_queue(self) -> None:
        try:
            while True:
                kind, payload = self.ui_queue.get_nowait()
                if kind == "word_status":
                    self._update_word_status(payload)
                elif kind == "models":
                    self.models = payload
                    self.model_label_to_id = {label: mid for mid, label in payload}
                    self.model_combo.configure(values=[label for _, label in payload])
                    if self.model_var.get() not in self.model_label_to_id and payload:
                        self.model_var.set(payload[0][1])
                elif kind == "inline":
                    self._trigger_inline_prompt(payload)
                elif kind in ("hotkey", "hotkey_run"):
                    self._handle_hotkey()
                elif kind == "hotkey_toggle":
                    self._toggle_panel()
                elif kind == "toggle_watch":
                    self.auto_watch_var.set(not bool(self.auto_watch_var.get()))
                elif kind == "new_chat":
                    self._on_new_chat()
                elif kind == "quit":
                    self._on_quit()
                    return
                elif kind == "delta":
                    self.last_answer += payload
                    self._append_text(payload, "body")
                elif kind == "done":
                    elapsed = time.perf_counter() - self._stream_start_time
                    tag = "Stopped" if payload.status == "CANCELLED" else f"Done in {elapsed:.1f}s"
                    self._append_text(f"\n[{tag}]\n", "meta")
                    self._finish_streaming(tag)
                elif kind == "stream_err":
                    self._append_error(str(payload))
                    self._finish_streaming("Error")
                elif kind == "sys":
                    self._append_system_message(str(payload))
                elif kind == "err":
                    self._append_error(str(payload))
                elif kind == "poll_done":
                    self._poll_busy = False
        except queue.Empty:
            pass
        self.root.after(30, self._drain_ui_queue)

    def _update_word_status(self, status) -> None:
        self.word_connected = bool(status.connected)
        self.word_doc_name = status.doc_name or ""
        if status.connected:
            short = status.doc_name if len(status.doc_name) <= 22 else status.doc_name[:19] + "…"
            self.status_badge.configure(text=f"● {short}", fg=GREEN)
            if not self.streaming:
                self.tray.update_tooltip(f"Word AI Assistant — {short}")
        else:
            self.status_badge.configure(text="● Word not open", fg=AMBER)
            if not self.streaming:
                self.tray.update_tooltip("Word AI Assistant — Waiting for Word")

    def _finish_streaming(self, status_text: str) -> None:
        self.streaming = False
        self.btn_stop.pack_forget()
        self.btn_send.pack(side="right")
        self.footer_status.configure(text=f"{status_text} • Enter to send • >> prompt;; in Word")
        if self.word_connected and self.word_doc_name:
            self.tray.update_tooltip(f"Word AI Assistant — {self.word_doc_name}")
        else:
            self.tray.update_tooltip("Word AI Assistant — Waiting for Word")

    def _show_panel(self) -> None:
        self._panel_visible = True
        self.root.deiconify()
        self.root.lift()
        self.root.attributes("-topmost", bool(self.always_on_top_var.get()))
        try:
            self.root.focus_force()
            self.prompt_box.focus_set()
        except Exception:
            pass

    def _hide_panel(self) -> None:
        self._panel_visible = False
        self.root.withdraw()

    def _toggle_panel(self) -> None:
        if self._panel_visible:
            self._hide_panel()
        else:
            self._show_panel()

    def _append_text(self, text: str, tag: str) -> None:
        self.transcript.configure(state="normal")
        self.transcript.insert("end", text, tag)
        self.transcript.see("end")
        self.transcript.configure(state="disabled")

    def _append_user_message(self, text: str) -> None:
        self._append_text(f"\nYou\n", "user_label")
        self._append_text(f"{text}\n", "body")

    def _append_ai_header(self, model_label: str) -> None:
        self._append_text(f"{model_label}\n", "ai_label")

    def _append_system_message(self, text: str) -> None:
        self._append_text(f"{text}\n", "sys_msg")

    def _append_error(self, text: str) -> None:
        self._append_text(f"Error: {text}\n", "err")

    def _on_quit(self) -> None:
        self.agy.cancel()
        self.hotkey.stop()
        self.tray.stop()
        self.word.close()
        self.root.destroy()

    def _on_close(self) -> None:
        self._on_quit()


def main() -> None:
    parser = argparse.ArgumentParser(description="Word AI Assistant (Antigravity)")
    parser.add_argument("--show", action="store_true", help="Show the companion panel immediately on startup")
    args = parser.parse_args()

    mutex = acquire_single_instance_mutex()
    if mutex is None:
        return

    try:
        root = tk.Tk()
        WordAIAssistantApp(root, start_hidden=not args.show)
        root.mainloop()
    finally:
        ctypes.windll.kernel32.CloseHandle(mutex)


if __name__ == "__main__":
    main()
