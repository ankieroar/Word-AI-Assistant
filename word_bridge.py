"""Thread-safe Microsoft Word COM bridge using pywin32."""

from __future__ import annotations

import queue
import threading
from dataclasses import dataclass
from typing import Any, Callable, Optional

import pythoncom
import win32com.client


def _clean_word_text(text: str) -> str:
    """Normalize Word paragraph breaks and special control chars."""
    if not text:
        return ""
    # Word uses \r for paragraph breaks and \x07 for table cell markers
    return (
        text.replace("\r\n", "\n")
        .replace("\r", "\n")
        .replace("\x07", "")
        .replace("\x0b", "\n")
    )


def _to_word_text(text: str) -> str:
    """Convert standard newlines to Word paragraph breaks."""
    return text.replace("\r\n", "\r").replace("\n", "\r")


@dataclass
class WordStatus:
    connected: bool
    doc_name: str = ""
    selection_chars: int = 0
    error: str = ""


@dataclass
class InlinePrompt:
    prompt: str
    paragraph_start: int
    paragraph_end: int
    raw_text: str


class WordBridge:
    """Dedicated single-thread COM worker for safe Microsoft Word automation.

    All pywin32 calls are serialized onto one STA thread so the Tkinter UI and
    background streaming threads never run into COM apartment threading errors.
    """

    def __init__(self) -> None:
        self._tasks: "queue.Queue[tuple[Callable[[], Any], queue.Queue[tuple[bool, Any]]]]" = queue.Queue()
        self._stop = threading.Event()
        self._word: Any = None
        self._stream_range: Any = None
        self._thread = threading.Thread(target=self._worker_loop, name="WordCOMWorker", daemon=True)
        self._thread.start()

    def _worker_loop(self) -> None:
        pythoncom.CoInitialize()
        try:
            while not self._stop.is_set():
                try:
                    fn, result_q = self._tasks.get(timeout=0.2)
                except queue.Empty:
                    continue
                try:
                    res = fn()
                    result_q.put((True, res))
                except Exception as exc:
                    result_q.put((False, exc))
        finally:
            self._stream_range = None
            self._word = None
            pythoncom.CoUninitialize()

    def _call(self, fn: Callable[[], Any], timeout: float = 10.0) -> Any:
        result_q: "queue.Queue[tuple[bool, Any]]" = queue.Queue(maxsize=1)
        self._tasks.put((fn, result_q))
        ok, payload = result_q.get(timeout=timeout)
        if ok:
            return payload
        raise payload

    def close(self) -> None:
        self._stop.set()
        if self._thread.is_alive():
            self._thread.join(timeout=1.5)

    def _ensure_word(self, create_if_missing: bool = False) -> Any:
        if self._word is not None:
            try:
                _ = self._word.Documents.Count
                return self._word
            except Exception:
                self._word = None

        try:
            self._word = win32com.client.GetActiveObject("Word.Application")
            return self._word
        except Exception:
            if not create_if_missing:
                raise RuntimeError("Microsoft Word is not currently running.")
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = True
            if word.Documents.Count == 0:
                word.Documents.Add()
            self._word = word
            return word

    def _active_doc(self, create_if_missing: bool = False) -> Any:
        word = self._ensure_word(create_if_missing=create_if_missing)
        if word.Documents.Count == 0:
            if create_if_missing:
                return word.Documents.Add()
            raise RuntimeError("No open document in Microsoft Word.")
        return word.ActiveDocument

    def connect(self, create_if_missing: bool = True) -> WordStatus:
        def _do() -> WordStatus:
            doc = self._active_doc(create_if_missing=create_if_missing)
            sel_text = _clean_word_text(self._word.Selection.Text)
            return WordStatus(connected=True, doc_name=str(doc.Name), selection_chars=len(sel_text.strip()))

        try:
            return self._call(_do, timeout=15.0)
        except Exception as exc:
            return WordStatus(connected=False, error=str(exc))

    def get_status(self) -> WordStatus:
        def _do() -> WordStatus:
            word = self._ensure_word(create_if_missing=False)
            if word.Documents.Count == 0:
                return WordStatus(connected=False, error="No document open.")
            doc = word.ActiveDocument
            sel_len = 0
            try:
                sel_len = len(_clean_word_text(word.Selection.Text).strip())
            except Exception:
                sel_len = 0
            return WordStatus(connected=True, doc_name=str(doc.Name), selection_chars=sel_len)

        try:
            return self._call(_do, timeout=3.0)
        except Exception as exc:
            return WordStatus(connected=False, error=str(exc))

    def get_selection_text(self) -> str:
        def _do() -> str:
            self._active_doc(create_if_missing=False)
            return _clean_word_text(self._word.Selection.Text).strip()

        return self._call(_do, timeout=5.0)

    def get_document_text(self, max_chars: int = 12000) -> str:
        def _do() -> str:
            doc = self._active_doc(create_if_missing=False)
            text = _clean_word_text(doc.Content.Text).strip()
            if len(text) > max_chars:
                return text[:max_chars] + "\n...[truncated]..."
            return text

        return self._call(_do, timeout=8.0)

    def get_current_paragraph_text(self) -> str:
        def _do() -> str:
            self._active_doc(create_if_missing=False)
            para = self._word.Selection.Paragraphs(1)
            return _clean_word_text(para.Range.Text).strip()

        return self._call(_do, timeout=5.0)

    def scan_inline_prompt(self, prefix: str = ">>", end_marker: str = ";;") -> Optional[InlinePrompt]:
        """Find the first paragraph starting with `prefix` and ending with `end_marker`."""

        def _do() -> Optional[InlinePrompt]:
            doc = self._active_doc(create_if_missing=False)
            # Search using Word's Find or scan paragraphs if doc is reasonably sized.
            # Scanning from the end lets the newest prompt at the bottom trigger first.
            count = doc.Paragraphs.Count
            limit = max(1, count - 250)
            for idx in range(count, limit - 1, -1):
                para = doc.Paragraphs(idx)
                raw = _clean_word_text(para.Range.Text)
                stripped = raw.strip()
                if not stripped:
                    continue
                if stripped.startswith(prefix) and stripped.endswith(end_marker):
                    prompt = stripped[len(prefix) : len(stripped) - len(end_marker)].strip()
                    if prompt:
                        return InlinePrompt(
                            prompt=prompt,
                            paragraph_start=int(para.Range.Start),
                            paragraph_end=int(para.Range.End),
                            raw_text=stripped,
                        )
            return None

        try:
            return self._call(_do, timeout=4.0)
        except Exception:
            return None

    def prepare_inline_stream(self, inline: InlinePrompt, prefix_replacement: str = "Prompt: ") -> None:
        """Replace the trigger markers and position the stream range on a new line below."""

        def _do() -> None:
            doc = self._active_doc(create_if_missing=False)
            # Exclude the trailing paragraph mark so Word keeps paragraph formatting intact
            end_pos = max(inline.paragraph_start, inline.paragraph_end - 1)
            p_range = doc.Range(inline.paragraph_start, end_pos)
            cleaned_prompt_line = f"{prefix_replacement}{inline.prompt}"
            p_range.Text = cleaned_prompt_line
            p_range.Collapse(0)  # wdCollapseEnd
            p_range.InsertParagraphAfter()
            p_range.Collapse(0)
            self._stream_range = doc.Range(p_range.Start, p_range.Start)
            try:
                self._stream_range.Select()
            except Exception:
                pass

        self._call(_do, timeout=8.0)

    def begin_stream(self, mode: str = "cursor") -> None:
        """Prepare a live streaming insertion point inside the active Word document.

        mode:
            - "cursor": insert at current caret (or after selection if text is selected)
            - "replace": replace currently selected text with the streamed answer
            - "end": append at the very end of the document
        """

        def _do() -> None:
            doc = self._active_doc(create_if_missing=True)
            if mode == "end":
                end_pos = max(0, doc.Content.End - 1)
                rng = doc.Range(end_pos, end_pos)
                if doc.Content.Text.strip():
                    rng.InsertParagraphAfter()
                    rng.Collapse(0)
                self._stream_range = doc.Range(rng.Start, rng.Start)
                return

            sel = self._word.Selection
            if mode == "replace":
                rng = sel.Range.Duplicate
                rng.Text = ""
                rng.Collapse(1)  # wdCollapseStart
                self._stream_range = rng
                return

            # Default "cursor": collapse selection to its end without deleting selected text
            rng = sel.Range.Duplicate
            has_selection = rng.End > rng.Start
            rng.Collapse(0)  # wdCollapseEnd
            if has_selection:
                rng.InsertParagraphAfter()
                rng.Collapse(0)
            self._stream_range = rng

        self._call(_do, timeout=8.0)

    def append_stream_text(self, delta: str) -> None:
        """Append a streamed text chunk directly at the active stream range."""
        if not delta:
            return

        def _do() -> None:
            if self._stream_range is None:
                return
            text = _to_word_text(delta)
            rng = self._stream_range
            rng.InsertAfter(text)
            rng.Collapse(0)  # wdCollapseEnd
            try:
                self._word.ActiveWindow.ScrollIntoView(rng, True)
            except Exception:
                pass

        self._call(_do, timeout=5.0)

    def finish_stream(self, add_trailing_newline: bool = False) -> None:
        def _do() -> None:
            if self._stream_range is not None and add_trailing_newline:
                self._stream_range.InsertAfter("\r")
                self._stream_range.Collapse(0)
            self._stream_range = None

        try:
            self._call(_do, timeout=5.0)
        except Exception:
            pass

    def insert_text(self, text: str, mode: str = "cursor") -> None:
        """One-shot insert into Word."""
        self.begin_stream(mode=mode)
        self.append_stream_text(text)
        self.finish_stream(add_trailing_newline=False)
