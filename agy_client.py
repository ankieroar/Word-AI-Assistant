"""Streaming client for Antigravity CLI (`agy`) using the user's signed-in plan."""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import threading
from dataclasses import dataclass
from typing import Callable, List, Optional, Tuple


DEFAULT_MODELS: List[Tuple[str, str]] = [
    ("gemini-helium-medium", "Gemini Helium (Medium)"),
    ("gemini-helium-high", "Gemini Helium (High)"),
    ("gemini-helium-low", "Gemini Helium (Low)"),
    ("gemini-4-neon-medium", "Gemini Neon (Medium)"),
    ("gemini-4-neon-high", "Gemini Neon (High)"),
    ("gemini-4-neon-low", "Gemini Neon (Low)"),
    ("gemini-4-carbon-medium", "Gemini Carbon (Medium)"),
    ("gemini-4-carbon-high", "Gemini Carbon (High)"),
    ("gemini-4-hydrogen-medium", "Gemini Hydrogen (Medium)"),
    ("gemini-pro-orchestrator-neon", "Orchestrator (Neon)"),
    ("claude-sonnet-5-5-medium", "Claude Sonnet 5.5 (Medium)"),
    ("claude-opus-5-5-medium", "Claude Opus 5.5 (Medium)"),
]


def find_agy_executable() -> Optional[str]:
    """Locate the installed `agy` executable on Windows."""
    found = shutil.which("agy")
    if found:
        return found
    candidate = os.path.expandvars(r"%LOCALAPPDATA%\agy\bin\agy.exe")
    if os.path.isfile(candidate):
        return candidate
    return None


@dataclass
class StreamResult:
    conversation_id: Optional[str]
    response: str
    status: str
    duration_seconds: float = 0.0


class AgyClient:
    """Runs `agy --output-format stream-json` and emits real-time text deltas."""

    def __init__(self, executable: Optional[str] = None) -> None:
        self.executable = executable or find_agy_executable()
        self.conversation_id: Optional[str] = None
        self._lock = threading.Lock()
        self._process: Optional[subprocess.Popen[str]] = None
        self._cancelled = False

    def is_available(self) -> bool:
        return bool(self.executable and os.path.isfile(self.executable))

    def reset_conversation(self) -> None:
        self.conversation_id = None

    def cancel(self) -> None:
        with self._lock:
            self._cancelled = True
            proc = self._process
        if proc is not None and proc.poll() is None:
            try:
                proc.terminate()
            except Exception:
                pass

    def list_models(self, timeout: float = 15.0) -> List[Tuple[str, str]]:
        """Query `agy models` for the user's available models; falls back to defaults."""
        if not self.is_available():
            return list(DEFAULT_MODELS)
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        try:
            proc = subprocess.run(
                [self.executable, "models"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout,
                creationflags=creationflags,
            )
            models: List[Tuple[str, str]] = []
            for line in proc.stdout.splitlines():
                line = line.strip()
                if not line or line.lower().startswith("fetching"):
                    continue
                if "\t" in line:
                    model_id, label = line.split("\t", 1)
                    models.append((model_id.strip(), label.strip()))
            return models or list(DEFAULT_MODELS)
        except Exception:
            return list(DEFAULT_MODELS)

    def stream_prompt(
        self,
        prompt: str,
        model: str = "gemini-helium-medium",
        continue_conversation: bool = True,
        on_init: Optional[Callable[[str], None]] = None,
        on_delta: Optional[Callable[[str], None]] = None,
        on_done: Optional[Callable[[StreamResult], None]] = None,
        on_error: Optional[Callable[[str], None]] = None,
    ) -> None:
        """Stream a prompt synchronously (call from a worker thread)."""
        if not self.is_available():
            if on_error:
                on_error("Could not find `agy.exe`. Install or sign into Antigravity CLI first.")
            return

        with self._lock:
            self._cancelled = False

        cmd = [
            self.executable,
            "-p",
            prompt,
            "--model",
            model,
            "--output-format",
            "stream-json",
            "--disable-slash-commands",
        ]
        if continue_conversation and self.conversation_id:
            cmd.extend(["--conversation", self.conversation_id])

        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        full_text_parts: List[str] = []
        stderr_lines: List[str] = []
        result_obj: Optional[StreamResult] = None

        try:
            proc = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                stdin=subprocess.DEVNULL,
                text=True,
                encoding="utf-8",
                errors="replace",
                bufsize=1,
                creationflags=creationflags,
            )
            with self._lock:
                self._process = proc

            def _drain_stderr() -> None:
                if proc.stderr is None:
                    return
                for err_line in proc.stderr:
                    stderr_lines.append(err_line)

            stderr_thread = threading.Thread(target=_drain_stderr, daemon=True)
            stderr_thread.start()

            assert proc.stdout is not None
            for raw_line in proc.stdout:
                line = raw_line.strip()
                if not line:
                    continue
                try:
                    event = json.loads(line)
                except json.JSONDecodeError:
                    continue

                ev_type = event.get("event")
                if ev_type == "init":
                    conv_id = event.get("conversation_id")
                    if conv_id:
                        self.conversation_id = conv_id
                        if on_init:
                            on_init(conv_id)
                elif ev_type == "step_update":
                    step = event.get("step_update") or {}
                    if step.get("step_type") == "agent_response":
                        delta = step.get("text_delta") or ""
                        if delta:
                            full_text_parts.append(delta)
                            if on_delta:
                                on_delta(delta)
                elif ev_type == "result":
                    res = event.get("result") or {}
                    conv_id = res.get("conversation_id") or self.conversation_id
                    if conv_id:
                        self.conversation_id = conv_id
                    result_obj = StreamResult(
                        conversation_id=conv_id,
                        response=res.get("response") or "".join(full_text_parts),
                        status=res.get("status") or "SUCCESS",
                        duration_seconds=float(res.get("duration_seconds") or 0.0),
                    )

            proc.wait(timeout=10)
            stderr_thread.join(timeout=2)

            with self._lock:
                was_cancelled = self._cancelled
                self._process = None

            if was_cancelled:
                if on_done:
                    on_done(
                        StreamResult(
                            conversation_id=self.conversation_id,
                            response="".join(full_text_parts),
                            status="CANCELLED",
                        )
                    )
                return

            if result_obj is not None:
                if result_obj.status != "SUCCESS":
                    err_msg = "".join(stderr_lines).strip() or f"Antigravity returned status: {result_obj.status}"
                    if on_error:
                        on_error(err_msg)
                    return
                if on_done:
                    on_done(result_obj)
                return

            if proc.returncode != 0:
                err_msg = "".join(stderr_lines).strip() or f"agy exited with code {proc.returncode}"
                if on_error:
                    on_error(err_msg)
                return

            if on_done:
                on_done(
                    StreamResult(
                        conversation_id=self.conversation_id,
                        response="".join(full_text_parts),
                        status="SUCCESS",
                    )
                )
        except Exception as exc:
            with self._lock:
                self._process = None
            if on_error:
                on_error(str(exc))
