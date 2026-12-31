# Word AI Assistant (Antigravity)

Real-time interactive AI prompting inside Microsoft Word using your **existing Antigravity plan** (`agy` CLI) — no API keys and no Office Add-in sideloading required.

## Features

- **Uses your Antigravity / Gemini plan** directly via `agy` (`Gemini Helium`, `Gemini Neon`, `Gemini Carbon`, `Gemini Hydrogen`, `Orchestrator`, `Claude Sonnet/Opus 5.5` — whatever is enabled on your account).
- **Real-time streaming directly into Word** at your cursor, replacing selected text, or appending to the end of the document.
- **Inline prompting inside Word**: type `>> your prompt;;` on a line in your Word document and the answer streams directly underneath it.
- **Runs silently in the background (system tray)**: starts hidden with a notification-area icon and stays always ready. Closing the panel (`X`) hides it back to the tray; use the tray menu → **Quit** (or the **Quit** button) to exit.
- **Single-instance guard**: launching again won't spawn duplicate listeners.
- **Global hotkeys**:
  - **`Ctrl+Alt+Space`**: runs the current `>> ...` paragraph or your currently selected text in Word without switching windows.
  - **`Ctrl+Alt+A`**: toggles showing/hiding the companion panel from anywhere.
- **Always-on-top chat panel** with multi-turn memory, model picker, **Use Selection**, **Use Doc**, **Insert Last**, **Replace**, **Stop**, and **New Chat**.

## Quick Start

1. Make sure **Microsoft Word** is open (or click **Open / Attach Word** in the panel).
2. Double-click [`run.bat`](run.bat), or run:
   ```powershell
   C:\Users\HP\AppData\Local\Python\bin\python3.exe app.py
   ```
   Pass `--show` to open the panel immediately instead of starting hidden in the tray.
3. Click the **Word AI Assistant** tray icon (or press **`Ctrl+Alt+A`**) to open the panel, or prompt directly inside Word:
   - **In the panel**: type a question and press `Enter` (answer streams in the panel and directly into Word if **Stream to Word** is checked).
   - **Inline in Word**: type:
     ```text
     >> Explain recursion with a short C++ example;;
     ```
     As soon as you type `;;`, the app cleans the marker and streams the answer live right below your prompt.
   - **Hotkey in Word**: select any text (or put the cursor on a line starting with `>>`) and press **`Ctrl+Alt+Space`**.

## Files

- `app.py` — Always-on-top dark Tkinter companion UI, background lifecycle, inline watcher, single-instance mutex, and global hotkeys (`Ctrl+Alt+Space`, `Ctrl+Alt+A`).
- `tray.py` — Native Windows system tray icon (`pywin32`) with status tooltip and context menu.
- `word_bridge.py` — Thread-safe `pywin32` COM bridge to Microsoft Word (dedicated STA worker thread).
- `agy_client.py` — Real-time NDJSON streaming wrapper around `agy --output-format stream-json`.
- `run.bat` — One-click Windows background launcher.
