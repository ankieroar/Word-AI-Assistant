"""Native Windows system tray icon using pywin32 (no extra dependencies)."""

from __future__ import annotations

import os
import threading
import tempfile
from typing import Callable, Optional

import win32api
import win32con
import win32gui

WM_TRAYICON = win32con.WM_USER + 20
CMD_TOGGLE = 1001
CMD_TOGGLE_WATCH = 1002
CMD_NEW_CHAT = 1003
CMD_QUIT = 1004


def _create_tray_icon_file() -> Optional[str]:
    """Generate a simple dark-blue rounded 'AI' tray icon using Pillow if available."""
    try:
        from PIL import Image, ImageDraw
    except Exception:
        return None

    try:
        size = 64
        img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        draw.rounded_rectangle((4, 4, size - 4, size - 4), radius=14, fill=(79, 140, 255, 255))
        # Subtle inner document lines + sparkle dot
        draw.rectangle((16, 18, 40, 24), fill=(255, 255, 255, 245))
        draw.rectangle((16, 30, 48, 36), fill=(255, 255, 255, 245))
        draw.rectangle((16, 42, 34, 48), fill=(255, 255, 255, 245))
        draw.ellipse((42, 39, 52, 49), fill=(91, 227, 165, 255))

        path = os.path.join(tempfile.gettempdir(), "word_ai_assistant_tray.ico")
        img.save(path, format="ICO", sizes=[(16, 16), (32, 32), (64, 64)])
        return path
    except Exception:
        return None


class SystemTrayIcon:
    """Runs a Windows notification-area icon on its own message-pump thread."""

    def __init__(
        self,
        tooltip: str,
        on_toggle_panel: Callable[[], None],
        on_toggle_watch: Callable[[], None],
        on_new_chat: Callable[[], None],
        on_quit: Callable[[], None],
        get_watch_state: Callable[[], bool],
        get_panel_visible: Callable[[], bool],
        balloon_title: str = "Word AI Assistant",
        balloon_text: str = "Running in background. Ctrl+Alt+Space runs Word prompt • Ctrl+Alt+A toggles panel.",
    ) -> None:
        self._tooltip = tooltip[:127]
        self._on_toggle_panel = on_toggle_panel
        self._on_toggle_watch = on_toggle_watch
        self._on_new_chat = on_new_chat
        self._on_quit = on_quit
        self._get_watch_state = get_watch_state
        self._get_panel_visible = get_panel_visible
        self._balloon_title = balloon_title[:63]
        self._balloon_text = balloon_text[:255]

        self._hwnd: Optional[int] = None
        self._hicon: Optional[int] = None
        self._class_atom = None
        self._ready = threading.Event()
        self._thread = threading.Thread(target=self._run, name="TrayIconThread", daemon=True)
        self._thread.start()
        self._ready.wait(timeout=2.0)

    def _run(self) -> None:
        hinst = win32api.GetModuleHandle(None)
        class_name = "WordAIAssistantTrayWindow"

        wc = win32gui.WNDCLASS()
        wc.hInstance = hinst
        wc.lpszClassName = class_name
        wc.lpfnWndProc = {
            win32con.WM_DESTROY: self._on_destroy,
            WM_TRAYICON: self._on_tray_event,
        }
        try:
            self._class_atom = win32gui.RegisterClass(wc)
        except Exception:
            self._ready.set()
            return

        style = win32con.WS_OVERLAPPED | win32con.WS_SYSMENU
        self._hwnd = win32gui.CreateWindow(
            class_name,
            "Word AI Assistant Tray",
            style,
            0,
            0,
            win32con.CW_USEDEFAULT,
            win32con.CW_USEDEFAULT,
            0,
            0,
            hinst,
            None,
        )
        win32gui.UpdateWindow(self._hwnd)

        icon_path = _create_tray_icon_file()
        if icon_path and os.path.isfile(icon_path):
            try:
                self._hicon = win32gui.LoadImage(
                    hinst,
                    icon_path,
                    win32con.IMAGE_ICON,
                    0,
                    0,
                    win32con.LR_LOADFROMFILE | win32con.LR_DEFAULTSIZE,
                )
            except Exception:
                self._hicon = None
        if not self._hicon:
            self._hicon = win32gui.LoadIcon(0, win32con.IDI_APPLICATION)

        nid = (
            self._hwnd,
            0,
            win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP | win32gui.NIF_INFO,
            WM_TRAYICON,
            self._hicon,
            self._tooltip,
            self._balloon_text,
            3000,
            self._balloon_title,
            win32gui.NIIF_INFO,
        )
        try:
            win32gui.Shell_NotifyIcon(win32gui.NIM_ADD, nid)
        except Exception:
            pass

        self._ready.set()
        win32gui.PumpMessages()

    def _on_tray_event(self, hwnd, msg, wparam, lparam) -> int:
        if lparam in (win32con.WM_LBUTTONUP, win32con.WM_LBUTTONDBLCLK):
            self._on_toggle_panel()
        elif lparam == win32con.WM_RBUTTONUP:
            self._show_menu()
        return 0

    def _show_menu(self) -> None:
        if not self._hwnd:
            return
        menu = win32gui.CreatePopupMenu()
        toggle_label = "Hide Panel (Ctrl+Alt+A)" if self._get_panel_visible() else "Show Panel (Ctrl+Alt+A)"
        win32gui.AppendMenu(menu, win32con.MF_STRING, CMD_TOGGLE, toggle_label)

        watch_flags = win32con.MF_STRING | (win32con.MF_CHECKED if self._get_watch_state() else 0)
        win32gui.AppendMenu(menu, watch_flags, CMD_TOGGLE_WATCH, "Watch >> … ;; in Word")
        win32gui.AppendMenu(menu, win32con.MF_STRING, CMD_NEW_CHAT, "New Chat")
        win32gui.AppendMenu(menu, win32con.MF_SEPARATOR, 0, "")
        win32gui.AppendMenu(menu, win32con.MF_STRING, CMD_QUIT, "Quit")

        pos = win32gui.GetCursorPos()
        try:
            win32gui.SetForegroundWindow(self._hwnd)
        except Exception:
            pass
        cmd = win32gui.TrackPopupMenu(
            menu,
            win32con.TPM_LEFTALIGN | win32con.TPM_BOTTOMALIGN | win32con.TPM_RETURNCMD,
            pos[0],
            pos[1],
            0,
            self._hwnd,
            None,
        )
        win32gui.PostMessage(self._hwnd, win32con.WM_NULL, 0, 0)
        win32gui.DestroyMenu(menu)

        if cmd == CMD_TOGGLE:
            self._on_toggle_panel()
        elif cmd == CMD_TOGGLE_WATCH:
            self._on_toggle_watch()
        elif cmd == CMD_NEW_CHAT:
            self._on_new_chat()
        elif cmd == CMD_QUIT:
            self._on_quit()

    def _on_destroy(self, hwnd, msg, wparam, lparam) -> int:
        try:
            win32gui.Shell_NotifyIcon(win32gui.NIM_DELETE, (hwnd, 0))
        except Exception:
            pass
        win32gui.PostQuitMessage(0)
        return 0

    def update_tooltip(self, tooltip: str) -> None:
        self._tooltip = tooltip[:127]
        if not self._hwnd or not self._hicon:
            return
        nid = (
            self._hwnd,
            0,
            win32gui.NIF_TIP,
            WM_TRAYICON,
            self._hicon,
            self._tooltip,
        )
        try:
            win32gui.Shell_NotifyIcon(win32gui.NIM_MODIFY, nid)
        except Exception:
            pass

    def stop(self) -> None:
        if self._hwnd:
            try:
                win32gui.Shell_NotifyIcon(win32gui.NIM_DELETE, (self._hwnd, 0))
            except Exception:
                pass
            try:
                win32gui.PostMessage(self._hwnd, win32con.WM_CLOSE, 0, 0)
            except Exception:
                pass
            self._hwnd = None
        if self._thread.is_alive():
            self._thread.join(timeout=1.5)
