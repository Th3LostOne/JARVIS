"""Briefly bring an app to the front, then hand focus back.

WhatsApp Desktop and Discord only accept typing while they're the foreground window
(their embedded Chromium ignores input sent to a background window), so messaging
borrows focus for about a second: remember what you were in, do the work, re-minimize
the app if it was minimized, and return you to your window/game.

Shared by handlers/whatsapp.py and handlers/discord_msg.py (handlers never import
each other). Imports nothing from JARVIS.
"""
import ctypes
import time
from contextlib import contextmanager

_VK_MENU, _KEYUP = 0x12, 0x0002


def focus(hwnd: int) -> bool:
    import win32con
    import win32gui
    user32 = ctypes.windll.user32
    if win32gui.IsIconic(hwnd):
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    # A tap of Alt lifts Windows' foreground lock for background processes.
    user32.keybd_event(_VK_MENU, 0, 0, 0)
    user32.keybd_event(_VK_MENU, 0, _KEYUP, 0)
    try:
        win32gui.SetForegroundWindow(hwnd)
    except Exception:
        pass
    time.sleep(0.3)
    return win32gui.GetForegroundWindow() == hwnd


@contextmanager
def borrowed(hwnd: int, give_back: bool = True):
    """with borrowed(hwnd) as ok: ... — ok is whether hwnd really got the focus."""
    import win32con
    import win32gui
    prev = win32gui.GetForegroundWindow()
    was_min = bool(win32gui.IsIconic(hwnd))
    ok = focus(hwnd)
    try:
        yield ok
    finally:
        if give_back and prev and prev != hwnd:
            try:
                if was_min:
                    win32gui.ShowWindow(hwnd, win32con.SW_SHOWMINNOACTIVE)
                if win32gui.IsWindow(prev):
                    focus(prev)
            except Exception:
                pass
