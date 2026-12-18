"""Clipboard history: "what did I copy before that", "paste the second last thing".

A background thread (clipboard-watch) notices every new text copy via the
clipboard sequence number and keeps the last HISTORY_MAX items — in memory
only, never written to disk, gone when JARVIS exits.

Copies that ask not to be recorded are skipped: password managers (Bitwarden,
1Password, KeePass…) mark secrets with ExcludeClipboardContentFromMonitorProcessing,
CanIncludeInClipboardHistory = 0 or Clipboard Viewer Ignore — the same flags
Windows' own clipboard history (Win+V) honours.
"""
import collections
import ctypes
import logging
import re
import threading
import time
from ctypes import wintypes as W

from tts import speak

log = logging.getLogger("JARVIS")

HISTORY_MAX = 20
_CF_UNICODETEXT = 13
_POLL = 0.7

_history: collections.deque = collections.deque(maxlen=HISTORY_MAX)
_lock = threading.Lock()

_u32 = ctypes.WinDLL("user32", use_last_error=True)
_k32 = ctypes.WinDLL("kernel32", use_last_error=True)
_u32.GetClipboardData.restype = W.HANDLE
_u32.OpenClipboard.argtypes = [W.HWND]
_u32.IsClipboardFormatAvailable.argtypes = [W.UINT]
_u32.GetClipboardData.argtypes = [W.UINT]
_u32.RegisterClipboardFormatW.argtypes = [W.LPCWSTR]
_u32.RegisterClipboardFormatW.restype = W.UINT
_k32.GlobalLock.restype = ctypes.c_void_p
_k32.GlobalLock.argtypes = [W.HGLOBAL]
_k32.GlobalUnlock.argtypes = [W.HGLOBAL]

_EXCLUDE = [_u32.RegisterClipboardFormatW(n) for n in
            ("ExcludeClipboardContentFromMonitorProcessing", "Clipboard Viewer Ignore")]
_CAN_INCLUDE = _u32.RegisterClipboardFormatW("CanIncludeInClipboardHistory")


def _read_dword(fmt: int) -> int | None:
    h = _u32.GetClipboardData(fmt)
    if not h:
        return None
    p = _k32.GlobalLock(h)
    if not p:
        return None
    try:
        return ctypes.c_uint32.from_address(p).value
    finally:
        _k32.GlobalUnlock(h)


def _read_clipboard() -> str | None:
    """Current clipboard text, or None if empty / not text / marked private."""
    for _ in range(5):                         # another app may hold it open for a moment
        if _u32.OpenClipboard(None):
            break
        time.sleep(0.05)
    else:
        return None
    try:
        if any(f and _u32.IsClipboardFormatAvailable(f) for f in _EXCLUDE):
            return None
        if _CAN_INCLUDE and _u32.IsClipboardFormatAvailable(_CAN_INCLUDE) and _read_dword(_CAN_INCLUDE) == 0:
            return None
        if not _u32.IsClipboardFormatAvailable(_CF_UNICODETEXT):
            return None
        h = _u32.GetClipboardData(_CF_UNICODETEXT)
        if not h:
            return None
        p = _k32.GlobalLock(h)
        if not p:
            return None
        try:
            return ctypes.wstring_at(p)
        finally:
            _k32.GlobalUnlock(h)
    finally:
        _u32.CloseClipboard()


def record(text: str) -> None:
    """Newest first; re-copying something moves it to the front."""
    text = (text or "").strip()
    if not text:
        return
    with _lock:
        try:
            _history.remove(text)
        except ValueError:
            pass
        _history.appendleft(text)


def history() -> list:
    with _lock:
        return list(_history)


def _loop() -> None:
    last = _u32.GetClipboardSequenceNumber()
    first = _read_clipboard()                  # what was already copied when JARVIS started
    if first:
        record(first)
    while True:
        try:
            seq = _u32.GetClipboardSequenceNumber()
            if seq != last:
                last = seq
                text = _read_clipboard()
                if text:
                    record(text)
        except Exception as e:
            log.debug(f"Clipboard watch: {e}")
        time.sleep(_POLL)


def start_clipboard_watch() -> None:
    threading.Thread(target=_loop, daemon=True, name="clipboard-watch").start()


# ── Voice ─────────────────────────────────────────────────────────────────────
_ORD = {"last": 1, "latest": 1, "first": 1, "1st": 1, "second": 2, "2nd": 2, "third": 3, "3rd": 3,
        "fourth": 4, "4th": 4, "fifth": 5, "5th": 5, "sixth": 6, "6th": 6, "seventh": 7, "7th": 7,
        "eighth": 8, "8th": 8, "ninth": 9, "9th": 9, "tenth": 10, "10th": 10}


def ordinal(word: str | None) -> int:
    if not word:
        return 1
    w = word.strip().lower()
    return _ORD.get(w) or (int(w) if w.isdigit() else 1)


def _preview(text: str, words: int = 12) -> str:
    one = re.sub(r"\s+", " ", text).strip()
    parts = one.split(" ")
    return one if len(parts) <= words else " ".join(parts[:words]) + "…"


def handle_clipboard_history(action: str, n: int = 1) -> None:
    items = history()
    if action == "clear":
        with _lock:
            _history.clear()
        speak("Clipboard history cleared.")
        return
    if not items:
        speak("I haven't seen you copy anything since I started.")
        return
    if action == "list":
        shown = items[:5]
        lines = [f"{i}: {_preview(t, 8)}" for i, t in enumerate(shown, 1)]
        speak(f"Your last {len(shown)} copies. " + ". ".join(lines) + ".")
        return
    if n > len(items):
        speak(f"I only have {len(items)} thing{'s' * (len(items) != 1)} in your clipboard history.")
        return
    text = items[n - 1]
    if action == "read":
        speak(f"{'You copied' if n > 1 else 'Your clipboard has'}: {_preview(text, 60)}")
        return
    # restore / paste: put it back on the clipboard (and paste into the focused window)
    import pyperclip
    pyperclip.copy(text)
    if action == "paste":
        time.sleep(0.15)
        VK_CONTROL, VK_V, UP = 0x11, 0x56, 0x0002
        _u32.keybd_event(VK_CONTROL, 0, 0, 0)
        _u32.keybd_event(VK_V, 0, 0, 0)
        _u32.keybd_event(VK_V, 0, UP, 0)
        _u32.keybd_event(VK_CONTROL, 0, UP, 0)
        speak("Pasted.")
    else:
        speak(f"Copied back: {_preview(text, 8)}")
    log.info(f"Clipboard history {action} #{n}")
