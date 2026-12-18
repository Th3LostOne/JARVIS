"""Window layouts: "save this layout as study" → "restore my study layout".

A layout is where each app's window sits: monitor, position, size, maximised.
Saved in %LOCALAPPDATA%\\JARVIS\\layouts.json, matched back to windows by the
app's exe name (and title, when an app has several windows). A layout with a
mode's name is applied when that mode opens — after its apps have had time to
start.

Uses Get/SetWindowPlacement, which remembers the normal (un-maximised) rect, so
a maximised window comes back maximised on the right monitor. Runs with
per-monitor DPI awareness so coordinates are real pixels on scaled screens.
"""
import ctypes
import difflib
import json
import logging
import os
import threading
import time
from ctypes import wintypes as W

from paths import data
from tts import speak

log = logging.getLogger("JARVIS")

LAYOUTS_FILE = data("layouts.json")
_WAIT_SECS = 25                     # how long a mode's layout waits for its apps' windows

_u32 = ctypes.windll.user32
_SKIP_EXES = {"pythonw.exe", "python.exe", "textinputhost.exe", "shellexperiencehost.exe",
              "searchhost.exe", "startmenuexperiencehost.exe", "lockapp.exe",
              "systemsettings.exe", "applicationframehost.exe"}
_SKIP_TITLES = {"Program Manager", "Windows Input Experience", "Settings", ""}
_GWL_EXSTYLE, _WS_EX_TOOLWINDOW = -20, 0x80
_SW_SHOWMINIMIZED, _SW_SHOWMAXIMIZED, _SW_SHOWNORMAL = 2, 3, 1


class _POINT(ctypes.Structure):
    _fields_ = [("x", W.LONG), ("y", W.LONG)]


class _RECT(ctypes.Structure):
    _fields_ = [("left", W.LONG), ("top", W.LONG), ("right", W.LONG), ("bottom", W.LONG)]


class _PLACEMENT(ctypes.Structure):
    _fields_ = [("length", W.UINT), ("flags", W.UINT), ("showCmd", W.UINT),
                ("ptMinPosition", _POINT), ("ptMaxPosition", _POINT),
                ("rcNormalPosition", _RECT)]


class _dpi_aware:
    def __enter__(self):
        try:
            self.old = _u32.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
        except Exception:
            self.old = None

    def __exit__(self, *exc):
        if self.old:
            _u32.SetThreadDpiAwarenessContext(self.old)


def _exe_of(hwnd) -> str:
    import psutil
    pid = W.DWORD()
    _u32.GetWindowThreadProcessId(W.HWND(hwnd), ctypes.byref(pid))
    try:
        return psutil.Process(pid.value).name().lower()
    except psutil.Error:
        return ""


def _title(hwnd) -> str:
    buf = ctypes.create_unicode_buffer(512)
    _u32.GetWindowTextW(W.HWND(hwnd), buf, 512)
    return buf.value


def _cloaked(hwnd) -> bool:
    val = W.DWORD()
    ctypes.windll.dwmapi.DwmGetWindowAttribute(W.HWND(hwnd), 14, ctypes.byref(val), ctypes.sizeof(val))
    return bool(val.value)


def app_windows() -> list:
    """[(hwnd, exe, title)] for real app windows, front-most first."""
    out = []

    @ctypes.WINFUNCTYPE(W.BOOL, W.HWND, W.LPARAM)
    def _cb(hwnd, _):
        if (_u32.IsWindowVisible(hwnd) and not _u32.GetWindow(hwnd, 4)          # GW_OWNER
                and not (_u32.GetWindowLongW(hwnd, _GWL_EXSTYLE) & _WS_EX_TOOLWINDOW)
                and not _cloaked(hwnd)):
            title = _title(hwnd)
            exe = _exe_of(hwnd)
            if title not in _SKIP_TITLES and exe and exe not in _SKIP_EXES:
                out.append((hwnd, exe, title))
        return True

    _u32.EnumWindows(_cb, 0)
    return out


def _get_placement(hwnd) -> dict:
    p = _PLACEMENT()
    p.length = ctypes.sizeof(p)
    _u32.GetWindowPlacement(W.HWND(hwnd), ctypes.byref(p))
    r = p.rcNormalPosition
    return {"show": p.showCmd, "rect": [r.left, r.top, r.right, r.bottom]}


def _set_placement(hwnd, saved: dict) -> bool:
    p = _PLACEMENT()
    p.length = ctypes.sizeof(p)
    _u32.GetWindowPlacement(W.HWND(hwnd), ctypes.byref(p))
    p.rcNormalPosition = _RECT(*saved["rect"])
    show = saved["show"]
    if show == _SW_SHOWMAXIMIZED and p.showCmd == _SW_SHOWMAXIMIZED:
        # Moving a maximised window to another monitor: restore it first, or Windows
        # keeps it maximised where it is.
        p.showCmd = _SW_SHOWNORMAL
        _u32.SetWindowPlacement(W.HWND(hwnd), ctypes.byref(p))
    p.showCmd = show if show in (_SW_SHOWMAXIMIZED, _SW_SHOWMINIMIZED) else _SW_SHOWNORMAL
    p.flags = 0
    return bool(_u32.SetWindowPlacement(W.HWND(hwnd), ctypes.byref(p)))


# ── Storage ───────────────────────────────────────────────────────────────────
def _load() -> dict:
    try:
        with open(LAYOUTS_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _save(layouts: dict) -> None:
    tmp = LAYOUTS_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(layouts, f, indent=1)
    os.replace(tmp, LAYOUTS_FILE)


def layout_key(name: str | None) -> str:
    n = (name or "default").lower().strip()
    for pre in ("the ", "my ", "a "):
        if n.startswith(pre):
            n = n[len(pre):]
    return n.removesuffix(" mode").removesuffix(" layout").strip() or "default"


def capture_layout() -> list:
    with _dpi_aware():
        wins = []
        for hwnd, exe, title in app_windows():
            pl = _get_placement(hwnd)
            if pl["show"] == _SW_SHOWMINIMIZED:
                continue
            wins.append({"exe": exe, "title": title, **pl})
        return wins


def _match(saved: list, current: list) -> list:
    """Pair saved entries with live windows: same exe, closest title, each used once."""
    pairs, used = [], set()
    for s in saved:
        cands = [(h, t) for h, e, t in current if e == s["exe"] and h not in used]
        if not cands:
            continue
        h = max(cands, key=lambda c: difflib.SequenceMatcher(None, c[1], s["title"]).ratio())[0]
        used.add(h)
        pairs.append((h, s))
    return pairs


def apply_layout(saved: list) -> tuple:
    """(windows placed, saved entries with no window)."""
    with _dpi_aware():
        pairs = _match(saved, app_windows())
        placed = sum(1 for h, s in pairs if _set_placement(h, s))
    return placed, len(saved) - len(pairs)


def apply_for_mode(mode_name: str) -> None:
    """Called after a mode launches: wait for its apps, then place them. Silent."""
    key = layout_key(mode_name)
    saved = _load().get(key)
    if not saved:
        return

    def _run():
        deadline, missing = time.time() + _WAIT_SECS, len(saved)
        time.sleep(3)
        while True:
            placed, missing = apply_layout(saved)
            if not missing or time.time() > deadline:
                break
            time.sleep(2)
        time.sleep(2)                     # apps that resize themselves once loaded
        apply_layout(saved)
        log.info(f"Layout {key!r} applied for {mode_name} ({len(saved) - missing}/{len(saved)} windows).")
    threading.Thread(target=_run, daemon=True, name="layout-apply").start()


# ── Voice ─────────────────────────────────────────────────────────────────────
def handle_layout(action: str, name: str | None = None) -> None:
    layouts = _load()
    key = layout_key(name)
    if action == "list":
        if not layouts:
            speak("You haven't saved any layouts. Arrange your windows, then say save this layout as, and a name.")
        else:
            speak(f"Saved layouts: {', '.join(layouts)}.")
        return
    if action == "save":
        wins = capture_layout()
        if not wins:
            speak("I don't see any windows to save.")
            return
        layouts[key] = wins
        _save(layouts)
        import modes
        tie = (f" It'll be used whenever {key} mode opens." if modes.mode_key(key) in modes.all_modes()
               else "")
        speak(f"Saved the {key} layout: {len(wins)} window{'s' * (len(wins) != 1)}.{tie}")
        log.info(f"Layout saved {key!r}: {[w['exe'] for w in wins]}")
        return
    if key not in layouts:
        speak(f"There's no {key} layout.")
        return
    if action == "delete":
        del layouts[key]
        _save(layouts)
        speak(f"Deleted the {key} layout.")
        return
    placed, missing = apply_layout(layouts[key])
    msg = f"Restored {placed} window{'s' * (placed != 1)}."
    if missing:
        msg += f" {missing} {'aren’t' if missing != 1 else 'isn’t'} open."
    speak(msg)
    log.info(f"Layout restored {key!r}: {placed} placed, {missing} missing")
