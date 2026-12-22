"""'Where did I leave off?' — what was open in the last PC session, and reopen it.

The "session-watch" thread saves, every 2 minutes, which known apps (APP_MAP) have a
window open and which documents were opened recently (shortcuts Windows keeps in the
Recent folder). The file is rotated to last_session.json when a new session begins:
a reboot, or a gap of more than SESSION_GAP_HOURS (the PC slept). Both files live in
DATA_DIR (never the repo): they hold file names.
"""
import datetime
import json
import logging
import os
import threading
import time

from tts import speak
import state

log = logging.getLogger("JARVIS")

SESSION_GAP_HOURS = 3
_SAVE_EVERY = 120
_DOC_EXTS = (".docx", ".doc", ".pdf", ".pptx", ".ppt", ".xlsx", ".xls", ".csv", ".txt", ".md",
             ".py", ".pkt", ".odt", ".rtf")
# Windows of these never need reopening (part of the shell, or a game: those relaunch differently).
_NOT_REOPENED = {"explorer", "task manager", "calculator", "iracing", "assetto corsa",
                 "rocket league", "league of legends", "riot client"}
_MAX_FILES = 5


def _paths() -> tuple:
    from paths import data
    return data("session.json"), data("last_session.json")


def _boot_time() -> float:
    import psutil
    return psutil.boot_time()


def _app_names() -> dict:
    """exe (lower case) → APP_MAP name."""
    from config import APP_MAP
    from handlers.apps import _EXE_MAP          # lazy: handlers don't import each other at load
    out = {}
    for name, path in APP_MAP.items():
        if isinstance(path, str) and path.lower().endswith(".exe"):
            out[os.path.basename(path).lower()] = name
    for name, exe in _EXE_MAP.items():
        out.setdefault(exe.lower(), name)
    return out


def open_apps() -> list:
    """Known apps with a window open now, front-most first."""
    from handlers.layouts import app_windows     # lazy
    names, out = _app_names(), []
    for _, exe, _ in app_windows():
        name = names.get(exe)
        if name and name not in out and name not in _NOT_REOPENED:
            out.append(name)
    return out


def _recent_dir() -> str:
    return os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Windows", "Recent")


def recent_files(since: float, folder: str | None = None) -> list:
    """Shortcuts in the Recent folder for documents opened after `since`, newest first.
    Opening the shortcut opens the file, so the target never has to be resolved."""
    folder = folder or _recent_dir()
    try:
        entries = [e for e in os.scandir(folder) if e.is_file() and e.name.lower().endswith(".lnk")]
    except OSError:
        return []
    docs = [e for e in entries if e.name[:-4].lower().endswith(_DOC_EXTS) and e.stat().st_mtime >= since]
    docs.sort(key=lambda e: e.stat().st_mtime, reverse=True)
    return [e.path for e in docs[:_MAX_FILES]]


def _load(path: str) -> dict | None:
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return None


def _write(path: str, snap: dict) -> None:
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(snap, f)
    os.replace(tmp, path)


def is_new_session(snap: dict | None, boot: float, now: float) -> bool:
    """The saved snapshot belongs to an earlier session: another boot, or an old save."""
    return bool(snap) and (abs(snap.get("boot", 0) - boot) > 60
                           or now - snap.get("t", 0) > SESSION_GAP_HOURS * 3600)


def save_snapshot() -> None:
    cur, last = _paths()
    now, boot = time.time(), _boot_time()
    old = _load(cur)
    if is_new_session(old, boot, now):
        _write(last, old)
        old = None
    start = old["start"] if old else now
    apps = open_apps()
    files = recent_files(max(start - 600, boot))
    if not apps:                    # everything closed (shutting down): keep the last real picture
        if not files:
            return
        apps = old.get("apps", []) if old else []
    _write(cur, {"t": now, "boot": boot, "start": start, "apps": apps, "files": files})


def _loop() -> None:
    while True:
        try:
            if not state.game_active:
                save_snapshot()
        except Exception as e:
            log.warning(f"Session snapshot failed: {e}")
        time.sleep(_SAVE_EVERY)


def start_session_watch() -> None:
    threading.Thread(target=_loop, daemon=True, name="session-watch").start()


def _file_label(lnk: str) -> str:
    return os.path.basename(lnk)[:-4]


def _join(words: list) -> str:
    return words[0] if len(words) == 1 else ", ".join(words[:-1]) + " and " + words[-1]


def _when(t: float) -> str:
    d = datetime.datetime.fromtimestamp(t)
    today = datetime.date.today()
    part = "morning" if d.hour < 12 else "afternoon" if d.hour < 17 else "evening" if d.hour < 22 else "night"
    if d.date() == today:
        return "earlier today" if part != "night" else "tonight"
    if d.date() == today - datetime.timedelta(days=1):
        return "last night" if part == "night" else f"yesterday {part}"
    return f"on {d:%A} {part}"


def leave_off_sentence(snap: dict, running: list) -> tuple:
    """(sentence, apps to reopen, files to reopen)."""
    apps = [a for a in snap.get("apps", []) if a not in running]
    files = [f for f in snap.get("files", []) if os.path.exists(f)]
    if not apps and not files:
        return ("Everything from last time is already open.", [], [])
    had = []
    if apps:
        had.append(f"you had {_join(apps)} open")
    if files:
        had.append(f"you were working on {_join([_file_label(f) for f in files])}")
    return (f"Last session, {_when(snap.get('t', time.time()))}, {' and '.join(had)}. "
            "Want me to reopen them?", apps, files)


def handle_leave_off() -> None:
    _, last = _paths()
    snap = _load(last)
    if not snap:
        speak("I don't have a last session saved yet. I'll keep track from now on.")
        return
    try:
        running = open_apps()
    except Exception:
        running = []
    sentence, apps, files = leave_off_sentence(snap, running)
    speak(sentence)
    if apps or files:
        state.pending_action = {"kind": "reopen", "data": {"apps": apps, "files": files}, "at": time.time()}


def reopen(data: dict) -> None:
    from config import APP_MAP
    opened = 0
    for name in data.get("apps", []):
        path = APP_MAP.get(name)
        if path:
            try:
                os.startfile(path)
                opened += 1
            except OSError as e:
                log.warning(f"Reopen {name} failed: {e}")
    for lnk in data.get("files", []):
        try:
            os.startfile(lnk)
            opened += 1
        except OSError as e:
            log.warning(f"Reopen {_file_label(lnk)} failed: {e}")
    speak(f"Reopened {opened} thing{'s' * (opened != 1)}." if opened else "I couldn't reopen any of them.")
