"""Download watch: "tell me when the download finishes" / "is steam downloading".

Steam: each library's steamapps/appmanifest_*.acf carries StateFlags (bit flags) and
byte counts, and steamapps/downloading/<appid> exists while a download is live.
Browser: Brave/Chrome/Edge write <name>.crdownload, Firefox <name>.part, in Downloads.
"""
import glob
import os
import re
import threading
import time

from config import steam_libraries
from logging_config import log
from tts import speak

_FULLY_INSTALLED = 4
_UPDATE_PAUSED = 512
# UpdateRunning, UpdateStarted, Preallocating, Downloading, Staging, Committing
_ACTIVE = 256 | 1024 | 524288 | 1048576 | 2097152 | 4194304
_UPDATE_REQUIRED = 2
_PARTIAL = (".crdownload", ".part", ".partial", ".download")

_watch_lock = threading.Lock()
_watching = False


def _acf(path: str) -> dict:
    try:
        with open(path, encoding="utf-8", errors="replace") as f:
            txt = f.read()
    except OSError:
        return {}
    g = lambda k: (re.search(rf'"{k}"\s+"([^"]*)"', txt) or [None, ""])[1]  # noqa: E731
    return {"appid": g("appid"), "name": g("name"), "flags": int(g("StateFlags") or 0),
            "todo": int(g("BytesToDownload") or 0), "done": int(g("BytesDownloaded") or 0)}


def steam_downloads() -> tuple:
    """([active games], [queued/paused games]); each {name, appid, flags, todo, done}."""
    active, queued = [], []
    for lib in steam_libraries():
        apps = os.path.join(lib, "steamapps")
        live = set(os.listdir(os.path.join(apps, "downloading"))) if os.path.isdir(
            os.path.join(apps, "downloading")) else set()
        for path in glob.glob(os.path.join(apps, "appmanifest_*.acf")):
            a = _acf(path)
            if not a.get("appid"):
                continue
            busy = (a["flags"] & _ACTIVE) and not (a["flags"] & _UPDATE_PAUSED)
            if busy or (a["appid"] in live and a["flags"] != _FULLY_INSTALLED):
                active.append(a)
            elif a["flags"] & (_UPDATE_REQUIRED | _UPDATE_PAUSED):
                queued.append(a)
    return active, queued


def _downloads_dir() -> str:
    return os.path.join(os.path.expanduser("~"), "Downloads")


def browser_downloads() -> list:
    """Partial files in Downloads that are still growing or touched in the last minute."""
    out = []
    try:
        for e in os.scandir(_downloads_dir()):
            if e.is_file() and e.name.lower().endswith(_PARTIAL) and time.time() - e.stat().st_mtime < 120:
                out.append(e.path)
    except OSError:
        pass
    return out


def _nice(path: str) -> str:
    base = os.path.basename(path)
    for ext in _PARTIAL:
        if base.lower().endswith(ext):
            base = base[: -len(ext)]
    if re.fullmatch(r"(?:Unconfirmed \d+|[0-9a-f-]{20,})", base, re.I):
        return "your download"
    return os.path.splitext(base)[0].replace("_", " ").replace("-", " ")


def _finished_file() -> str | None:
    """The finished file a partial download was just renamed to (newest, < 1 min old)."""
    best = None
    try:
        for e in os.scandir(_downloads_dir()):
            if (e.is_file() and not e.name.lower().endswith(_PARTIAL)
                    and time.time() - e.stat().st_mtime < 60
                    and (best is None or e.stat().st_mtime > best[0])):
                best = (e.stat().st_mtime, e.path)
    except OSError:
        pass
    return best[1] if best else None


def _pct(a: dict) -> str:
    return f", {int(a['done'] * 100 / a['todo'])} percent done" if a["todo"] and a["done"] else ""


def handle_download_status() -> None:
    active, queued = steam_downloads()
    files = browser_downloads()
    parts = []
    if active:
        parts.append("Steam is downloading " + ", ".join(a["name"] + _pct(a) for a in active))
    if files:
        parts.append(f"Your browser is downloading {', '.join(_nice(f) for f in files)}")
    if not parts:
        msg = "Nothing is downloading."
        if queued:
            msg += f" Steam has {'an update' if len(queued) == 1 else str(len(queued)) + ' updates'} " \
                   f"waiting for {', '.join(a['name'] for a in queued[:3])}."
        speak(msg)
        return
    speak(". ".join(parts) + ".")


def _watch(steam_ids: set, files: set, limit_s: float) -> None:
    global _watching
    start = time.time()
    names = {}
    try:
        while time.time() - start < limit_s:
            time.sleep(10)
            active, _ = steam_downloads()
            for a in active:
                names[a["appid"]] = a["name"]
            now_ids = {a["appid"] for a in active}
            for appid in sorted(steam_ids - now_ids):
                speak(f"{names.get(appid, 'Your Steam download')} has finished downloading.")
            steam_ids = now_ids                       # also picks up ones queued behind it
            gone = {f for f in files if not os.path.exists(f)}
            if gone:
                done = _finished_file()
                if done:
                    speak(f"{_nice(done)} has finished downloading.")
                else:
                    speak("A browser download stopped without finishing.")
            files = (files - gone) | set(browser_downloads())
            if not steam_ids and not files:
                return
        speak("Your downloads still aren't done after six hours. I've stopped watching.")
    finally:
        with _watch_lock:
            _watching = False


def handle_download_watch() -> None:
    global _watching
    active, _ = steam_downloads()
    files = set(browser_downloads())
    if not active and not files:
        speak("Nothing is downloading right now.")
        return
    with _watch_lock:
        if _watching:
            speak("I'm already watching your downloads.")
            return
        _watching = True
    for a in active:
        log.info(f"Watching Steam download: {a['name']} ({a['appid']}) flags={a['flags']}")
    threading.Thread(target=_watch, args=({a["appid"] for a in active}, files, 6 * 3600),
                     daemon=True, name="download-watch").start()
    what = [a["name"] for a in active] + [_nice(f) for f in files]
    speak(f"I'll tell you when {what[0] if len(what) == 1 else 'they'} {'finishes' if len(what) == 1 else 'finish'}.")
