"""Bridge between the JARVIS process and the Command Center (hud_app.py).

The HUD is a separate tkinter process, so they talk through small files in
%LOCALAPPDATA%\\JARVIS (paths.data; same pattern as the timer app):
  .hud_pid          HUD writes its PID on start, removes it on exit.
  .hud_signal       JARVIS → HUD one-shot command ("focus" / "close").
  .hud_status.json  JARVIS → HUD live status: speaking flag, last heard, last reply.
  .hud_card.json    JARVIS → HUD info card (weather, prices, bus…) shown for a few
                    seconds instead of speaking — see show_card(). The HUD deletes it
                    when the card times out or is dismissed; JARVIS deletes it to hide.

publish() is called from the TTS worker and the dispatcher, so it must be
cheap and never raise. It is a no-op unless the HUD is actually running.
"""
import ctypes
import json
import os
import subprocess
import sys
import threading
import time

from config import BASE_DIR, PROCESS_QUERY_LIMITED_INFORMATION, STILL_ACTIVE
from logging_config import log
from paths import data

HUD_APP    = os.path.join(BASE_DIR, "hud_app.py")
HUD_PID    = data(".hud_pid")
HUD_SIGNAL = data(".hud_signal")
HUD_STATUS = data(".hud_status.json")
HUD_CARD   = data(".hud_card.json")
CARD_MIN_S, CARD_MAX_S = 6, 45

_lock = threading.Lock()
_status: dict = {"speaking": False, "listening": False, "heard": "", "reply": "", "intent": ""}
_alive_cache = (0.0, False)   # (checked_at, alive) — avoid an OpenProcess per publish
_ALIVE_TTL = 2.0
opened_at = 0.0               # last open_hud() call: lets the bus board close only a HUD nobody asked for since


def _pid_alive(pid: int) -> bool:
    try:
        h = ctypes.windll.kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
        if not h:
            return False
        code = ctypes.c_ulong()
        ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(code))
        ctypes.windll.kernel32.CloseHandle(h)
        return code.value == STILL_ACTIVE
    except Exception:
        return False


def hud_running(use_cache: bool = False) -> bool:
    global _alive_cache
    now = time.monotonic()
    if use_cache and now - _alive_cache[0] < _ALIVE_TTL:
        return _alive_cache[1]
    alive = False
    try:
        with open(HUD_PID) as f:
            alive = _pid_alive(int(f.read().strip()))
    except (OSError, ValueError):
        pass
    _alive_cache = (now, alive)
    return alive


def _write_atomic(path: str, text: str) -> None:
    tmp = f"{path}.{os.getpid()}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(text)
    for attempt in range(5):
        try:
            os.replace(tmp, path)   # readers never see a half-written file
            return
        except PermissionError:     # the other process is reading it right now
            if attempt == 4:
                try:
                    os.remove(tmp)  # don't leave it behind
                except OSError:
                    pass
                raise
            time.sleep(0.01)


def _hud_pid() -> int | None:
    try:
        with open(HUD_PID) as f:
            pid = int(f.read().strip())
        return pid if _pid_alive(pid) else None
    except (OSError, ValueError):
        return None


def hud_visible() -> bool:
    """True if the HUD is open on screen: a visible, non-minimised top-level window
    of the HUD process. (Running but minimised doesn't count — nobody would see a card.)"""
    pid = _hud_pid()
    if pid is None:
        return False
    try:
        from ctypes import wintypes
        u = ctypes.windll.user32
        found = []

        @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        def _cb(hwnd, _):
            owner = wintypes.DWORD()
            u.GetWindowThreadProcessId(hwnd, ctypes.byref(owner))
            if owner.value == pid and u.IsWindowVisible(hwnd) and not u.IsIconic(hwnd):
                found.append(hwnd)
                return False
            return True

        u.EnumWindows(_cb, 0)
        return bool(found)
    except Exception as e:
        log.debug(f"hud_visible check failed: {e}")
        return False


def card_seconds(card: dict) -> float:
    """How long a card stays up: ~6 s for a single number, longer for tables and
    text — about the time it takes to read it."""
    rows = len(card.get("rows") or [])
    chars = len(card.get("body") or "") + len(card.get("caption") or "")
    for sec in card.get("sections") or []:
        rows += len(sec.get("rows") or []) + 1
        chars += len(sec.get("body") or "")
    return max(CARD_MIN_S, min(CARD_MAX_S, 6 + 0.8 * rows + chars / 16))


_last_card: dict | None = None


def show_card(card: dict, seconds: float | None = None, force: bool = False) -> bool:
    """Show an info card on the HUD instead of speaking.
    card keys (all optional): title, subtitle, big, caption, body, details [[label, value]],
      rows [[cells]], cols [[frac, "w"|"e"]], row_colors, rows_title,
      sections [{heading, right, body, rows, cols, row_colors}], text (spoken version).
    A cell is "text", {"t": "text", "color": "red|amber|green|dim"} or {"until": epoch}
    (live countdown). Returns False (shows nothing) unless the HUD is on screen —
    or force=True (quiet mode, HUD just opened) — so the caller can speak instead."""
    global _last_card
    if not force and not hud_visible():
        return False
    try:
        ttl = seconds if seconds is not None else card_seconds(card)
        full = {**card, "ttl": ttl, "id": time.time()}
        _write_atomic(HUD_CARD, json.dumps(full))
        _last_card = full
        publish(reply=card.get("text") or card.get("title") or "")
        return True
    except Exception as e:
        log.warning(f"HUD card failed: {e}")
        return False


def card_on_screen() -> dict | None:
    """The card the HUD is showing right now, else None. The HUD deletes the card
    file when it times out or is dismissed."""
    if _last_card is None or not hud_running(use_cache=True):
        return None
    try:
        with open(HUD_CARD, encoding="utf-8") as f:
            cur = json.load(f)
    except (OSError, ValueError):
        return None
    if cur.get("id") != _last_card.get("id"):
        return None
    if not cur.get("pinned") and time.time() - cur["id"] > float(cur.get("ttl") or 0) + 1:
        return None
    return cur


def last_card() -> dict | None:
    return _last_card


def update_card(card: dict, seconds: float) -> bool:
    """Rewrite the card on screen in place (same id, so the HUD redraws it without a new
    pop-in) and keep it up `seconds` more. False if no card is up — e.g. it was dismissed."""
    global _last_card
    cur = card_on_screen()
    if cur is None:
        return False
    try:
        full = {**card, "id": cur["id"], "ttl": time.time() - cur["id"] + seconds}
        if cur.get("pinned"):
            full["pinned"] = True
        _write_atomic(HUD_CARD, json.dumps(full))
        _last_card = full
        return True
    except Exception as e:
        log.warning(f"HUD card update failed: {e}")
        return False


def pin_card() -> bool:
    """Keep the current card up until dismissed. False if no card is showing."""
    global _last_card
    cur = card_on_screen()
    if cur is None:
        return False
    cur["pinned"] = True
    _last_card = cur
    try:
        _write_atomic(HUD_CARD, json.dumps(cur))
        return True
    except OSError:
        return False


def hide_card() -> bool:
    """Take the card down. False if none was showing."""
    showing = card_on_screen() is not None
    try:
        os.remove(HUD_CARD)
    except OSError:
        pass
    return showing


def publish(**fields) -> None:
    """Merge fields into the live status and push it to the HUD if it's open."""
    try:
        with _lock:
            _status.update(fields)
            _status["ts"] = time.time()
            if not hud_running(use_cache=True):
                return
            _write_atomic(HUD_STATUS, json.dumps(_status))
    except Exception as e:
        log.debug(f"HUD publish skipped: {e}")


def _signal(cmd: str) -> None:
    _write_atomic(HUD_SIGNAL, cmd)


def _pythonw() -> str:
    # The pythonw beside *this* interpreter — shutil.which("pythonw") can pick a
    # different Python version that lacks our packages.
    cand = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    return cand if os.path.exists(cand) else sys.executable


def open_hud() -> bool:
    """Launch the HUD, or bring the running one to the front. True on success."""
    global _alive_cache, opened_at
    opened_at = time.monotonic()
    if hud_running():
        _signal("focus")
        return True
    if not os.path.exists(HUD_APP):
        log.error(f"hud_app.py not found at {HUD_APP}")
        return False
    try:
        # Seed the status so the HUD shows the last exchange immediately.
        with _lock:
            _write_atomic(HUD_STATUS, json.dumps({**_status, "ts": time.time()}))
        subprocess.Popen(
            [_pythonw(), HUD_APP],
            cwd=BASE_DIR,
            creationflags=subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP,
        )
        _alive_cache = (0.0, False)   # force a fresh check on the next publish
        return True
    except Exception as e:
        log.error(f"Failed to launch HUD: {e}")
        return False


def close_hud() -> bool:
    """Ask the HUD to close. False if it wasn't open."""
    if not hud_running():
        return False
    _signal("close")
    return True
