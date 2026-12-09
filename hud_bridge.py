"""Bridge between the JARVIS process and the Command Center (hud_app.py).

The HUD is a separate tkinter process, so they talk through small files in
BASE_DIR (same pattern as the timer app):
  .hud_pid          HUD writes its PID on start, removes it on exit.
  .hud_signal       JARVIS → HUD one-shot command ("focus" / "close").
  .hud_status.json  JARVIS → HUD live status: speaking flag, last heard, last reply.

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

HUD_APP    = os.path.join(BASE_DIR, "hud_app.py")
HUD_PID    = os.path.join(BASE_DIR, ".hud_pid")
HUD_SIGNAL = os.path.join(BASE_DIR, ".hud_signal")
HUD_STATUS = os.path.join(BASE_DIR, ".hud_status.json")

_lock = threading.Lock()
_status: dict = {"speaking": False, "listening": False, "heard": "", "reply": "", "intent": ""}
_alive_cache = (0.0, False)   # (checked_at, alive) — avoid an OpenProcess per publish
_ALIVE_TTL = 2.0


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
    os.replace(tmp, path)   # readers never see a half-written file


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
    global _alive_cache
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
