"""Lower other apps' volume while JARVIS speaks, then restore it ("ducking").

Windows remembers per-app volume, so a crash mid-sentence would leave Spotify
quiet for good. Every duck is therefore journalled to .duck_state.json and
restored on the next start (restore_leftovers()). A restore only touches an app
whose volume is still exactly what we set — if you moved it yourself, it stays.
"""
import json
import logging
import os
import threading

from config import BASE_DIR, DUCKING, DUCK_LEVEL, DUCK_EXCLUDE

log = logging.getLogger("JARVIS")

_STATE_FILE = os.path.join(BASE_DIR, ".duck_state.json")
_lock = threading.Lock()
_ducked: dict = {}          # pid → {"orig": float, "set": float, "name": str}
_gen = 0                    # bumps on every duck; stale restore timers bail out
_ACTIVE = 1                 # AudioSessionStateActive


def _sessions():
    import comtypes
    from pycaw.pycaw import AudioUtilities
    comtypes.CoInitialize()
    for s in AudioUtilities.GetAllSessions():
        try:
            if s.Process is None or s.ProcessId == os.getpid():
                continue
            yield s, s.Process.name().lower().removesuffix(".exe")
        except Exception:
            continue


def _save() -> None:
    try:
        if _ducked:
            tmp = _STATE_FILE + ".tmp"
            with open(tmp, "w") as f:
                json.dump({str(k): v for k, v in _ducked.items()}, f)
            os.replace(tmp, _STATE_FILE)
        elif os.path.exists(_STATE_FILE):
            os.remove(_STATE_FILE)
    except OSError as e:
        log.debug(f"Duck journal write failed: {e}")


def duck() -> None:
    """Quiet every app that's currently making sound (idempotent)."""
    global _gen
    if not DUCKING:
        return
    with _lock:
        _gen += 1
        try:
            for s, name in _sessions():
                if s.ProcessId in _ducked or s.State != _ACTIVE:
                    continue
                if any(name.startswith(x) for x in DUCK_EXCLUDE):
                    continue
                vol = s.SimpleAudioVolume
                orig = vol.GetMasterVolume()
                if orig <= 0.05 or vol.GetMute():
                    continue
                new = round(orig * DUCK_LEVEL, 4)
                vol.SetMasterVolume(new, None)
                _ducked[s.ProcessId] = {"orig": orig, "set": new, "name": name}
        except Exception as e:
            log.debug(f"Duck failed: {e}")
        _save()


def _restore(entries: dict) -> dict:
    """Restore what's still ours; returns entries we couldn't find (app closed)."""
    left = dict(entries)
    for s, _ in _sessions():
        e = left.pop(s.ProcessId, None)
        if e is None:
            continue
        vol = s.SimpleAudioVolume
        if abs(vol.GetMasterVolume() - e["set"]) < 0.01:      # untouched by the user
            vol.SetMasterVolume(float(e["orig"]), None)
    return left


def unduck_soon(delay: float = 0.7, still_speaking=lambda: False) -> None:
    """Restore after a short pause, unless JARVIS starts talking again —
    so back-to-back sentences don't pump the music up and down."""
    if not _ducked:
        return
    gen = _gen

    def later():
        threading.Event().wait(delay)
        with _lock:
            if gen != _gen or still_speaking() or not _ducked:
                return
            try:
                _restore(_ducked)
            except Exception as e:
                log.debug(f"Unduck failed: {e}")
            _ducked.clear()
            _save()
    threading.Thread(target=later, daemon=True, name="unduck").start()


def restore_leftovers() -> None:
    """At startup: undo a duck that a crash left behind."""
    try:
        with open(_STATE_FILE) as f:
            entries = {int(k): v for k, v in json.load(f).items()}
    except (OSError, ValueError):
        return
    with _lock:
        try:
            _restore(entries)
            log.warning(f"Restored app volumes left lowered by a previous crash: "
                        f"{', '.join(e['name'] for e in entries.values())}")
        except Exception as e:
            log.warning(f"Couldn't restore leftover ducked volumes: {e}")
        try:
            os.remove(_STATE_FILE)
        except OSError:
            pass
