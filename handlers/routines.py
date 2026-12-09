"""Multi-step routines ("goodnight")."""
import ctypes
import json
import logging
import time

from config import _TIMER_STATE
from tts import speak
import state

log = logging.getLogger("JARVIS")


def _next_wakeup() -> str | None:
    """Soonest alarm or reminder from the timer app's state file."""
    try:
        with open(_TIMER_STATE) as f:
            st = json.load(f)
    except (OSError, ValueError):
        return None
    alarms = [t for t in st.get("timers", [])
              if not t.get("done") and str(t.get("label", "")).startswith("Alarm")]
    if alarms:
        a = min(alarms, key=lambda t: t.get("remaining", 1e9))
        return f"Your alarm is set for {a['label'][6:]}."
    rem = [r for r in st.get("reminders", []) if r.get("due", 0) > time.time()]
    if rem:
        r = min(rem, key=lambda r: r["due"])
        return f"First reminder: {r['message']} at {time.strftime('%I:%M %p', time.localtime(r['due'])).lstrip('0')}."
    return None


def handle_goodnight() -> None:
    """Pause music, mention tomorrow's alarm and weather, then lock the PC."""
    # Lazy imports keep handlers decoupled at import time (CLAUDE.md).
    from handlers.media import _control_spotify, _get_spotify_now_playing
    try:
        if _get_spotify_now_playing():
            _control_spotify("playpause")
    except Exception as e:
        log.warning(f"Goodnight: couldn't pause Spotify: {e}")

    parts = ["Goodnight."]
    wake = _next_wakeup()
    parts.append(wake or "No alarm set, so sleep in.")
    try:
        from handlers.info import get_weather_sentence
        w = get_weather_sentence(None, "tomorrow")
        if w:
            parts.append(w)
    except Exception as e:
        log.warning(f"Goodnight: weather failed: {e}")
    parts.append("Locking up.")
    speak(" ".join(parts))
    state.convo_end()                   # no "anything else?" follow-up at bedtime
    try:
        from tts import _tts_queue
        _tts_queue.join()
    except Exception:
        time.sleep(3)
    ctypes.windll.user32.LockWorkStation()
    log.info("Goodnight routine done.")
