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


def _safe(fn, *a):
    try:
        return fn(*a)
    except Exception as e:
        log.warning(f"Recap part failed ({getattr(fn, '__name__', fn)}): {e}")
        return None


def _screen_part(late: bool) -> str | None:
    from handlers.screentime import totals, spoken_time
    t = totals("today")
    if late:                                  # after midnight: "today" so far is mostly last night
        for k, v in totals("yesterday").items():
            t[k] = t.get(k, 0) + v
    total = sum(t.values())
    if total < 600:
        return None
    top = max(t, key=t.get)
    return f"You were on the PC for {spoken_time(total)}{' today' if not late else ''}, mostly in {top}."


def _calendar_part(late: bool) -> str | None:
    from handlers.agenda import configured, _day_events, _clock
    if not configured():
        return None
    offset = 0 if late else 1
    evs = [e for e in _day_events(offset, late) if not e["all_day"]] or _day_events(offset, late)
    day = "later today" if late else "tomorrow"
    if not evs:
        return f"Nothing on your calendar {day}."
    e = evs[0]
    when = "all day" if e["all_day"] else f"at {_clock(e['start'])}"
    more = len(evs) - 1
    return f"First thing {day}: {e['title']} {when}{f', plus {more} more' if more else ''}."


def _due_part(late: bool) -> str | None:
    import datetime
    from handlers.agenda import deadlines_configured, deadlines_between
    if not deadlines_configured():
        return None
    now = datetime.datetime.now().astimezone()
    end = (now + datetime.timedelta(days=0 if late else 1)).replace(hour=23, minute=59, second=59)
    evs = deadlines_between(now, end)
    if not evs:
        return None
    names = ", ".join(e["title"] for e in evs[:3]) + (f" and {len(evs) - 3} more" if len(evs) > 3 else "")
    return f"Due by {'tonight' if late else 'tomorrow night'}: {names}."


def _fajr_part() -> str | None:
    from handlers import prayer
    st = prayer._state()
    if not st.get("enabled", True):
        return None
    loc = prayer._location(st)
    if not loc:
        return None
    now, today, tomorrow, _ = prayer._today_and_next(loc)
    t = today["fajr"] if today["fajr"] > now else tomorrow["fajr"]
    return f"Fajr is at {prayer._clock(t)}."


def recap_parts() -> list:
    """End-of-day recap: screen time, tomorrow's first event, what's due, Fajr."""
    import datetime
    late = datetime.datetime.now().hour < 5
    return [p for p in (_safe(_screen_part, late), _safe(_calendar_part, late),
                        _safe(_due_part, late), _safe(_fajr_part)) if p]


def handle_daily_recap() -> None:
    parts = recap_parts()
    speak(" ".join(parts) if parts else "Not much to report today.")


def _names(evs: list, limit: int = 2) -> str:
    """The first few titles, cut at about 45 characters (course feeds have very long ones)."""
    import textwrap
    from wording import join_and
    names = [textwrap.shorten(e["title"], 46, placeholder="").rstrip(" -,(") for e in evs[:limit]]
    return join_and(names + [f"{len(evs) - limit} more"] if len(evs) > limit else names)


def _week_screen() -> tuple | None:
    from handlers.screentime import totals, spoken_time, _short
    t = totals("week")
    total = sum(t.values())
    if total < 600:
        return None
    top = list(t.items())[:5]
    return (f"This week you were on the PC for {spoken_time(total)}, mostly in {top[0][0]}.",
            {"heading": "SCREEN TIME", "right": _short(total), "rows": [[n, _short(s)] for n, s in top]})


def _week_focus() -> tuple | None:
    import datetime
    from handlers.timers import focus_days
    since = (datetime.date.today() - datetime.timedelta(days=6)).isoformat()
    n = sum(v for d, v in focus_days().items() if d >= since)
    return (f"You finished {n} study round{'s' * (n != 1)}.",
            {"heading": "STUDY ROUNDS", "right": str(n)}) if n else None


def _week_due(ahead: bool) -> tuple | None:
    """What was due in the last 7 days / what's due in the next 7. (Nothing says if it was handed in.)"""
    import datetime
    from handlers.agenda import deadlines_configured, deadlines_between, _due_when
    if not deadlines_configured():
        return None
    now = datetime.datetime.now().astimezone()
    week = datetime.timedelta(days=7)
    evs = deadlines_between(now, now + week) if ahead else deadlines_between(now - week, now)
    if not evs:
        return ("Nothing's due in the next week.", {"heading": "DUE NEXT", "right": "nothing"}) if ahead else None
    if ahead:
        return (f"Due in the next week: {_names(evs)}.",
                {"heading": "DUE NEXT", "right": str(len(evs)),
                 "rows": [[e["title"], _due_when(e, now)] for e in evs[:6]]})
    return (f"{_names(evs)} {'was' if len(evs) == 1 else 'were'} due.",
            {"heading": "WAS DUE", "right": str(len(evs)), "rows": [[e["title"], f"{e['start']:%A}"] for e in evs[:5]]})


def handle_weekly_recap() -> None:
    from tts import show_or_say
    parts = [p for p in (_safe(_week_screen), _safe(_week_focus), _safe(_week_due, False), _safe(_week_due, True)) if p]
    if not parts:
        speak("Not much to report this week.")
        return
    text = " ".join(p[0] for p in parts)
    show_or_say(text, {"title": "YOUR WEEK", "subtitle": "LAST 7 DAYS", "text": text, "sections": [p[1] for p in parts]})


def handle_goodnight() -> None:
    """Pause music, recap the day (screen time, tomorrow, Fajr), mention the alarm and weather, lock the PC."""
    # Lazy imports keep handlers decoupled at import time (CLAUDE.md).
    from handlers.media import _control_spotify, _get_spotify_now_playing
    try:
        if _get_spotify_now_playing():
            _control_spotify("playpause")
    except Exception as e:
        log.warning(f"Goodnight: couldn't pause Spotify: {e}")

    parts = ["Goodnight."] + recap_parts()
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
