"""Timer app IPC, duration parsing, and timer/stopwatch/reminder handlers."""
import os
import re
import sys
import json
import datetime
import ctypes
import shutil
import logging
import threading
import subprocess
import time

import state
from config import (
    _TIMER_APP, _TIMER_QUEUE, _TIMER_STATE, _TIMER_PID,
    PROCESS_QUERY_LIMITED_INFORMATION, STILL_ACTIVE,
)
from paths import data, write_atomic
from tts import speak

log = logging.getLogger("JARVIS")

_REMIND_FILE = data(".reminders.json")          # written by timer_app.py

_MAX_TIMER_SECS = 24 * 3600


def _timer_pid_alive(pid: int) -> bool:
    try:
        h = ctypes.windll.kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
        if not h:
            return False
        c = ctypes.c_ulong()
        ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(c))
        ctypes.windll.kernel32.CloseHandle(h)
        return c.value == STILL_ACTIVE
    except Exception:
        return False


def _timer_launch() -> None:
    if not os.path.exists(_TIMER_APP):
        log.error(f"timer_app.py not found at {_TIMER_APP}")
        speak("Timer app not found.")
        return
    pid = None
    if os.path.exists(_TIMER_PID):
        try:
            with open(_TIMER_PID) as f:
                pid = int(f.read().strip())
        except Exception:
            pass
    if pid and _timer_pid_alive(pid):
        return
    try:
        pythonw = shutil.which("pythonw") or sys.executable
        subprocess.Popen(
            [pythonw, _TIMER_APP],
            creationflags=subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP,
        )
    except Exception as e:
        log.error(f"Failed to launch timer app: {e}")


_queue_lock = threading.Lock()


def _timer_send(cmd: dict) -> None:
    """Append to the queue timer_app drains. Written atomically (temp + os.replace) so
    the timer app never reads half a file; each entry has a qid so one that's read
    twice (the app took the queue between our read and our replace) runs once."""
    import uuid
    cmd = {**cmd, "qid": uuid.uuid4().hex}
    with _queue_lock:
        try:
            q: list = []
            if os.path.exists(_TIMER_QUEUE):
                with open(_TIMER_QUEUE, encoding="utf-8") as f:
                    q = json.load(f)
        except Exception:
            q = []
        q.append(cmd)
        tmp = _TIMER_QUEUE + ".tmp"
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(q, f)
            os.replace(tmp, _TIMER_QUEUE)
        except Exception as e:
            log.error(f"Timer queue write failed: {e}")
    _timer_launch()


def _parse_duration(text: str) -> int | None:
    text = re.sub(r"\bhalf\s+an?\s+hour\b",             "30 minutes", text, flags=re.I)
    text = re.sub(r"\bquarter\s+(?:of\s+an?\s+)?hour\b", "15 minutes", text, flags=re.I)
    text = re.sub(r"\ban?\s+hour\b",                     "1 hour",     text, flags=re.I)
    text = re.sub(r"\ba\s+minute\b",                     "1 minute",   text, flags=re.I)
    text = re.sub(r"\ba\s+second\b",                     "1 second",   text, flags=re.I)
    total = 0
    h = re.search(r"(\d+)\s*hour", text)
    m = re.search(r"(\d+)\s*min",  text)
    s = re.search(r"(\d+)\s*sec",  text)
    if h: total += int(h.group(1)) * 3600
    if m: total += int(m.group(1)) * 60
    if s: total += int(s.group(1))
    if total <= 0:
        return None
    return min(total, _MAX_TIMER_SECS)


def _duration_label(secs: int) -> str:
    mins, s = divmod(int(secs), 60)
    hrs,  m = divmod(mins, 60)
    parts = []
    if hrs: parts.append(f"{hrs}h")
    if m:   parts.append(f"{m}m")
    if s or not parts: parts.append(f"{s}s")
    return " ".join(parts)


def _spoken_duration(secs: int) -> str:
    """'1 hour 30 minutes' for speech — the '1h 30m' label reads as metres aloud."""
    mins, s_ = divmod(int(secs), 60)
    hrs, m = divmod(mins, 60)
    parts = [f"{v} {unit}{'s' * (v != 1)}" for v, unit in ((hrs, "hour"), (m, "minute"), (s_, "second")) if v]
    return " ".join(parts) or "0 seconds"


def parse_clock(text: str, now: datetime.datetime | None = None) -> datetime.datetime | None:
    """'7', '7am', '7:30 p.m.', 'noon', '9 tonight', '6 tomorrow' → next matching datetime.

    Without am/pm the soonest future reading wins (at 3 pm, "7" means 7 pm).
    """
    now = now or datetime.datetime.now()
    t = text.lower().replace(".", "").strip()
    tomorrow = "tomorrow" in t
    if re.search(r"\b(noon|midday)\b", t):
        h, m, mer = 12, 0, "pm"
    elif "midnight" in t:
        h, m, mer = 0, 0, "am"
    else:
        mt = re.search(r"\b(\d{1,2})(?::(\d{2}))?\s*(am|pm)?\b", t)
        if not mt:
            return None
        h, m, mer = int(mt.group(1)), int(mt.group(2) or 0), mt.group(3)
        if not mer:
            if re.search(r"\b(morning)\b", t):
                mer = "am"
            elif re.search(r"\b(afternoon|evening|tonight|night)\b", t):
                mer = "pm"
        if h > 23 or m > 59 or (mer and not 1 <= h <= 12):
            return None
        if mer == "pm" and h != 12:
            h += 12
        elif mer == "am" and h == 12:
            h = 0
    day = now.date() + datetime.timedelta(days=1 if tomorrow else 0)
    cands = [datetime.datetime.combine(day, datetime.time(h, m))]
    if not mer and 1 <= h <= 11:           # ambiguous 12-hour reading → also try pm
        cands.append(cands[0] + datetime.timedelta(hours=12))
    for c in sorted(cands):
        if c > now:
            return c
    return min(cands) + datetime.timedelta(days=1)


def _clock_label(dt: datetime.datetime) -> str:
    lbl = dt.strftime("%I:%M %p").lstrip("0").replace(":00 ", " ")
    if dt.date() != datetime.date.today():
        lbl += " tomorrow"
    return lbl


# ── Handlers ──────────────────────────────────────────────────────────────────
def handle_open_timer_app() -> None:
    speak("Opening the timer app.")
    _timer_launch()
    log.info("Timer app launched.")


def handle_timer(raw: str) -> None:
    secs = _parse_duration(raw)
    if not secs:
        speak("Couldn't parse that duration.")
        return
    label = _duration_label(secs)
    speak(f"Timer set for {_spoken_duration(secs)}.")
    _timer_send({"cmd": "timer", "label": label, "secs": secs})
    log.info(f"Timer queued: {label} ({secs}s).")


def handle_cancel_timer() -> None:
    speak("Cancelled.")
    _timer_send({"cmd": "cancel_all_timers"})
    log.info("Cancel-all-timers queued.")


def handle_reminder(duration_text: str, message: str) -> None:
    secs = _parse_duration(duration_text)
    if not secs:
        speak("I couldn't parse that duration.")
        return
    label = _duration_label(secs)
    speak(f"Reminder in {_spoken_duration(secs)}.")
    _timer_send({"cmd": "reminder", "message": message, "secs": secs})
    log.info(f"Reminder queued in {label}: {message}")


def handle_alarm(when_text: str) -> None:
    at = parse_clock(when_text)
    if not at:
        speak("I didn't catch the time for that alarm.")
        return
    secs = int((at - datetime.datetime.now()).total_seconds())
    label = _clock_label(at)
    h, m = divmod(round(secs / 60), 60)
    span = " ".join(x for x in (f"{h} hour{'s' * (h != 1)}" if h else "",
                                f"{m} minute{'s' * (m != 1)}" if m or not h else "") if x)
    speak(f"Alarm set for {label}. That's {span} from now.")
    _timer_send({"cmd": "timer", "label": f"Alarm {label}", "secs": secs})
    log.info(f"Alarm queued for {at:%Y-%m-%d %H:%M} ({secs}s).")


def handle_reminder_at(when_text: str | None, message: str) -> None:
    if not when_text:
        speak(f"When should I remind you? Say, for example, remind me to {message} in 10 minutes, "
              f"or at 5 pm.")
        return
    at = parse_clock(when_text)
    if not at:
        speak("I didn't catch the time for that reminder.")
        return
    secs = int((at - datetime.datetime.now()).total_seconds())
    speak(f"I'll remind you at {_clock_label(at)}.")
    _timer_send({"cmd": "reminder", "message": message, "secs": secs})
    log.info(f"Reminder queued for {at:%Y-%m-%d %H:%M}: {message}")


def handle_list_reminders() -> None:
    """"do I have any reminders": the timer app's reminders plus the bus leave alert."""
    from handlers.transit import alert_sentence
    try:
        due = sorted((r["due"], r["message"]) for r in _pending_reminders())
    except (OSError, ValueError, KeyError, TypeError) as e:
        log.warning(f"Reminders unreadable: {type(e).__name__}: {e}")
        speak("I couldn't read your reminders.")
        return
    parts = [f"{msg}, at {_clock_label(datetime.datetime.fromtimestamp(ts))}." for ts, msg in due[:5]]
    if len(due) > 5:
        parts.append(f"And {len(due) - 5} more.")
    if parts:
        parts.insert(0, "You have one reminder:" if len(due) == 1 else f"You have {len(due)} reminders:")
    bus = alert_sentence()
    if bus:
        parts.append(f"{'Also, for the bus: ' if parts else 'Just the bus. '}{bus}")
    speak(" ".join(parts) or "You don't have any reminders set.")


def _pending_reminders() -> list:
    """The timer app's reminders still to come, in the order they were set."""
    try:
        with open(_REMIND_FILE, encoding="utf-8") as f:
            return [r for r in json.load(f) if r["due"] > time.time()]
    except FileNotFoundError:
        return []


def handle_cancel_reminder(which: str | None = None) -> None:
    """"cancel the reminder" (which None: the only one, else ask which), "cancel all my reminders"
    ("all", the bus alert too), "cancel the last reminder", "cancel the reminder to call mom"."""
    from handlers.transit import leave_alert_set, _cancel_leave
    try:
        due = _pending_reminders()
    except (OSError, ValueError, KeyError, TypeError) as e:
        log.warning(f"Reminders unreadable: {type(e).__name__}: {e}")
        speak("I couldn't read your reminders.")
        return
    bus = leave_alert_set()
    if which == "last" and not due:
        which = None                                # only the bus alert, or nothing at all
    if which == "all":
        if not due and not bus:
            speak("You don't have any reminders set.")
            return
        if due:
            _timer_send({"cmd": "cancel_reminders", "dues": [r["due"] for r in due]})
        if bus:
            _cancel_leave()
        n = len(due) + bus
        speak("Reminder cancelled." if n == 1 else "Both reminders cancelled." if n == 2 else f"All {n} reminders cancelled.")
        return
    if which == "last":
        pick = due[-1:]
    elif which:
        words = set(re.findall(r"[a-z']+", which.lower())) - {"the", "a", "my", "to", "and"}
        pick = [r for r in due if words and words <= set(re.findall(r"[a-z']+", r["message"].lower()))]
        if not pick:
            speak(f"I couldn't find a reminder about {which}.")
            return
    elif len(due) + bus == 0:
        speak("You don't have any reminders set.")
        return
    elif len(due) + bus == 1:
        if bus:
            _cancel_leave()
            speak("Bus alert cancelled.")
            return
        pick = due
    else:
        names = [r["message"] for r in due[:4]] + (["the bus"] if bus else [])
        speak(f"You have {len(due) + bus} reminders: {', '.join(names)}. Which one? Say, for example, "
              f"cancel the reminder to {due[0]['message']}, or cancel all reminders.")
        return
    _timer_send({"cmd": "cancel_reminders", "dues": [r["due"] for r in pick]})
    speak(f"Cancelled the reminder to {pick[0]['message']}." if len(pick) == 1
          else f"Cancelled {len(pick)} reminders.")
    log.info(f"Cancelled {len(pick)} reminder(s).")


def _active_timers() -> list:
    try:
        with open(_TIMER_STATE) as f:
            return [t for t in json.load(f).get("timers", []) if not t.get("done")]
    except (OSError, ValueError):
        return []


def handle_timer_control(action: str, amount: str | None = None) -> None:
    timers = _active_timers()
    if not timers:
        speak("You don't have a timer running.")
        return
    if action == "pause":
        _timer_send({"cmd": "pause_timers"})
        speak("Timer paused." if len(timers) == 1 else f"Paused {len(timers)} timers.")
    elif action == "resume":
        _timer_send({"cmd": "resume_timers"})
        speak("Timer resumed." if len(timers) == 1 else f"Resumed {len(timers)} timers.")
    elif action == "add":
        secs = _parse_duration(amount or "")
        if not secs:
            speak("How much time should I add?")
            return
        _timer_send({"cmd": "add_time", "secs": secs})
        soonest = min(timers, key=lambda t: t.get("remaining", 1e9))
        speak(f"Added {_spoken_duration(secs)}. About {_spoken_duration(int(soonest['remaining'] + secs) // 60 * 60 or secs)} left.")
    log.info(f"Timer control: {action} {amount or ''}")


def handle_list_timers() -> None:
    if not os.path.exists(_TIMER_STATE):
        speak("You have no active timers.")
        log.info("list_timers requested.")
        return
    try:
        with open(_TIMER_STATE) as f:
            st = json.load(f)
        ts = [t for t in st.get("timers", []) if not t.get("done")]
        if not ts:
            speak("No active timers.")
        elif len(ts) == 1:
            speak(f"{ts[0]['label']}.")
        else:
            speak(f"{len(ts)} timers: {', '.join(t['label'] for t in ts)}.")
    except Exception:
        speak("Timer app not responding.")
    log.info("list_timers requested.")


def handle_stopwatch(action: str) -> None:
    _timer_send({"cmd": "stopwatch", "action": action})
    if action == "start":
        speak("Stopwatch started.")
    elif action == "stop":
        try:
            with open(_TIMER_STATE) as f:
                sw = json.load(f).get("stopwatch", {})
            elapsed = sw.get("elapsed", 0)
            m, s = divmod(int(elapsed), 60)
            h, m = divmod(m, 60)
            if h:
                speak(f"Stopped. {h}h {m}m {s}s.")
            elif m:
                speak(f"Stopped. {m}m {s}s.")
            else:
                speak(f"Stopped. {s}s.")
        except Exception:
            speak("Stopped.")
    elif action == "check":
        try:
            with open(_TIMER_STATE) as f:
                sw = json.load(f).get("stopwatch", {})
            if not sw.get("running"):
                speak("Not running.")
            else:
                elapsed = sw.get("elapsed", 0)
                m, s = divmod(int(elapsed), 60)
                h, m = divmod(m, 60)
                if h:
                    speak(f"{h}h {m}m {s}s.")
                elif m:
                    speak(f"{m}m {s}s.")
                else:
                    speak(f"{s}s.")
        except Exception:
            speak("Couldn't read stopwatch.")
    elif action == "reset":
        speak("Stopwatch reset.")
    elif action == "lap":
        speak("Lap recorded.")
    log.info(f"Stopwatch {action} queued.")


# ── Focus sessions (pomodoro) ─────────────────────────────────────────────────
_focus_stop: threading.Event | None = None
_focus_rounds = {"day": None, "n": 0}


_FOCUS_LOG   = data("focus_log.json")   # day → study rounds finished, for the weekly recap
_FOCUS_POLL  = 2          # seconds between looks at the timer window
_UNKNOWN = object()       # the timer window's state file was mid-write


def _timer_app_running() -> bool:
    try:
        with open(_TIMER_PID) as f:
            return _timer_pid_alive(int(f.read().strip()))
    except (OSError, ValueError):
        return False


def _focus_timer(label: str) -> dict | None:
    """The timer window's live (not finished) timer for `label`, else a finished one, else None.
    None too when the window isn't running (its last state file would look live forever);
    _UNKNOWN when the state file can't be read right now."""
    if not _timer_app_running():
        return None
    try:
        with open(_TIMER_STATE) as f:
            timers = json.load(f).get("timers", [])
    except (OSError, ValueError):
        return _UNKNOWN
    mine = [t for t in timers
            if t.get("label") == label or str(t.get("label", "")).startswith(label + " (")]
    return next((t for t in mine if not t.get("done")), mine[0] if mine else None)


def _log_round(day: datetime.date) -> None:
    rounds = focus_days()
    rounds[day.isoformat()] = rounds.get(day.isoformat(), 0) + 1
    keep = (day - datetime.timedelta(days=60)).isoformat()
    try:
        write_atomic(_FOCUS_LOG, json.dumps({d: n for d, n in rounds.items() if d >= keep}))
    except OSError as e:
        log.warning(f"Couldn't save the study round: {e}")


def focus_days() -> dict:
    """{"YYYY-MM-DD": study rounds finished}"""
    try:
        with open(_FOCUS_LOG, encoding="utf-8") as f:
            got = json.load(f)
        return got if isinstance(got, dict) else {}
    except (OSError, ValueError):
        return {}


_BROWSERS = {"brave.exe", "chrome.exe", "msedge.exe", "firefox.exe", "opera.exe", "vivaldi.exe"}


def _distraction() -> str | None:
    """The game or distracting site in the window you're using, else None."""
    from config import FOCUS_NUDGE_SITES, GAME_PROCS
    from handlers.screentime import _foreground_exe       # lazy
    exe = _foreground_exe() or ""
    game = GAME_PROCS.get(exe.removesuffix(".exe"))
    if game:
        return game
    if exe not in _BROWSERS:
        return None
    user32 = ctypes.windll.user32
    buf = ctypes.create_unicode_buffer(512)
    user32.GetWindowTextW(ctypes.c_void_p(user32.GetForegroundWindow()), buf, 512)
    return next((s for s in FOCUS_NUDGE_SITES if re.search(rf"\b{s}\b", buf.value, re.I)), None)


class _Nudger:
    """One gentle reminder per study round when a game or YouTube stays in front."""

    def __init__(self):
        self.what, self.since, self.done = None, 0.0, False

    def look(self, left: float) -> None:
        from config import FOCUS_NUDGE, FOCUS_NUDGE_AFTER
        if self.done or not FOCUS_NUDGE:
            return
        try:
            what = _distraction()
        except Exception as e:
            log.debug(f"Focus nudge check failed: {e}")
            return
        if what != self.what:
            self.what, self.since = what, time.time()
        if not what or time.time() - self.since < FOCUS_NUDGE_AFTER:
            return
        self.done = True
        log.info(f"Focus nudge: {what}")
        mins = max(1, round(left / 60))
        speak(f"{what} is open. If it's for studying, carry on. If not, you've got "
              f"{mins} minute{'s' * (mins != 1)} left in this round.")


def _focus_wait(stop: threading.Event, label: str, secs: int) -> str:
    """Wait out one Focus/Break round. Follows the timer window, so pausing the timer
    there pauses the round. "done", "stopped" (stop focus / replaced), or "closed": you
    closed that timer or the timer window."""
    start, seen, missing = time.time(), False, 0
    nudger = _Nudger() if label == "Focus" else None         # breaks are yours
    while not stop.wait(_FOCUS_POLL):
        t = _focus_timer(label)
        if t is _UNKNOWN:
            continue
        if t is not None and not t.get("done"):
            seen, missing = True, 0
            if nudger and not t.get("paused"):
                nudger.look(t.get("remaining", 0))
            continue
        if seen:
            if t is not None:
                return "done"
            missing += 1
            if missing >= 2:                 # gone twice in a row, not a blip
                return "closed"
            continue
        if time.time() - start >= secs:      # the window never showed it: go by the clock
            return "done"
    return "stopped"


def _focus_end(stop: threading.Event, why: str) -> None:
    if _focus_stop is not stop:
        return                               # a newer session has taken over
    stop.set()
    state.focus_session = False              # games allowed again
    for label in ("Focus", "Break"):
        _timer_send({"cmd": "cancel_timer", "label": label})
    log.info(f"Focus mode ended ({why}).")
    speak("Focus mode stopped. Nice work." if why == "closed" else "Focus mode stopped.")


def _focus_worker(stop: threading.Event, focus_secs: int, break_secs: int) -> None:
    """Study → break → study … until "stop focus" or you close the timer."""
    while True:
        r = _focus_wait(stop, "Focus", focus_secs)
        if r != "done":
            if r == "closed":
                _focus_end(stop, r)
            return
        today = datetime.date.today()
        if _focus_rounds["day"] != today:
            _focus_rounds.update(day=today, n=0)
        _focus_rounds["n"] += 1
        n = _focus_rounds["n"]
        _log_round(today)
        long_break = n % 4 == 0
        brk = max(break_secs, 15 * 60) if long_break else break_secs
        tally = f"That's {n} focus sessions today. " if n > 1 else ""
        msg = f"Study round done. {tally}Take a {brk // 60}-minute {'long ' * long_break}break."
        state.notify("Break time", msg)
        speak(msg)
        _timer_send({"cmd": "cancel_timer", "label": "Focus"})      # clear the finished card
        _timer_send({"cmd": "timer", "label": "Break", "secs": brk})
        r = _focus_wait(stop, "Break", brk)
        if r != "done":
            if r == "closed":
                _focus_end(stop, r)
            return
        msg = (f"Break's over. Round {n + 1}: {_spoken_duration(focus_secs)} of study. "
               "Say stop focus to finish.")
        state.notify("Break's over", msg)
        speak(msg)
        _timer_send({"cmd": "cancel_timer", "label": "Break"})
        _timer_send({"cmd": "timer", "label": "Focus", "secs": focus_secs})


def _offer_close_game() -> None:
    """Focus mode is for studying: if a game is already running, offer to close it."""
    game = state.game_active
    if not game:
        return
    state.pending_action = {"kind": "close_game", "data": game, "at": time.time()}
    speak(f"{game} is still running. Close it so you can study? Say yes.")


def handle_focus(action: str = "start", minutes: int | None = None) -> None:
    global _focus_stop
    if action == "stop":
        if _focus_stop is None or _focus_stop.is_set():
            speak("There's no focus session running.")
            return
        _focus_stop.set()
        state.focus_session = False
        _timer_send({"cmd": "cancel_timer", "label": "Focus"})
        _timer_send({"cmd": "cancel_timer", "label": "Break"})
        speak("Focus session stopped.")
        log.info("Focus session stopped.")
        return
    if _focus_stop is not None:
        _focus_stop.set()                                   # replace a running one
    for label in ("Focus", "Break"):                        # and clear finished cards
        _timer_send({"cmd": "cancel_timer", "label": label})
    mins = max(1, min(int(minutes or 25), 180))
    brk = 5 * 60 if mins <= 30 else 10 * 60
    _focus_stop = threading.Event()
    state.focus_session = True
    _timer_send({"cmd": "timer", "label": "Focus", "secs": mins * 60})
    threading.Thread(target=_focus_worker, args=(_focus_stop, mins * 60, brk),
                     name="focus-session", daemon=True).start()
    speak(f"Study time: {_spoken_duration(mins * 60)} rounds with {brk // 60}-minute breaks, "
          "until you say stop focus or close the timer. Games are off till then.")
    _offer_close_game()
    log.info(f"Focus session: {mins} min")
