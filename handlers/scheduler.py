"""Scheduled commands: "every weekday at 8 do good morning", "at 11 pm run goodnight".

Any voice command can run on a schedule. Saved in %LOCALAPPDATA%\\JARVIS\\schedules.json;
a named thread ("schedule-watch") checks every 15 s and runs due ones through
process_command(), as if you'd said them. While a game is running, a due command waits
until the game closes (up to 3 hours). A missed time (PC off) is skipped, not caught up.
"""
import datetime
import json
import os
import re
import threading
import time

import state
from logging_config import log
from paths import data
from tts import speak, show_or_say

FILE = data("schedules.json")
_lock = threading.Lock()
_GRACE_S = 300               # started late (JARVIS was busy/booting) — still run it within 5 min
_HOLD_MAX_S = 3 * 3600

_DAY_NAMES = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"]
_DAY_ALIASES = {d[:3]: i for i, d in enumerate(_DAY_NAMES)} | {"tues": 1, "thur": 3, "thurs": 3}
# Commands that must never fire on their own.
_NOT_SCHEDULABLE = {"schedule", "send_pending", "confirm", "abort", "ai_empty", "dictation", "lecture",
                    "card", "resume_speech", "repeat_last"}

_held: list = []             # [(due epoch, entry)] waiting for a game to close


def parse_days(text: str | None) -> list | None:
    """'every weekday' → [0..4]; 'on mondays and fridays' → [0, 4]; None/'' → None (one-off)."""
    if not text:
        return None
    t = text.lower()
    if re.search(r"\b(?:day|daily|night|morning|evening)\b", t) and not re.search(r"week", t):
        return list(range(7))
    if "weekday" in t:
        return [0, 1, 2, 3, 4]
    if "weekend" in t:
        return [5, 6]
    days = []
    for w in re.findall(r"[a-z]+", t):
        w = w.rstrip("s") if w.rstrip("s") in _DAY_NAMES else w
        if w in _DAY_NAMES:
            days.append(_DAY_NAMES.index(w))
        elif w in _DAY_ALIASES:
            days.append(_DAY_ALIASES[w])
    return sorted(set(days)) or None


def describe(e: dict) -> str:
    hm = datetime.datetime.strptime(e["time"], "%H:%M")
    clock = hm.strftime("%I:%M %p").lstrip("0").replace(":00 ", " ")
    days = e.get("days")
    if days is None:
        d = datetime.date.fromisoformat(e["date"])
        when = "today" if d == datetime.date.today() else \
            "tomorrow" if d == datetime.date.today() + datetime.timedelta(days=1) else d.strftime("%A")
        return f"{when} at {clock}"
    if days == list(range(7)):
        return f"every day at {clock}"
    if days == [0, 1, 2, 3, 4]:
        return f"weekdays at {clock}"
    if days == [5, 6]:
        return f"weekends at {clock}"
    names = [_DAY_NAMES[d].title() + "s" for d in days]
    return (", ".join(names[:-1]) + " and " + names[-1] if len(names) > 1 else names[0]) + f" at {clock}"


def load() -> list:
    try:
        with open(FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return []


def _save(entries: list) -> None:
    tmp = FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(entries, f, indent=1)
    os.replace(tmp, FILE)


def add(when_days: str | None, when_time: str, command: str, now: datetime.datetime | None = None) -> dict | str:
    """New entry, or a spoken reason it can't be scheduled."""
    from handlers.timers import parse_clock           # lazy: handlers don't import each other at load
    from intent_parser import parse_intent
    now = now or datetime.datetime.now()
    command = command.strip(" .,")
    intent = parse_intent(command)[0]
    if intent in _NOT_SCHEDULABLE or not command:
        return "I can't schedule that one."
    days = parse_days(when_days)
    once_tomorrow = bool(when_days and "tomorrow" in when_days.lower())
    at = parse_clock(when_time + (" tomorrow" if once_tomorrow else ""), now=now)
    if at is None:
        return "I didn't catch the time."
    if days is not None and not re.search(r"\b(?:am|pm|a\.m|p\.m|noon|midnight|morning|evening|night)\b",
                                          (when_time + " " + (when_days or "")).lower()) \
            and re.fullmatch(r"\s*\d{1,2}(?::\d{2})?\s*", when_time):
        # A repeating "at 8" has no "soonest" reading — mornings are the likelier one.
        h = int(when_time.split(":")[0])
        if 1 <= h <= 11 and at.hour >= 12:
            at = at - datetime.timedelta(hours=12)
    entry = {"id": int(time.time() * 1000) % 10**9, "command": command, "intent": intent,
             "time": at.strftime("%H:%M"), "days": days,
             "date": None if days is not None else at.date().isoformat(), "last": None}
    with _lock:
        entries = load()
        entries.append(entry)
        _save(entries)
    return entry


def _due(e: dict, now: datetime.datetime) -> datetime.datetime | None:
    """The scheduled datetime if `e` should run now (within the grace window), else None."""
    hh, mm = map(int, e["time"].split(":"))
    if e.get("days") is None:
        d = datetime.date.fromisoformat(e["date"])
    else:
        d = now.date()
        if now.weekday() not in e["days"]:
            # Just after midnight, a 23:59 slot from yesterday could still be in grace.
            d = d - datetime.timedelta(days=1)
            if d.weekday() not in e["days"]:
                return None
    at = datetime.datetime.combine(d, datetime.time(hh, mm))
    key = at.isoformat(timespec="minutes")
    if e.get("last") == key:
        return None
    if at <= now < at + datetime.timedelta(seconds=_GRACE_S):
        return at
    return None


def _run(entry: dict) -> None:
    from handlers import process_command               # lazy — the package imports this module
    log.info(f"⏰ Scheduled: {entry['command']!r} ({describe(entry)})")

    def _go():
        was_talking = state.convo_active
        process_command(entry["command"])
        if not was_talking:
            # You didn't say anything — don't open the no-wake-word follow-up window.
            state.convo_end()
    threading.Thread(target=_go, daemon=True, name="scheduled-cmd").start()


def tick(now: datetime.datetime | None = None, run=None) -> list:
    """One pass: run (or hold) everything due. Returns the entries that ran. `run` is for tests."""
    run = run or _run
    now = now or datetime.datetime.now()
    ran = []
    with _lock:
        entries = load()
        changed = False
        for e in list(entries):
            at = _due(e, now)
            if at is None:
                if e.get("days") is None and datetime.datetime.combine(
                        datetime.date.fromisoformat(e["date"]),
                        datetime.time(*map(int, e["time"].split(":")))) + datetime.timedelta(seconds=_GRACE_S) < now:
                    entries.remove(e)            # a one-off whose time passed while JARVIS was off
                    changed = True
                continue
            e["last"] = at.isoformat(timespec="minutes")
            changed = True
            if e.get("days") is None:
                entries.remove(e)
            if state.game_active:
                _held.append((time.time(), dict(e)))
                log.info(f"Holding scheduled {e['command']!r} until {state.game_active} closes.")
            else:
                ran.append(e)
        if changed:
            _save(entries)
    if not state.game_active and _held:
        fresh = [e for t, e in _held if time.time() - t < _HOLD_MAX_S]
        _held.clear()
        ran.extend(fresh)
    for e in ran:
        run(e)
    return ran


def _loop() -> None:
    while True:
        try:
            tick()
        except Exception as e:
            log.warning(f"Schedule check failed: {e}", exc_info=True)
        time.sleep(15)


def start_schedule_watch() -> None:
    threading.Thread(target=_loop, daemon=True, name="schedule-watch").start()


# ── Voice handlers ────────────────────────────────────────────────────────────
def handle_schedule(action: str, a: str | None = None, b: str | None = None, c: str | None = None) -> None:
    if action == "add":
        r = add(a, b, c)
        if isinstance(r, str):
            speak(r)
            return
        when = describe(r)
        speak(f"Done. {when[0].upper() + when[1:]}, I'll run {r['command']}.")
        return
    entries = load()
    if action == "list":
        if not entries:
            speak("Nothing is scheduled.")
            return
        lines = [f"{e['command']}, {describe(e)}" for e in entries]
        msg = f"{len(entries)} scheduled: " + ". ".join(lines) + "."
        show_or_say(msg, {"title": "SCHEDULE", "subtitle": f"{len(entries)} COMMANDS",
                          "rows": [[describe(e), e["command"]] for e in entries],
                          "cols": [[0, "w"], [0.45, "w"]], "text": msg})
        return
    if action == "clear":
        with _lock:
            _save([])
        speak(f"Cleared {len(entries)} scheduled command{'s' * (len(entries) != 1)}." if entries
              else "Nothing was scheduled.")
        return
    if action == "delete":
        q = (a or "").lower().strip()
        with _lock:
            entries = load()
            match = [e for e in entries if q and (q in e["command"].lower() or e["command"].lower() in q)]
            if not match:
                speak(f"There's no {q} schedule.")
                return
            for e in match:
                entries.remove(e)
            _save(entries)
        speak("Removed " + "; ".join(f"{e['command']}, {describe(e)}" for e in match) + ".")
