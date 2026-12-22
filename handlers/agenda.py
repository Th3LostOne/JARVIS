"""Calendar from private iCal links ("what's on my calendar today").

Works with Google, Outlook, iCloud — anything that publishes an .ics link. The
links live in local_secrets.py (CALENDAR_ICS_URL); recurring events are expanded
with recurring_ical_events. Feeds are cached for 10 minutes.
"""
import datetime
import logging
import threading
import time

import requests

import json
import re

import state
from config import (CALENDAR_ICS_URLS, BRIGHTSPACE_ICS_URLS, DEADLINE_WORDS,
                    DEADLINE_ALERT_HOURS)
from paths import data
from tts import speak, show_or_say

log = logging.getLogger("JARVIS")

_CACHE_SECS = 600
_cache: dict = {}            # url → (fetched_at, icalendar.Calendar)
_lock = threading.Lock()


def configured() -> bool:
    return bool(CALENDAR_ICS_URLS)


def _calendars(urls: list | None = None) -> list:
    import icalendar
    cals = []
    with _lock:
        for url in (CALENDAR_ICS_URLS if urls is None else urls):
            hit = _cache.get(url)
            if hit and time.time() - hit[0] < _CACHE_SECS:
                cals.append(hit[1])
                continue
            try:
                url_ = url.replace("webcal://", "https://", 1)
                r = requests.get(url_, timeout=10)
                r.raise_for_status()
                cal = icalendar.Calendar.from_ical(r.content)
                _cache[url] = (time.time(), cal)
                cals.append(cal)
            except Exception as e:
                log.warning(f"Calendar fetch failed ({len(url)}-char link): {type(e).__name__}: {e}")
                if hit:
                    cals.append(hit[1])         # stale beats nothing
    return cals


def _as_local(v) -> tuple:
    """(aware local datetime, all_day)."""
    if isinstance(v, datetime.datetime):
        if v.tzinfo is None:
            v = v.astimezone()
        return v.astimezone(), False
    return datetime.datetime.combine(v, datetime.time()).astimezone(), True


def events_between(start: datetime.datetime, end: datetime.datetime,
                   urls: list | None = None) -> list:
    """[{'start', 'end', 'title', 'all_day', 'where'}] sorted by start."""
    import recurring_ical_events
    out, seen = [], set()
    for cal in _calendars(urls):
        for ev in recurring_ical_events.of(cal).between(start, end):
            if str(ev.get("STATUS", "")).upper() == "CANCELLED":
                continue
            s, all_day = _as_local(ev.decoded("DTSTART"))
            e = _as_local(ev.decoded("DTEND"))[0] if ev.get("DTEND") else s
            title = str(ev.get("SUMMARY", "Untitled event")).strip()
            key = (title, s)
            if key in seen:
                continue
            seen.add(key)
            out.append({"start": s, "end": e, "title": title, "all_day": all_day,
                        "where": str(ev.get("LOCATION", "")).split(",")[0].strip()})
    return sorted(out, key=lambda x: (not x["all_day"], x["start"]))


def _clock(dt: datetime.datetime) -> str:
    return f"{dt:%I:%M %p}".lstrip("0").replace(":00 ", " ")


def _day_bounds(offset: int) -> tuple:
    d = datetime.date.today() + datetime.timedelta(days=offset)
    start = datetime.datetime.combine(d, datetime.time()).astimezone()
    return start, start + datetime.timedelta(days=1)


def _describe(evs: list) -> str:
    parts = []
    for e in evs[:5]:
        if e["all_day"]:
            parts.append(f"{e['title']}, all day")
        else:
            parts.append(f"{e['title']} at {_clock(e['start'])}")
    more = f", and {len(evs) - 5} more" if len(evs) > 5 else ""
    return "; ".join(parts) + more


# ── Command Center cards ──────────────────────────────────────────────────────
def event_rows(evs: list, now: datetime.datetime, show_day: bool = False) -> tuple:
    """(rows, colours): in progress green, starting within the hour amber, over dim."""
    rows, colors = [], []
    for e in evs:
        when = "ALL DAY" if e["all_day"] else f"{e['start']:%H:%M}"
        if show_day:
            when = f"{e['start']:%a}".upper() + " " + when
        rows.append([when, e["title"], e["where"]])
        if not e["all_day"] and e["end"] <= now:
            colors.append("dim")
        elif not e["all_day"] and e["start"] <= now < e["end"]:
            colors.append("green")
        elif not e["all_day"] and (e["start"] - now).total_seconds() < 3600:
            colors.append("amber")
        else:
            colors.append(None)
    return rows, colors


def deadline_rows(evs: list, now: datetime.datetime) -> tuple:
    """(rows, colours): due within 24 h red, within 3 days amber; live countdown."""
    rows, colors = [], []
    for e in evs:
        left = (e["start"] - now).total_seconds()
        when = f"{e['start']:%a %d}".upper() + ("" if e["all_day"] else f" {e['start']:%H:%M}")
        rows.append([when, e["title"], {"until": e["start"].timestamp()}])
        colors.append("red" if left < 86400 else "amber" if left < 3 * 86400 else None)
    return rows, colors


_EVENT_COLS = [[0, "w"], [0.2, "w"], [1.0, "e"]]
_EVENT_COLS_DAY = [[0, "w"], [0.24, "w"], [1.0, "e"]]
_DUE_COLS = [[0, "w"], [0.24, "w"], [1.0, "e"]]


def _day_events(offset: int, upcoming_only: bool) -> list:
    start, end = _day_bounds(offset)
    now = datetime.datetime.now().astimezone()
    evs = events_between(max(start, now) if (offset == 0 and upcoming_only) else start, end)
    if offset == 0 and upcoming_only:
        evs = [e for e in evs if e["all_day"] or e["end"] > now]
    return evs


def agenda_section(offset: int = 0) -> dict | None:
    """Briefing dashboard section, None if not configured or nothing on."""
    if not configured():
        return None
    evs = _day_events(offset, True)
    if not evs:
        return None
    rows, colors = event_rows(evs, datetime.datetime.now().astimezone())
    return {"heading": "TODAY" if offset == 0 else "TOMORROW", "rows": rows,
            "row_colors": colors, "cols": _EVENT_COLS}


def deadlines_section(days: int = 3) -> dict | None:
    if not deadlines_configured():
        return None
    now = datetime.datetime.now().astimezone()
    evs = deadlines_between(now, now + datetime.timedelta(days=days))
    if not evs:
        return None
    rows, colors = deadline_rows(evs, now)
    return {"heading": "DUE", "right": f"NEXT {days} DAYS", "rows": rows,
            "row_colors": colors, "cols": _DUE_COLS}


def agenda_sentence(offset: int = 0, upcoming_only: bool = True) -> str | None:
    """For the briefing: 'You have 2 events today: …' — None if not configured."""
    if not configured():
        return None
    now = datetime.datetime.now().astimezone()
    evs = _day_events(offset, upcoming_only)
    day = "today" if offset == 0 else "tomorrow"
    if not evs:
        return f"Nothing on your calendar {day}{' for the rest of the day' if offset == 0 and now.hour >= 12 else ''}."
    n = len(evs)
    return f"You have {n} event{'s' * (n != 1)} {day}: {_describe(evs)}."


def next_event_when(e: dict, now: datetime.datetime) -> str:
    """'in 20 minutes', 'tomorrow at 9 AM', 'Monday at 2 PM', 'on Monday December 28, all day'."""
    days = (e["start"].date() - now.date()).days
    day = ("today" if days == 0 else "tomorrow" if days == 1 else
           f"{e['start']:%A}" if days < 7 else f"{e['start']:%A %B} {e['start'].day}")
    if e["all_day"]:
        return f"{day}, all day" if days <= 1 else f"on {day}, all day"
    mins = int((e["start"] - now).total_seconds() // 60)
    if mins <= 0:
        return "now"
    if mins < 60:
        return f"in {mins} minutes"
    return f"at {_clock(e['start'])}" if days == 0 else f"{'on ' * (days >= 7)}{day} at {_clock(e['start'])}"


def handle_calendar(when: str = "today") -> None:
    if not configured():
        speak("Your calendar isn't connected yet. Paste your calendar's private iCal link "
              "into local secrets, under CALENDAR_ICS_URL.")
        return
    try:
        now = datetime.datetime.now().astimezone()
        if when == "next":
            # Timed events from now on, and all-day ones from tomorrow (today's already started).
            evs = sorted((e for e in events_between(now, now + datetime.timedelta(days=30))
                          if (e["start"].date() > now.date() if e["all_day"]
                              else e["start"] >= now - datetime.timedelta(minutes=5))),
                         key=lambda e: e["start"])
            if not evs:
                speak("Nothing coming up in the next month.")
                return
            e = evs[0]
            when_txt = next_event_when(e, now)
            where = f", in {e['where']}" if e["where"] else ""
            msg = f"Next up: {e['title']}, {when_txt}{where}."
            rows, colors = event_rows(evs[:6], now, show_day=True)
            show_or_say(msg, {"title": "CALENDAR", "subtitle": "NEXT UP", "caption": e["title"],
                              "details": [["WHEN", when_txt.upper()], ["WHERE", e["where"] or "\u2014"],
                                          ["STARTS IN", {"until": e["start"].timestamp()}]],
                              "rows": rows[1:], "row_colors": colors[1:], "cols": _EVENT_COLS_DAY,
                              "rows_title": "AFTER THAT", "text": msg})
        elif when == "week":
            start = now
            evs = events_between(start, start + datetime.timedelta(days=7))
            if not evs:
                speak("Your week is clear.")
                return
            by_day: dict = {}
            for e in evs:
                by_day.setdefault(e["start"].date(), []).append(e)
            parts = [f"{'Today' if d == now.date() else f'{d:%A}'}: {_describe(v)}"
                     for d, v in sorted(by_day.items())[:5]]
            msg = f"{len(evs)} events this week. " + ". ".join(parts) + "."
            rows, colors = event_rows(evs, now, show_day=True)
            show_or_say(msg, {"title": "CALENDAR", "subtitle": "NEXT 7 DAYS", "rows": rows,
                              "row_colors": colors, "cols": _EVENT_COLS_DAY, "text": msg})
        else:
            offset = 1 if when == "tomorrow" else 0
            msg = agenda_sentence(offset, upcoming_only=False)
            evs = _day_events(offset, False)
            if not evs:
                speak(msg)
            else:
                rows, colors = event_rows(evs, now)
                day = datetime.date.today() + datetime.timedelta(days=offset)
                show_or_say(msg, {"title": "CALENDAR", "subtitle": f"{day:%A %d %B}".upper(),
                                  "rows": rows, "row_colors": colors, "cols": _EVENT_COLS,
                                  "text": msg})
        log.info(f"Calendar: {when}")
    except Exception as e:
        log.warning(f"Calendar failed: {type(e).__name__}: {e}")
        speak("I couldn't read your calendar right now.")


# ── Deadlines ("what's due this week") ────────────────────────────────────────
# Brightspace's calendar feed (BRIGHTSPACE_ICS_URL) is all deadlines. Without it,
# events in your normal calendar whose titles look like coursework count.
_DEADLINE_RX = re.compile(r"\b(?:" + "|".join(re.escape(w) for w in DEADLINE_WORDS) + r")\b", re.I)
_ALERTED_FILE = data(".deadline_alerts.json")
# Brightspace titles: "Lab 3 - Due", "Assignment 2 - Availability Ends" → "Lab 3", "Assignment 2"
_TITLE_TAIL = re.compile(r"\s*[-–:]\s*(?:due|availability\s+ends|ends|closes|deadline)\s*$", re.I)


def deadlines_configured() -> bool:
    return bool(BRIGHTSPACE_ICS_URLS or CALENDAR_ICS_URLS)


def deadlines_between(start: datetime.datetime, end: datetime.datetime) -> list:
    evs = []
    if BRIGHTSPACE_ICS_URLS:
        evs += events_between(start, end, BRIGHTSPACE_ICS_URLS)
    if CALENDAR_ICS_URLS:
        evs += [e for e in events_between(start, end, CALENDAR_ICS_URLS)
                if _DEADLINE_RX.search(e["title"])]
    seen, out = set(), []
    for e in sorted(evs, key=lambda x: x["start"]):
        e = dict(e, title=_TITLE_TAIL.sub("", e["title"]).strip() or e["title"])
        if (e["title"], e["start"]) not in seen:
            seen.add((e["title"], e["start"]))
            out.append(e)
    return out


def _due_when(e: dict, now: datetime.datetime) -> str:
    days = (e["start"].date() - now.date()).days
    day = ("today" if days == 0 else "tomorrow" if days == 1 else
           f"{e['start']:%A}" if days < 7 else f"{e['start']:%B} {e['start'].day}")
    return day if e["all_day"] else f"{day} at {_clock(e['start'])}"


def _list_deadlines(evs: list, now: datetime.datetime, limit: int = 5) -> str:
    parts = [f"{e['title']}, {_due_when(e, now)}" for e in evs[:limit]]
    more = f", and {len(evs) - limit} more" if len(evs) > limit else ""
    return "; ".join(parts) + more


def deadlines_sentence(days: int = 3) -> str | None:
    """For the briefing — None when not set up or nothing's due."""
    if not deadlines_configured():
        return None
    now = datetime.datetime.now().astimezone()
    evs = deadlines_between(now, now + datetime.timedelta(days=days))
    if not evs:
        return None
    n = len(evs)
    return f"{n} thing{'s' * (n != 1)} due in the next {days} days: {_list_deadlines(evs, now)}."


def handle_deadlines(when: str = "week") -> None:
    if not deadlines_configured():
        speak("I can't see your deadlines yet. In Brightspace, open Calendar, choose Subscribe, "
              "and paste the link into local secrets under BRIGHTSPACE_ICS_URL.")
        return
    try:
        now = datetime.datetime.now().astimezone()
        if when == "next":
            evs = deadlines_between(now, now + datetime.timedelta(days=60))
            if not evs:
                speak("Nothing due in the next two months.")
                return
            msg = f"Next up: {evs[0]['title']}, due {_due_when(evs[0], now)}."
            rows, colors = deadline_rows(evs[:6], now)
            show_or_say(msg, {"title": "DEADLINES", "subtitle": "NEXT UP", "caption": evs[0]["title"],
                              "details": [["DUE", _due_when(evs[0], now).upper()],
                                          ["TIME LEFT", {"until": evs[0]["start"].timestamp()}]],
                              "rows": rows[1:], "row_colors": colors[1:], "cols": _DUE_COLS,
                              "rows_title": "AFTER THAT", "text": msg})
            return
        if when in ("today", "tomorrow"):
            start, end = _day_bounds(0 if when == "today" else 1)
            start = max(start, now)
            label = when
        elif when == "next_week":
            start = datetime.datetime.combine(
                now.date() + datetime.timedelta(days=7 - now.weekday()), datetime.time()).astimezone()
            end, label = start + datetime.timedelta(days=7), "next week"
        else:
            start, end, label = now, now + datetime.timedelta(days=7), "in the next 7 days"
        evs = deadlines_between(start, end)
        if not evs:
            speak(f"Nothing due {label}.")
        else:
            n = len(evs)
            msg = f"{n} thing{'s' * (n != 1)} due {label}: {_list_deadlines(evs, now)}."
            rows, colors = deadline_rows(evs, now)
            show_or_say(msg, {"title": "DEADLINES", "subtitle": label.upper(), "rows": rows,
                              "row_colors": colors, "cols": _DUE_COLS, "text": msg})
        log.info(f"Deadlines: {when} → {len(evs)}")
    except Exception as e:
        log.warning(f"Deadlines failed: {type(e).__name__}: {e}")
        speak("I couldn't read your deadlines right now.")


def _load_alerted() -> dict:
    try:
        with open(_ALERTED_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def check_deadline_alerts(now: datetime.datetime | None = None) -> list:
    """Heads-up lines for deadlines inside DEADLINE_ALERT_HOURS not yet announced."""
    now = now or datetime.datetime.now().astimezone()
    alerted = _load_alerted()
    # forget alerts for deadlines that have passed
    alerted = {k: v for k, v in alerted.items() if v > now.timestamp() - 86400}
    out = []
    for e in deadlines_between(now, now + datetime.timedelta(hours=DEADLINE_ALERT_HOURS)):
        key = f"{e['title']}|{e['start'].isoformat()}"
        if key in alerted:
            continue
        alerted[key] = e["start"].timestamp()
        out.append(f"Heads up: {e['title']} is due {_due_when(e, now)}.")
    try:
        with open(_ALERTED_FILE, "w", encoding="utf-8") as f:
            json.dump(alerted, f)
    except OSError as e:
        log.warning(f"Couldn't save deadline alerts: {e}")
    return out


def _deadline_loop() -> None:
    time.sleep(90)                       # after "Online." and the startup chatter
    while True:
        try:
            for line in check_deadline_alerts():
                from handlers.phone import push      # lazy
                push("deadline", "Due soon", line.removeprefix("Heads up: "))
                if not state.say_or_hold(line):
                    speak(line)
        except Exception as e:
            log.warning(f"Deadline check failed: {type(e).__name__}: {e}")
        time.sleep(1800)


def start_deadline_watch() -> None:
    if deadlines_configured():
        threading.Thread(target=_deadline_loop, daemon=True, name="deadline-watch").start()
