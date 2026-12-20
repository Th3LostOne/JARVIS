"""Prayer times + athan reminders ("prayer-watch" thread).

Times are calculated locally (standard sun-angle method, as PrayTimes.org /
most mosque timetables do it) — no web API. Only the home location comes from
the web (handlers.info._home_location: HOME_CITY or ipinfo), and it is cached in
.prayer_alerts.json so reminders still work offline.

Config: PRAYER_METHOD (ISNA, MWL, Egypt, Makkah, Karachi, Tehran, Jafari),
PRAYER_ASR ("standard" or "hanafi"), PRAYER_REMIND_BEFORE (minutes, 0 = off),
PRAYER_LOCATION / PRAYER_OFFSETS (local_secrets.py: fixed city, minutes per prayer to
match a mosque's timetable), PRAYER_PAUSE_MUSIC (pause Spotify — only music, never a video — when a prayer begins).
"""
import datetime
import json
import logging
import math
import threading
import time

from tts import speak, show_or_say

log = logging.getLogger("JARVIS")

PRAYERS = ("fajr", "dhuhr", "asr", "maghrib", "isha")
SPOKEN = {"fajr": "Fajr", "sunrise": "Sunrise", "dhuhr": "Dhuhr", "asr": "Asr",
          "maghrib": "Maghrib", "isha": "Isha", "jumuah": "Jumu'ah"}

# fajr / isha: sun angle below the horizon; isha "90m" = minutes after maghrib;
# maghrib: minutes after sunset, or an angle (Shia methods).
METHODS = {
    "ISNA":    {"fajr": 15,   "isha": 15,     "maghrib": "0m"},
    "MWL":     {"fajr": 18,   "isha": 17,     "maghrib": "0m"},
    "EGYPT":   {"fajr": 19.5, "isha": 17.5,   "maghrib": "0m"},
    "MAKKAH":  {"fajr": 18.5, "isha": "90m",  "maghrib": "0m"},
    "KARACHI": {"fajr": 18,   "isha": 18,     "maghrib": "0m"},
    "TEHRAN":  {"fajr": 17.7, "isha": 14,     "maghrib": 4.5},
    "JAFARI":  {"fajr": 16,   "isha": 14,     "maghrib": 4},
}


# ── Astronomy (degree-based trig, after PrayTimes.org v2) ─────────────────────
def _dsin(d): return math.sin(math.radians(d))
def _dcos(d): return math.cos(math.radians(d))
def _dtan(d): return math.tan(math.radians(d))
def _darcsin(x): return math.degrees(math.asin(x))
def _darccos(x): return math.degrees(math.acos(x))
def _darctan2(y, x): return math.degrees(math.atan2(y, x))
def _darccot(x): return math.degrees(math.atan(1 / x))
def _fix(a, b): return a - b * math.floor(a / b)


def _sun(jd: float) -> tuple:
    """(declination, equation of time in hours) for a Julian date."""
    d = jd - 2451545.0
    g = _fix(357.529 + 0.98560028 * d, 360)
    q = _fix(280.459 + 0.98564736 * d, 360)
    lam = _fix(q + 1.915 * _dsin(g) + 0.020 * _dsin(2 * g), 360)
    e = 23.439 - 0.00000036 * d
    ra = _fix(_darctan2(_dcos(e) * _dsin(lam), _dcos(lam)) / 15, 24)
    return _darcsin(_dsin(e) * _dsin(lam)), q / 15 - ra


def _julian(day: datetime.date) -> float:
    y, m = day.year, day.month
    if m <= 2:
        y, m = y - 1, m + 12
    a = y // 100
    return math.floor(365.25 * (y + 4716)) + math.floor(30.6001 * (m + 1)) + day.day + (2 - a + a // 4) - 1524.5


def calc_times(day: datetime.date, lat: float, lon: float, tz_hours: float,
               method: str = "ISNA", asr: str = "standard") -> dict:
    """Local clock times (hours, float) for fajr, sunrise, dhuhr, asr, maghrib, isha."""
    p = METHODS.get(method.upper(), METHODS["ISNA"])
    jd = _julian(day) - lon / (15 * 24)

    def noon(t):
        return _fix(12 - _sun(jd + t)[1], 24)

    def angle_time(angle, t, before_noon=False):
        decl = _sun(jd + t)[0]
        x = (-_dsin(angle) - _dsin(decl) * _dsin(lat)) / (_dcos(decl) * _dcos(lat))
        if not -1 <= x <= 1:
            return float("nan")           # sun never gets that low (high-latitude summer)
        h = _darccos(x) / 15
        return noon(t) + (-h if before_noon else h)

    def asr_time(factor, t):
        decl = _sun(jd + t)[0]
        return angle_time(-_darccot(factor + _dtan(abs(lat - decl))), t)

    rise_set = 0.833
    g = {"fajr": 5, "sunrise": 6, "dhuhr": 12, "asr": 13, "sunset": 18, "maghrib": 18, "isha": 18}
    t = {k: v / 24 for k, v in g.items()}
    out = {
        "fajr": angle_time(p["fajr"], t["fajr"], True),
        "sunrise": angle_time(rise_set, t["sunrise"], True),
        "dhuhr": noon(t["dhuhr"]),
        "asr": asr_time(2 if asr.lower() == "hanafi" else 1, t["asr"]),
        "sunset": angle_time(rise_set, t["sunset"]),
        "maghrib": angle_time(p["maghrib"], t["maghrib"]) if not isinstance(p["maghrib"], str) else None,
        "isha": angle_time(p["isha"], t["isha"]) if not isinstance(p["isha"], str) else None,
    }
    off = tz_hours - lon / 15
    out = {k: (v + off if v is not None else None) for k, v in out.items()}
    if out["maghrib"] is None:
        out["maghrib"] = out["sunset"] + float(p["maghrib"][:-1]) / 60
    if out["isha"] is None:
        out["isha"] = out["maghrib"] + float(p["isha"][:-1]) / 60
    # High latitudes: Fajr/Isha no later/earlier than (angle/60) of the night from sunrise/sunset.
    night = 24 - (out["sunset"] - out["sunrise"])
    for k, base, sign in (("fajr", "sunrise", -1), ("isha", "sunset", 1)):
        ang = p[k] if not isinstance(p[k], str) else None
        if ang is None:
            continue
        limit = ang / 60 * night
        gap = (out[base] - out[k]) * -sign
        if math.isnan(out[k]) or gap > limit:
            out[k] = out[base] + sign * limit
    out.pop("sunset")
    return out


def times_for(day: datetime.date, loc: dict, method: str, asr: str, offsets: dict | None = None) -> dict:
    """{name: aware local datetime} for one day, rounded to the minute. `offsets` (minutes per
    prayer, default PRAYER_OFFSETS) shift the result to match a mosque's own timetable."""
    if offsets is None:
        from config import PRAYER_OFFSETS
        offsets = PRAYER_OFFSETS
    noon = datetime.datetime.combine(day, datetime.time(12)).astimezone()
    tz = noon.utcoffset().total_seconds() / 3600
    hrs = calc_times(day, loc["lat"], loc["lon"], tz, method, asr)
    base = datetime.datetime.combine(day, datetime.time(0)).replace(tzinfo=noon.tzinfo)
    return {k: base + datetime.timedelta(minutes=math.floor(h * 60 + 0.5) + int(offsets.get(k, 0) or 0))
            for k, h in hrs.items()}


# ── State (.prayer_alerts.json in DATA_DIR) ───────────────────────────────────
_STATE_FILE = None
_lock = threading.Lock()


def _state() -> dict:
    global _STATE_FILE
    if _STATE_FILE is None:
        from paths import data
        _STATE_FILE = data(".prayer_alerts.json")
    try:
        with open(_STATE_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {"enabled": True, "said": []}


def _save(st: dict) -> None:
    st["said"] = st.get("said", [])[-30:]
    with open(_STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(st, f)


def _location(st: dict | None = None) -> dict | None:
    """PRAYER_LOCATION if set, else the home location (lazy: handlers.info), falling back
    to the last one saved."""
    from config import PRAYER_LOCATION
    if PRAYER_LOCATION:
        return PRAYER_LOCATION
    with _lock:
        st = st if st is not None else _state()
        loc = None
        try:
            from handlers.info import _home_location        # lazy — handlers don't import each other at load
            loc = _home_location()
        except Exception as e:
            log.warning(f"Prayer location lookup failed: {e}")
        if loc and st.get("loc") != loc:
            st["loc"] = {"name": loc.get("name"), "lat": loc["lat"], "lon": loc["lon"]}
            _save(st)
        return loc or st.get("loc")


def _settings() -> tuple:
    from config import PRAYER_METHOD, PRAYER_ASR
    return PRAYER_METHOD, PRAYER_ASR


def _name(k: str, when: datetime.datetime) -> str:
    return SPOKEN["jumuah"] if k == "dhuhr" and when.weekday() == 4 else SPOKEN[k]


def _clock(dt: datetime.datetime) -> str:
    return dt.strftime("%I:%M %p").lstrip("0")


def due_alerts(times: dict, now: datetime.datetime, said: list, before: int) -> list:
    """[(key, sentence, held)] due now: the prayer has just begun (≤10 min ago), or starts in
    `before` minutes. Each key is announced once. `held` is the after-the-game wording
    (None for a heads-up, which is useless by then)."""
    out = []
    for k in PRAYERS:
        t = times[k]
        name = _name(k, t)
        late = (now - t).total_seconds() / 60
        key = f"{t:%Y-%m-%d}-{k}"
        if 0 <= late < 10 and key not in said:
            msg = f"It's time for {name}." if k != "fajr" else \
                f"It's time for {name}. Sunrise is at {_clock(times['sunrise'])}."
            out.append((key, msg, f"{name} began at {_clock(t)}."))
        elif before and 0 < -late <= before and key + "-pre" not in said and key not in said:
            mins = max(1, round(-late))
            out.append((key + "-pre", f"{name} is in {mins} minute{'s' * (mins != 1)}, at {_clock(t)}.", None))
    return out


def _announce(st: dict, msg: str, held: str | None) -> None:
    """Say one due alert. Mid-game it is still spoken and the music paused (PRAYER_IN_GAMES),
    or held until the game ends."""
    import config
    import state
    from handlers.screentime import _idle_seconds    # lazy
    # a wheel/controller isn't Windows input: mid-game the PC only looks idle
    if not state.game_active and _idle_seconds() > 900:
        log.info(f"Prayer reminder skipped (PC idle): {msg}")
        return
    log.info(f"Prayer reminder: {msg}")
    if state.game_active and not config.PRAYER_IN_GAMES:
        if held:                 # a heads-up is useless after the game
            state.say_or_hold(held)
        return
    # Spotify is paused through its own window: the game keeps focus
    if held and _pauses_music(st) and _pause_music():
        msg += " I've paused your music. Say resume when you're done."
    speak(msg)


def _watch_loop() -> None:
    from config import PRAYER_REMIND_BEFORE
    loc = None
    while True:
        try:
            st = _state()
            if st.get("enabled", True):
                if loc is None:
                    loc = _location(st)
                if loc:
                    method, asr = _settings()
                    now = datetime.datetime.now().astimezone()
                    times = times_for(now.date(), loc, method, asr)
                    for key, msg, held in due_alerts(times, now, st.get("said", []), PRAYER_REMIND_BEFORE):
                        st.setdefault("said", []).append(key)
                        _save(st)
                        _announce(st, msg, held)
        except Exception as e:
            log.warning(f"Prayer reminder check failed: {e}")
        time.sleep(30)


def _pauses_music(st: dict) -> bool:
    from config import PRAYER_PAUSE_MUSIC
    return bool(st.get("pause_music", PRAYER_PAUSE_MUSIC))


def _pause_music() -> bool:
    try:
        from handlers.media import pause_music          # lazy — handlers don't import each other at load
        return pause_music()
    except Exception as e:
        log.warning(f"Couldn't pause music for prayer: {e}")
        return False


def start_prayer_watch() -> None:
    threading.Thread(target=_watch_loop, daemon=True, name="prayer-watch").start()


# ── Voice handlers ────────────────────────────────────────────────────────────
def _today_and_next(loc: dict) -> tuple:
    method, asr = _settings()
    now = datetime.datetime.now().astimezone()
    today = times_for(now.date(), loc, method, asr)
    tomorrow = times_for(now.date() + datetime.timedelta(days=1), loc, method, asr)
    nxt = next(((k, today[k]) for k in PRAYERS if today[k] > now), ("fajr", tomorrow["fajr"]))
    return now, today, tomorrow, nxt


def _card(loc: dict, today: dict, now: datetime.datetime, nxt: tuple, sentence: str) -> dict:
    method, asr = _settings()
    rows, colors = [], []
    for k in ("fajr", "sunrise", "dhuhr", "asr", "maghrib", "isha"):
        t = today[k]
        rows.append([_name(k, t).upper(), _clock(t), "DONE" if t <= now else {"until": t.timestamp()}])
        colors.append("amber" if k == nxt[0] and nxt[1].date() == now.date()
                      else "dim" if t <= now or k == "sunrise" else None)
    return {"title": "PRAYER TIMES", "subtitle": (loc.get("name") or "").upper(),
            "caption": f"Next: {_name(*nxt)} at {_clock(nxt[1])}",
            "body": f"{method.upper()} · Asr {asr.lower()}",
            "rows": rows, "row_colors": colors, "cols": [[0, "w"], [0.45, "w"], [1.0, "e"]],
            "rows_title": f"{now:%A %d %B}".upper(), "text": sentence}


def _until(dt: datetime.datetime, now: datetime.datetime) -> str:
    mins = max(1, round((dt - now).total_seconds() / 60))
    h, m = divmod(mins, 60)
    parts = ([f"{h} hour{'s' * (h != 1)}"] if h else []) + ([f"{m} minute{'s' * (m != 1)}"] if m else [])
    return " and ".join(parts)


# When each prayer's time runs out: the next prayer (Fajr ends at sunrise, Isha at the next Fajr).
_ENDS = {"fajr": "sunrise", "dhuhr": "asr", "asr": "maghrib", "maghrib": "isha", "isha": "fajr"}


def prayer_sentence(which: str, today: dict, tomorrow: dict, now: datetime.datetime) -> str:
    """'Asr is at 2:05 PM, in 1 hour…' before it; how long is left while it's on;
    tomorrow's time + countdown once it has passed."""
    t = today[which]
    name = _name(which, t)
    if which == "isha" and now < today["fajr"]:          # after midnight: last night's Isha still runs
        return (f"Isha's time is still on. You have {_until(today['fajr'], now)} left, "
                f"until Fajr at {_clock(today['fajr'])}.")
    if t > now:
        return f"{name} is at {_clock(t)}, in {_until(t, now)}."
    end_key = _ENDS[which]
    end = tomorrow[end_key] if which == "isha" else today[end_key]
    if now < end:
        end_name = "sunrise" if end_key == "sunrise" else _name(end_key, end)
        return (f"{name} started at {_clock(t)}. You have {_until(end, now)} left, "
                f"until {end_name} at {_clock(end)}.")
    t2 = tomorrow[which]
    return f"{name} was at {_clock(t)} today. Tomorrow it's at {_clock(t2)}, in {_until(t2, now)}."


def handle_prayer_times(which: str | None = None, next_day: bool = False) -> None:
    """which: None (the whole day), "next", or one prayer ("asr", "jumuah"…).
    next_day: the user said "tomorrow"."""
    loc = _location()
    if not loc:
        speak("I couldn't work out where you are, so I can't calculate prayer times.")
        return
    try:
        now, today, tomorrow, nxt = _today_and_next(loc)
    except Exception as e:
        log.error(f"Prayer time calculation failed: {e}")
        speak("I couldn't calculate the prayer times.")
        return
    if which == "jumuah":
        days = (4 - now.weekday()) % 7
        day = now.date() + datetime.timedelta(days=days)
        t = times_for(day, loc, *_settings())["dhuhr"]
        if days == 0 and t <= now:
            t = times_for(day + datetime.timedelta(days=7), loc, *_settings())["dhuhr"]
            days = 7
        when = "today" if days == 0 else "tomorrow" if days == 1 else f"on {t:%A %d %B}".replace(" 0", " ")
        speak(f"Jumu'ah is {when} at {_clock(t)}.")
        return
    if which == "next":
        k, t = nxt
        day = "" if t.date() == now.date() else " tomorrow"
        speak(f"The next prayer is {_name(k, t)}{day} at {_clock(t)}, in {_until(t, now)}.")
        return
    if which in today:
        if next_day:
            t = tomorrow[which]
            speak(f"Tomorrow {_name(which, t)} is at {_clock(t)}.")
        else:
            speak(prayer_sentence(which, today, tomorrow, now))
        return
    if next_day:
        listed = ", ".join(f"{_name(p, tomorrow[p])} {_clock(tomorrow[p])}" for p in PRAYERS)
        speak(f"Tomorrow's prayer times: {listed}.")
        return
    k, t = nxt
    listed = ", ".join(f"{_name(p, today[p])} {_clock(today[p])}" for p in PRAYERS)
    sentence = (f"Today's prayer times: {listed}. Next is {_name(k, t)}"
                f"{'' if t.date() == now.date() else ' tomorrow'} at {_clock(t)}.")
    show_or_say(sentence, _card(loc, today, now, nxt, sentence))


def handle_prayer_alerts(action: str) -> None:
    from config import PRAYER_REMIND_BEFORE
    st = _state()
    if action in ("music_on", "music_off"):
        st["pause_music"] = action == "music_on"
        _save(st)
        speak("Done. When it's time to pray I'll pause your music. Videos keep playing." if action == "music_on"
              else "Done. I won't pause your music at prayer time.")
        return
    if action in ("on", "off"):
        st["enabled"] = action == "on"
        _save(st)
        if action == "off":
            speak("Prayer reminders off.")
            return
        extra = f", plus a heads-up {PRAYER_REMIND_BEFORE} minutes before" if PRAYER_REMIND_BEFORE else ""
        speak(f"Prayer reminders on. I'll tell you when it's time for each prayer{extra}.")
        return
    if not st.get("enabled", True):
        speak("Prayer reminders are off. Say turn on prayer reminders.")
        return
    loc = _location(st)
    if not loc:
        speak("Prayer reminders are on, but I can't work out your location yet.")
        return
    now, _, _, (k, t) = _today_and_next(loc)
    music = " I'll pause your music when it starts." if _pauses_music(st) else ""
    speak(f"Prayer reminders are on. Next is {_name(k, t)} at {_clock(t)}.{music}")
