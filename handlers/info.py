"""Live-info handlers backed by free, keyless web APIs.

Weather (Open-Meteo), currency (Frankfurter/ECB), crypto (CoinGecko),
stocks (Yahoo Finance, unofficial), F1 data (Jolpica), translation (MyMemory),
plus a morning briefing that combines them.
"""
import datetime
import html
import logging
import re
import threading
from concurrent.futures import ThreadPoolExecutor

import requests

from config import (
    HOME_CITY, HOME_REGION, HOME_CURRENCY, SPORTS_TEAMS, SPORTS_ALIASES, SPORTS_LEAGUES, TEMP_UNIT, INFO_UA, NOTES_FILE, TRANSLATE_LANGS,
)
from tts import speak, show_or_say

log = logging.getLogger("JARVIS")

_TIMEOUT = 6

# ── Spoken-number helpers ─────────────────────────────────────────────────────
def _deg(v: float) -> str:
    n = round(v)
    return f"minus {abs(n)}" if n < 0 else str(n)


def _money(v: float) -> str:
    if v >= 100:
        return f"{v:,.0f}"
    if v >= 1:
        return f"{v:,.2f}"
    return f"{v:.4f}".rstrip("0")


def _pct_change(now: float, prev: float) -> str:
    if not prev:
        return ""
    pct = (now - prev) / prev * 100
    if abs(pct) < 0.05:
        return "flat today"
    return f"{'up' if pct > 0 else 'down'} {abs(pct):.1f} percent today"


_CURRENCY_SPOKEN = {
    "CAD": "Canadian dollars", "USD": "US dollars", "EUR": "euros", "GBP": "pounds",
    "JPY": "yen", "CNY": "yuan", "INR": "rupees", "AUD": "Australian dollars",
    "CHF": "Swiss francs", "MXN": "pesos", "KRW": "won", "BRL": "reais",
    "SEK": "kronor", "TRY": "lira", "PLN": "zloty", "ZAR": "rand",
    "NZD": "New Zealand dollars", "HKD": "Hong Kong dollars", "SGD": "Singapore dollars",
}


# ── Location ──────────────────────────────────────────────────────────────────
_loc_cache: dict = {}
_loc_lock = threading.Lock()


def _geocode(name: str) -> dict | None:
    r = requests.get("https://geocoding-api.open-meteo.com/v1/search",
                     params={"name": name, "count": 1}, timeout=_TIMEOUT)
    hits = r.json().get("results") or []
    if not hits:
        return None
    h = hits[0]
    return {"name": h["name"], "lat": h["latitude"], "lon": h["longitude"]}


def _home_location() -> dict | None:
    """HOME_CITY if set, else IP geolocation. Cached for the session."""
    with _loc_lock:
        if _loc_cache:
            return dict(_loc_cache)
        loc = None
        try:
            if HOME_CITY:
                loc = _geocode(HOME_CITY)
            else:
                d = requests.get("https://ipinfo.io/json", timeout=_TIMEOUT).json()
                lat, lon = d["loc"].split(",")
                loc = {"name": d.get("city") or "your area",
                       "lat": float(lat), "lon": float(lon)}
        except Exception as e:
            log.warning(f"Location lookup failed: {e}")
        if loc:
            _loc_cache.update(loc)
        return loc


def _resolve_place(location: str | None) -> dict | None:
    if location:
        try:
            return _geocode(location)
        except Exception as e:
            log.warning(f"Geocode failed for {location!r}: {e}")
            return None
    return _home_location()


def _spoken_time(iso: str) -> str:
    return datetime.datetime.fromisoformat(iso).strftime("%I:%M %p").lstrip("0")


# ── Public holidays (Nager.Date — free, no key) ───────────────────────────────
_REGION_CODES = {   # ipinfo gives region names; Nager uses ISO 3166-2 codes
    "CA": {"Alberta": "AB", "British Columbia": "BC", "Manitoba": "MB", "New Brunswick": "NB",
           "Newfoundland and Labrador": "NL", "Nova Scotia": "NS", "Ontario": "ON",
           "Prince Edward Island": "PE", "Quebec": "QC", "Saskatchewan": "SK",
           "Northwest Territories": "NT", "Nunavut": "NU", "Yukon": "YT"},
}
_US_STATES = (
    "Alabama Alaska Arizona Arkansas California Colorado Connecticut Delaware Florida "
    "Georgia Hawaii Idaho Illinois Indiana Iowa Kansas Kentucky Louisiana Maine Maryland "
    "Massachusetts Michigan Minnesota Mississippi Missouri Montana Nebraska Nevada "
    "New_Hampshire New_Jersey New_Mexico New_York North_Carolina North_Dakota Ohio Oklahoma "
    "Oregon Pennsylvania Rhode_Island South_Carolina South_Dakota Tennessee Texas Utah "
    "Vermont Virginia Washington West_Virginia Wisconsin Wyoming")
_REGION_CODES["US"] = {
    name.replace("_", " "): code for name, code in zip(_US_STATES.split(), (
        "AL AK AZ AR CA CO CT DE FL GA HI ID IL IN IA KS KY LA ME MD MA MI MN MS MO MT NE NV "
        "NH NJ NM NY NC ND OH OK OR PA RI SC SD TN TX UT VT VA WA WV WI WY").split())}
# Popular dates that aren't public holidays, so "how many days until halloween" works.
_OBSERVANCES = {
    "halloween": (10, 31), "valentine's": (2, 14), "valentines": (2, 14),
    "christmas eve": (12, 24), "new year's eve": (12, 31), "new years eve": (12, 31),
    "st patrick's": (3, 17), "saint patrick's": (3, 17), "st patricks": (3, 17),
    "april fools": (4, 1), "april fool's": (4, 1), "boxing": (12, 26),
}


def _nth_weekday(year: int, month: int, weekday: int, n: int) -> datetime.date:
    d = datetime.date(year, month, 1)
    d += datetime.timedelta(days=(weekday - d.weekday()) % 7)
    return d + datetime.timedelta(weeks=n - 1)


_FLOATING = {   # not public holidays, so Nager doesn't list them
    "mother's day": lambda y: _nth_weekday(y, 5, 6, 2), "mothers day": lambda y: _nth_weekday(y, 5, 6, 2),
    "father's day": lambda y: _nth_weekday(y, 6, 6, 3), "fathers day": lambda y: _nth_weekday(y, 6, 6, 3),
    "black friday": lambda y: _nth_weekday(y, 11, 3, 4) + datetime.timedelta(days=1),
    "super bowl": lambda y: _nth_weekday(y, 2, 6, 2),
}
_hol_cache: dict = {}
_region_cache: dict = {}


def _home_region() -> tuple:
    """(country code, ISO region code or None), e.g. ("CA", "CA-ON")."""
    if HOME_REGION:
        return HOME_REGION.split("-")[0].upper(), HOME_REGION.upper()
    if not _region_cache:
        try:
            d = requests.get("https://ipinfo.io/json", timeout=_TIMEOUT).json()
            cc = d.get("country", "")
            sub = _REGION_CODES.get(cc, {}).get(d.get("region", ""))
            _region_cache.update(cc=cc, region=f"{cc}-{sub}" if sub else None)
        except Exception as e:
            log.warning(f"Region lookup failed: {e}")
            return "", None
    return _region_cache["cc"], _region_cache["region"]


def _holidays(cc: str, year: int) -> list:
    key = (cc, year)
    if key not in _hol_cache:
        r = requests.get(f"https://date.nager.at/api/v3/PublicHolidays/{year}/{cc}",
                         timeout=_TIMEOUT)
        r.raise_for_status()
        _hol_cache[key] = r.json() if r.content else []
    return _hol_cache[key]


def _applies(h: dict, region: str | None) -> bool:
    return h.get("global") or (region is not None and region in (h.get("counties") or []))


def _ordinal(n: int) -> str:
    return f"{n}{'th' if 11 <= n % 100 <= 13 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')}"


def _spoken_date(d: datetime.date) -> str:
    return f"{d:%A}, {d:%B} {_ordinal(d.day)}"


def _away(days: int) -> str:
    return "today" if days == 0 else "tomorrow" if days == 1 else f"in {days} days"


def _norm_hol(s: str) -> str:
    s = s.lower().replace("’", "'").replace(".", "")
    s = re.sub(r"\b(day|the)\b", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _easter(year: int) -> datetime.date:
    """Western Easter Sunday (anonymous Gregorian algorithm)."""
    a, b, c = year % 19, year // 100, year % 100
    d, e = divmod(b, 4)
    g = (8 * b + 13) // 25
    h = (19 * a + b - d - g + 15) % 30
    i, k = divmod(c, 4)
    l = (32 + 2 * e + 2 * i - h - k) % 7  # noqa: E741
    m = (a + 11 * h + 22 * l) // 451
    month, day = divmod(h + l - 7 * m + 114, 31)
    return datetime.date(year, month, day + 1)


def handle_holiday(kind: str = "next", name: str | None = None) -> None:
    today = datetime.date.today()
    if kind == "until" and name and _norm_hol(name) in ("easter", "easter sunday"):
        date = _easter(today.year)
        if date < today:
            date = _easter(today.year + 1)
        days = (date - today).days
        speak(f"Easter is {_away(days)}, on {_spoken_date(date)}." if days > 1
              else f"Easter is {_away(days)}!")
        return
    if kind == "until" and name:
        q = _norm_hol(name)
        for key, fn in _FLOATING.items():
            if q == _norm_hol(key) or q.startswith(_norm_hol(key)):
                date = fn(today.year)
                if date < today:
                    date = fn(today.year + 1)
                days = (date - today).days
                label = name.strip().title().replace("'S", "'s")
                speak(f"{label} is {_away(days)}, on {_spoken_date(date)}." if days > 1
                      else f"{label} is {_away(days)}!")
                return
        for obs, (m, d) in _OBSERVANCES.items():
            if _norm_hol(obs) == q:
                date = datetime.date(today.year, m, d)
                if date < today:
                    date = date.replace(year=today.year + 1)
                days = (date - today).days
                speak(f"{name.title()} is {_away(days)}, on {_spoken_date(date)}."
                      if days > 1 else f"{name.title()} is {_away(days)}!")
                return
    cc, region = _home_region()
    if not cc:
        speak("I couldn't work out which country you're in.")
        return
    try:
        hols = _holidays(cc, today.year) + _holidays(cc, today.year + 1)
    except Exception as e:
        log.warning(f"Holiday lookup failed: {e}")
        speak("I couldn't reach the holiday calendar right now.")
        return
    if not hols:
        speak("I don't have a holiday calendar for your country.")
        return
    dated = [(datetime.date.fromisoformat(h["date"]), h) for h in hols]
    upcoming = [(d, h) for d, h in dated if d >= today]

    if kind in ("today", "tomorrow"):
        day = today + datetime.timedelta(days=kind == "tomorrow")
        hits = [h for d, h in dated if d == day and _applies(h, region)]
        if hits:
            speak(f"Yes, {kind} is {hits[0]['name']}.")
        else:
            nxt = next(((d, h) for d, h in upcoming if d > day and _applies(h, region)), None)
            speak(f"No, {kind} isn't a holiday." +
                  (f" The next one is {nxt[1]['name']}, {_away((nxt[0] - today).days)}."
                   if nxt else ""))
        return

    if kind == "until" and name:
        q = _norm_hol(name)
        match = next(((d, h) for d, h in upcoming
                      if q and (q in _norm_hol(h["name"]) or q in _norm_hol(h["localName"])
                                or _norm_hol(h["name"]) in q)), None)
        if not match:
            speak(f"I don't have a date for {name}.")
            return
        d, h = match
        days = (d - today).days
        speak(f"{h['name']} is {_away(days)}, on {_spoken_date(d)}." if days > 1
              else f"{h['name']} is {_away(days)}!")
        return

    mine = [(d, h) for d, h in upcoming if _applies(h, region)]
    if not mine:
        speak("I couldn't find any upcoming holidays.")
        return
    d, h = mine[0]
    days = (d - today).days
    msg = (f"Today is {h['name']}!" if days == 0 else
           f"The next holiday is {h['name']}, {_spoken_date(d)}. That's {_away(days)}.")
    if days and d.weekday() in (0, 4):
        msg += " Long weekend."
    if len(mine) > 1 and days < 14:
        d2, h2 = mine[1]
        msg += f" After that, {h2['name']} {_away((d2 - today).days)}."
    speak(msg)


# ── Sunrise / sunset ──────────────────────────────────────────────────────────
def handle_sun(which: str = "sunset", location: str | None = None,
               tomorrow: bool = False) -> None:
    loc = _resolve_place(location)
    if not loc:
        speak(f"I couldn't find {location}." if location else "I couldn't work out where you are.")
        return
    try:
        r = requests.get("https://api.open-meteo.com/v1/forecast", timeout=_TIMEOUT, params={
            "latitude": loc["lat"], "longitude": loc["lon"], "timezone": "auto",
            "daily": "sunrise,sunset,daylight_duration", "current": "is_day",
            "forecast_days": 2})
        r.raise_for_status()
        d = r.json()
        daily = d["daily"]
        # Open-Meteo times are already local to the place asked about.
        now_local = datetime.datetime.fromisoformat(d["current"]["time"])
        i = 1 if tomorrow else 0
        if not tomorrow and datetime.datetime.fromisoformat(daily[which][0]) < now_local:
            i = 1                                   # today's already happened → next one
        when = "tomorrow" if i else "today"
        at = _spoken_time(daily[which][i])
        verb = {"sunrise": "Sunrise", "sunset": "Sunset"}[which]
        past = (not tomorrow and i == 1)
        msg = f"{verb} {'in ' + loc['name'] + ' ' if location else ''}is at {at} {when}."
        if past:
            msg = (f"Today's {which} has passed. {verb} "
                   f"{'in ' + loc['name'] + ' ' if location else ''}is at {at} tomorrow.")
        hrs = daily["daylight_duration"][i] / 3600
        msg += f" {int(hrs)} hours {round((hrs % 1) * 60)} minutes of daylight."
        speak(msg)
    except Exception as e:
        log.warning(f"Sun times failed: {e}")
        speak("I couldn't get sunrise and sunset times right now.")


# ── Air quality ───────────────────────────────────────────────────────────────
_AQI_BANDS = [(50, "good"), (100, "moderate"), (150, "unhealthy for sensitive groups"),
              (200, "unhealthy"), (300, "very unhealthy"), (10_000, "hazardous")]


def handle_air_quality(location: str | None = None) -> None:
    loc = _resolve_place(location)
    if not loc:
        speak(f"I couldn't find {location}." if location else "I couldn't work out where you are.")
        return
    try:
        r = requests.get("https://air-quality-api.open-meteo.com/v1/air-quality",
                         timeout=_TIMEOUT, params={
                             "latitude": loc["lat"], "longitude": loc["lon"],
                             "current": "us_aqi,pm2_5", "timezone": "auto"})
        r.raise_for_status()
        cur = r.json()["current"]
        aqi = cur.get("us_aqi")
        if aqi is None:
            speak("There's no air quality reading for there right now.")
            return
        aqi = round(aqi)
        band = next(b for limit, b in _AQI_BANDS if aqi <= limit)
        msg = f"Air quality in {loc['name']} is {band}, index {aqi}."
        if aqi > 100:
            msg += " Maybe keep the windows shut."
        elif aqi > 50:
            msg += " Fine for most people."
        speak(msg)
    except Exception as e:
        log.warning(f"Air quality failed: {e}")
        speak("I couldn't get the air quality right now.")


# ── Weather ───────────────────────────────────────────────────────────────────
_WMO = {
    0: "clear", 1: "mostly clear", 2: "partly cloudy", 3: "overcast",
    45: "foggy", 48: "freezing fog",
    51: "light drizzle", 53: "drizzle", 55: "heavy drizzle",
    56: "freezing drizzle", 57: "freezing drizzle",
    61: "light rain", 63: "rain", 65: "heavy rain",
    66: "freezing rain", 67: "heavy freezing rain",
    71: "light snow", 73: "snow", 75: "heavy snow", 77: "snow grains",
    80: "rain showers", 81: "rain showers", 82: "violent rain showers",
    85: "snow showers", 86: "heavy snow showers",
    95: "thunderstorms", 96: "thunderstorms with hail", 99: "thunderstorms with hail",
}


def _fetch_weather(loc: dict) -> dict:
    params = {
        "latitude": loc["lat"], "longitude": loc["lon"], "timezone": "auto",
        "current": "temperature_2m,apparent_temperature,weather_code,wind_speed_10m",
        "daily": ("weather_code,temperature_2m_max,temperature_2m_min,"
                  "precipitation_probability_max"),
        "forecast_days": 7,
    }
    if TEMP_UNIT == "fahrenheit":
        params.update(temperature_unit="fahrenheit", wind_speed_unit="mph")
    r = requests.get("https://api.open-meteo.com/v1/forecast", params=params,
                     timeout=_TIMEOUT)
    r.raise_for_status()
    return r.json()


def _weather_sentence(data: dict, place: str, when: str) -> str:
    cur, day = data["current"], data["daily"]

    def _rain(i):
        p = (day.get("precipitation_probability_max") or [None] * 7)[i]
        return f", {p} percent chance of precipitation" if p is not None and p >= 20 else ""

    if when == "tomorrow":
        return (f"Tomorrow in {place}: {_WMO.get(day['weather_code'][1], 'mixed')}, "
                f"high of {_deg(day['temperature_2m_max'][1])}, "
                f"low of {_deg(day['temperature_2m_min'][1])}{_rain(1)}.")
    if when == "week":
        highs, lows = day["temperature_2m_max"], day["temperature_2m_min"]
        probs = day.get("precipitation_probability_max") or [0] * len(highs)
        wettest = max(range(len(probs)), key=lambda i: probs[i] or 0)
        wet_day = datetime.date.fromisoformat(day["time"][wettest]).strftime("%A")
        msg = (f"This week in {place}: highs from {_deg(min(highs))} to {_deg(max(highs))}, "
               f"lows down to {_deg(min(lows))}.")
        if (probs[wettest] or 0) >= 40:
            msg += f" {wet_day} looks wettest at {probs[wettest]} percent."
        return msg

    temp, feels = cur["temperature_2m"], cur["apparent_temperature"]
    unit = "degree" if round(temp) in (1, -1) else "degrees"
    msg = f"{_deg(temp)} {unit} and {_WMO.get(cur['weather_code'], 'mixed')} in {place}"
    if abs(feels - temp) >= 3:
        msg += f", feels like {_deg(feels)}"
    msg += (f". High of {_deg(day['temperature_2m_max'][0])}, "
            f"low of {_deg(day['temperature_2m_min'][0])}{_rain(0)}.")
    return msg


_RAIN_CODES = set(range(51, 68)) | {80, 81, 82, 95, 96, 99}
_SNOW_CODES = set(range(71, 78)) | {85, 86}


def _rain_sentence(loc: dict) -> str:
    """Nowcast: 15-minute precipitation for 3 hours, hourly chance for 12."""
    r = requests.get("https://api.open-meteo.com/v1/forecast", timeout=_TIMEOUT, params={
        "latitude": loc["lat"], "longitude": loc["lon"], "timezone": "auto",
        "current": "precipitation,weather_code",
        "minutely_15": "precipitation,snowfall", "forecast_minutely_15": 12,
        "hourly": "precipitation_probability", "forecast_hours": 12})
    r.raise_for_status()
    d = r.json()
    place = loc["name"]
    clock = lambda iso: datetime.datetime.fromisoformat(iso).strftime("%I:%M %p").lstrip("0").replace(":00 ", " ")
    m = d["minutely_15"]
    slots = list(zip(m["time"], m["precipitation"], m.get("snowfall") or [0] * len(m["time"])))
    code = d["current"].get("weather_code", 0)
    snowy = code in _SNOW_CODES or any((s or 0) > 0 for _, _, s in slots)
    word = "snow" if snowy else "rain"
    now_wet = (d["current"].get("precipitation") or 0) > 0 or code in _RAIN_CODES | _SNOW_CODES
    if now_wet:
        dry = next((t for t, p, _ in slots if (p or 0) < 0.05), None)
        if dry:
            return f"It's {word}ing in {place} right now. It should ease off around {clock(dry)}."
        return f"It's {word}ing in {place} right now, and it looks set to continue for the next few hours."
    start = next((t for t, p, _ in slots if (p or 0) >= 0.1), None)
    if start:
        return f"Dry for now in {place}, but {word} is likely starting around {clock(start)}."
    h = d["hourly"]
    probs = [(t, p or 0) for t, p in zip(h["time"], h["precipitation_probability"])]
    t_max, p_max = max(probs, key=lambda x: x[1]) if probs else (None, 0)
    if p_max >= 50:
        return f"No {word} in the next few hours in {place}, but a {p_max} percent chance around {clock(t_max)}."
    if p_max >= 20:
        return f"Probably dry in {place}. Only a {p_max} percent chance of {word} in the next 12 hours."
    return f"No {word} expected in {place} for the next 12 hours. You can leave the umbrella."


def get_weather_sentence(location: str | None = None, when: str = "now") -> str | None:
    loc = _geocode(location) if location else _home_location()
    if not loc:
        return None
    if when == "rain":
        return _rain_sentence(loc)
    return _weather_sentence(_fetch_weather(loc), loc["name"], when)


# ── Weather card (Command Center) ─────────────────────────────────────────────
def _t(v) -> str:
    """Temperature for the screen: real minus sign, degree symbol."""
    n = round(v)
    return f"\u2212{abs(n)}\u00b0" if n < 0 else f"{n}\u00b0"


def _weather_card(data: dict, place: str, when: str, sentence: str) -> dict:
    cur, day = data["current"], data["daily"]
    probs = day.get("precipitation_probability_max") or [None] * len(day["time"])
    wind_unit = "mph" if TEMP_UNIT == "fahrenheit" else "km/h"
    rows = []
    for i, iso in enumerate(day["time"]):
        d = datetime.date.fromisoformat(iso)
        name = "TODAY" if i == 0 else "TMRW" if i == 1 else d.strftime("%a").upper()
        p = probs[i]
        rows.append([name, _WMO.get(day["weather_code"][i], "mixed").capitalize(),
                     _t(day["temperature_2m_max"][i]), _t(day["temperature_2m_min"][i]),
                     f"{p}%" if p is not None else "\u2014"])
    card = {"title": "WEATHER", "subtitle": place.upper(), "rows": rows,
            "rows_title": f"{len(rows)}-DAY", "text": sentence}
    i = 1 if when == "tomorrow" else 0
    if when == "tomorrow":
        card.update(big=_t(day["temperature_2m_max"][1]),
                    caption=f"Tomorrow \u00b7 {_WMO.get(day['weather_code'][1], 'mixed').capitalize()}")
    else:
        card.update(big=_t(cur["temperature_2m"]),
                    caption=_WMO.get(cur["weather_code"], "mixed").capitalize())
    details = []
    if when != "tomorrow":
        details.append(["FEELS", _t(cur["apparent_temperature"])])
    details += [["HIGH", _t(day["temperature_2m_max"][i])], ["LOW", _t(day["temperature_2m_min"][i])]]
    if probs[i] is not None:
        details.append(["RAIN", f"{probs[i]}%"])
    if when != "tomorrow" and cur.get("wind_speed_10m") is not None:
        details.append(["WIND", f"{round(cur['wind_speed_10m'])} {wind_unit}"])
    card["details"] = details
    return card


def handle_weather(location: str | None = None, when: str = "now") -> None:
    """Shown on the Command Center when it's open (or quiet mode); spoken otherwise."""
    try:
        loc = _geocode(location) if location else _home_location()
        if not loc:
            speak(f"I couldn't find {location}." if location else "I couldn't work out where you are.")
            return
        if when == "rain":
            msg = _rain_sentence(loc)
            card = {"title": "RAIN", "subtitle": loc["name"].upper(), "caption": msg, "text": msg}
        else:
            data = _fetch_weather(loc)
            msg = _weather_sentence(data, loc["name"], when)
            card = _weather_card(data, loc["name"], when, msg)
        log.info(f"Weather: {msg}")
        show_or_say(msg, card)
    except Exception as e:
        log.error(f"Weather error: {e}")
        speak("Weather service is down. Opening the forecast instead.")
        handle_weather_web()


def handle_weather_web() -> None:
    from handlers.apps import open_in_brave
    open_in_brave("https://wttr.in/?lang=en")
    log.info("Opened weather page.")


# ── Currency ──────────────────────────────────────────────────────────────────
def handle_currency(amount: float, src: str, dst: str) -> None:
    try:
        if src == dst:
            speak("Same currency.")
            return
        r = requests.get("https://api.frankfurter.dev/v1/latest",
                         params={"amount": amount, "from": src, "to": dst}, timeout=_TIMEOUT)
        r.raise_for_status()
        result = r.json()["rates"][dst]
        amt = f"{amount:g}"
        msg = (f"{amt} {_CURRENCY_SPOKEN.get(src, src)} is "
               f"{_money(result)} {_CURRENCY_SPOKEN.get(dst, dst)}.")
        rate = result / amount if amount else 0
        show_or_say(msg, {"title": "CURRENCY", "subtitle": f"{src} \u2192 {dst}",
                          "big": f"{result:,.2f}", "caption": dst,
                          "details": [["AMOUNT", f"{amount:,.2f} {src}"],
                                      ["RATE", f"1 {src} = {rate:,.4f} {dst}"],
                                      ["SOURCE", "ECB"]],
                          "text": msg})
        log.info(f"Currency: {amount} {src} → {result} {dst}")
    except Exception as e:
        log.error(f"Currency error: {e}")
        speak("Exchange rates are unavailable right now.")


# ── Price cards (crypto / stocks) ─────────────────────────────────────────────
def _price_card(title: str, name: str, price: float, currency: str, change: float | None,
                period: str, text: str, extra: list | None = None) -> dict:
    big = f"{price:,.2f}" if price < 100_000 else f"{price:,.0f}"
    card = {"title": title, "subtitle": name, "big": big, "caption": currency, "text": text}
    details = []
    if change is not None:
        arrow = "\u25b2" if change >= 0 else "\u25bc"
        details.append([f"CHANGE {period}", f"{arrow} {abs(change):.2f}%"])
    card["details"] = details + (extra or [])
    if change is not None:
        card["caption"] = f"{currency}   {'up' if change >= 0 else 'down'} {abs(change):.1f}%"
    return card


# ── Crypto ────────────────────────────────────────────────────────────────────
def handle_crypto(coin_id: str, spoken: str) -> None:
    try:
        vs = HOME_CURRENCY.lower()
        r = requests.get("https://api.coingecko.com/api/v3/simple/price",
                         params={"ids": coin_id, "vs_currencies": vs,
                                 "include_24hr_change": "true"},
                         timeout=_TIMEOUT, headers=INFO_UA)
        r.raise_for_status()
        d = r.json()[coin_id]
        price, change = d[vs], d.get(f"{vs}_24h_change")
        msg = f"{spoken.title()} is at {_money(price)} {_CURRENCY_SPOKEN.get(HOME_CURRENCY, HOME_CURRENCY)}"
        if change is not None:
            msg += f", {'up' if change >= 0 else 'down'} {abs(change):.1f} percent in 24 hours"
        show_or_say(msg + ".", _price_card("CRYPTO", spoken.upper(), price, HOME_CURRENCY,
                                           change, "24H", msg + "."))
        log.info(f"Crypto: {coin_id} {price} {vs} ({change})")
    except Exception as e:
        log.error(f"Crypto error: {e}")
        speak("Crypto prices are unavailable right now.")


# ── Stocks ────────────────────────────────────────────────────────────────────
def _lookup_symbol(query: str) -> tuple | None:
    r = requests.get("https://query2.finance.yahoo.com/v1/finance/search",
                     params={"q": query, "quotesCount": 1, "newsCount": 0},
                     timeout=_TIMEOUT, headers=INFO_UA)
    quotes = r.json().get("quotes") or []
    if not quotes:
        return None
    q = quotes[0]
    return q["symbol"], q.get("shortname") or q.get("longname") or q["symbol"]


def handle_stock(query: str, symbol: str | None = None) -> None:
    try:
        name = None
        if not symbol:
            found = _lookup_symbol(query)
            if not found:
                speak(f"I couldn't find a stock called {query}.")
                return
            symbol, name = found
        r = requests.get(f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}",
                         params={"range": "1d", "interval": "1d"},
                         timeout=_TIMEOUT, headers=INFO_UA)
        r.raise_for_status()
        meta = r.json()["chart"]["result"][0]["meta"]
        price = meta["regularMarketPrice"]
        prev = meta.get("chartPreviousClose") or meta.get("previousClose")
        name = meta.get("shortName") or name or symbol
        cur = meta.get("currency", "")
        unit = "points" if symbol.startswith("^") else _CURRENCY_SPOKEN.get(cur, cur)
        change = _pct_change(price, prev)
        msg = f"{name} is at {_money(price)} {unit}" + (f", {change}." if change else ".")
        pct = (price - prev) / prev * 100 if prev else None
        extra = [["PREV CLOSE", f"{prev:,.2f}"]] if prev else []
        if meta.get("regularMarketDayHigh") and meta.get("regularMarketDayLow"):
            extra.append(["DAY RANGE", f"{meta['regularMarketDayLow']:,.2f} \u2013 {meta['regularMarketDayHigh']:,.2f}"])
        show_or_say(msg, _price_card("MARKETS", f"{name} \u00b7 {symbol}".upper()[:40], price,
                                     "PTS" if symbol.startswith("^") else cur, pct, "TODAY", msg, extra))
        log.info(f"Stock: {symbol} {price} {cur} prev {prev}")
    except Exception as e:
        log.error(f"Stock error: {e}")
        speak("Stock prices are unavailable right now.")


# ── Formula 1 (Jolpica / Ergast) ──────────────────────────────────────────────
_F1 = "https://api.jolpi.ca/ergast/f1"


def _f1_get(path: str) -> dict:
    # Jolpica 403s browser-like UAs that aren't real browsers — send a plain one.
    r = requests.get(f"{_F1}/{path}", timeout=_TIMEOUT, headers={"User-Agent": "JARVIS/2.0"})
    r.raise_for_status()
    return r.json()["MRData"]


def _race_start_local(race: dict) -> datetime.datetime:
    t = (race.get("time") or "12:00:00Z").replace("Z", "+00:00")
    return datetime.datetime.fromisoformat(f"{race['date']}T{t}").astimezone()


def _f1_next_race() -> tuple:
    table = _f1_get("current/next.json")["RaceTable"]
    races = table.get("Races") or []
    return (races[0] if races else None), table.get("season")


def get_f1_next_sentence(within_days: int | None = None, race: dict | None = None) -> str | None:
    season = None
    if race is None:
        race, season = _f1_next_race()
    if not race:
        return None if within_days else f"The {season} calendar isn't out yet."
    start = _race_start_local(race)
    days = (start.date() - datetime.date.today()).days
    if within_days is not None and days > within_days:
        return None
    when = ("today" if days == 0 else "tomorrow" if days == 1
            else start.strftime("%A %B ") + str(start.day))
    hour = start.strftime("%I:%M %p").lstrip("0")
    return f"The {race['raceName']} is {when}, lights out at {hour}."


_F1_SESSIONS = (("FirstPractice", "PRACTICE 1"), ("SecondPractice", "PRACTICE 2"),
                ("ThirdPractice", "PRACTICE 3"), ("SprintQualifying", "SPRINT QUALI"),
                ("SprintShootout", "SPRINT QUALI"), ("Sprint", "SPRINT"),
                ("Qualifying", "QUALIFYING"))


def _f1_next_card(race: dict, sentence: str) -> dict:
    sessions = [(lab, _race_start_local(race[key])) for key, lab in _F1_SESSIONS if race.get(key)]
    sessions.append(("RACE", _race_start_local(race)))
    now = datetime.datetime.now().astimezone()
    rows, colors = [], []
    for lab, dt in sorted(sessions, key=lambda x: x[1]):
        done = dt < now - datetime.timedelta(hours=2)
        rows.append([lab, f"{dt:%a %d %b  %H:%M}".upper(),
                     "DONE" if done else {"until": dt.timestamp()}])
        colors.append("dim" if done else "amber" if lab == "RACE" else None)
    circuit = race.get("Circuit", {})
    where = ", ".join(x for x in (circuit.get("Location", {}).get("locality"),
                                  circuit.get("Location", {}).get("country")) if x)
    return {"title": "FORMULA 1", "subtitle": f"ROUND {race.get('round', '?')}",
            "caption": race["raceName"], "body": f"{circuit.get('circuitName', '')} \u00b7 {where}",
            "rows": rows, "row_colors": colors, "cols": [[0, "w"], [0.34, "w"], [1.0, "e"]],
            "rows_title": "WEEKEND (LOCAL TIME)", "text": sentence}


def handle_f1_next() -> None:
    try:
        race, season = _f1_next_race()
        msg = get_f1_next_sentence(race=race) if race else f"The {season} calendar isn't out yet."
        if race:
            show_or_say(msg, _f1_next_card(race, msg))
        else:
            speak(msg)
    except Exception as e:
        log.error(f"F1 next-race error: {e}")
        speak("F1 data is unavailable right now.")


# ── F1 session alerts ("f1-watch" thread) ──────────────────────────────────────
_F1_ALERT_FILE = None
_F1_SPOKEN = {"PRACTICE 1": "First practice", "PRACTICE 2": "Second practice",
              "PRACTICE 3": "Third practice", "SPRINT QUALI": "Sprint qualifying",
              "SPRINT": "The sprint", "QUALIFYING": "Qualifying", "RACE": "The race"}


def _f1_alert_state() -> dict:
    import json
    global _F1_ALERT_FILE
    if _F1_ALERT_FILE is None:
        from paths import data
        _F1_ALERT_FILE = data(".f1_alerts.json")
    try:
        with open(_F1_ALERT_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {"enabled": True, "said": []}


def _f1_alert_save(st: dict) -> None:
    import json
    st["said"] = st.get("said", [])[-40:]
    with open(_F1_ALERT_FILE, "w", encoding="utf-8") as f:
        json.dump(st, f)


def f1_sessions(race: dict) -> list:
    """[(label, local datetime)] for a race weekend, in order."""
    out = [(lab, _race_start_local(race[key])) for key, lab in _F1_SESSIONS if race.get(key)]
    out.append(("RACE", _race_start_local(race)))
    return sorted(out, key=lambda x: x[1])


def f1_due_alerts(race: dict, now: datetime.datetime, said: list, minutes: int) -> list:
    """[(key, sentence)] for sessions starting within `minutes` that haven't been announced."""
    out = []
    for lab, dt in f1_sessions(race):
        key = f"{race.get('season')}-{race.get('round')}-{lab}"
        left = (dt - now).total_seconds() / 60
        if 0 < left <= minutes and key not in said:
            mins = max(1, round(left))
            out.append((key, f"Heads up. {_F1_SPOKEN.get(lab, lab.title())} for the {race['raceName']} "
                             f"starts in {mins} minute{'s' * (mins != 1)}."))
    return out


def _f1_watch_loop() -> None:
    import time as _t
    from config import F1_ALERT_MINUTES
    import state
    race, fetched = None, 0.0
    while True:
        try:
            st = _f1_alert_state()
            if st.get("enabled", True):
                if _t.time() - fetched > 3 * 3600:
                    race, _ = _f1_next_race()
                    fetched = _t.time()
                if race:
                    now = datetime.datetime.now().astimezone()
                    for key, msg in f1_due_alerts(race, now, st.get("said", []), F1_ALERT_MINUTES):
                        st.setdefault("said", []).append(key)
                        _f1_alert_save(st)
                        from handlers.screentime import _idle_seconds   # lazy
                        if _idle_seconds() > 900:
                            # Nobody at the PC (asleep for a 1 a.m. session) — don't talk to an empty room.
                            log.info(f"F1 alert skipped (PC idle): {msg}")
                            continue
                        log.info(f"F1 alert: {msg}")
                        if not state.say_or_hold(msg):
                            speak(msg)
                    if now > _race_start_local(race) + datetime.timedelta(hours=3):
                        fetched = 0.0                 # weekend over — fetch the next one
        except Exception as e:
            log.warning(f"F1 alert check failed: {e}")
            fetched = _t.time() - 3 * 3600 + 900     # retry in 15 min, not every minute
        _t.sleep(60)


def start_f1_watch() -> None:
    threading.Thread(target=_f1_watch_loop, daemon=True, name="f1-watch").start()


def handle_f1_alerts(action: str) -> None:
    from config import F1_ALERT_MINUTES
    st = _f1_alert_state()
    if action in ("on", "off"):
        st["enabled"] = action == "on"
        _f1_alert_save(st)
        speak(f"F1 alerts on. I'll warn you {F1_ALERT_MINUTES} minutes before every session."
              if action == "on" else "F1 alerts off.")
        return
    if not st.get("enabled", True):
        speak("F1 alerts are off. Say turn on F1 alerts.")
        return
    try:
        race, _ = _f1_next_race()
    except Exception:
        race = None
    now = datetime.datetime.now().astimezone()
    nxt = next(((lab, dt) for lab, dt in f1_sessions(race) if dt > now), None) if race else None
    if not nxt:
        speak(f"F1 alerts are on, {F1_ALERT_MINUTES} minutes before each session. Nothing is scheduled yet.")
        return
    lab, dt = nxt
    when = dt.strftime("%A at %I:%M %p").replace(" 0", " ")
    speak(f"F1 alerts are on. Next up: {_F1_SPOKEN.get(lab, lab).lower() if lab != 'RACE' else 'the race'} "
          f"for the {race['raceName']}, {when}.")


def handle_f1_results() -> None:
    try:
        race = _f1_get("current/last/results.json?limit=10")["RaceTable"]["Races"][0]
        res = race["Results"]
        names = [x["Driver"]["familyName"] for x in res]
        msg = f"{names[0]} won the {race['season']} {race['raceName']}"
        if len(names) >= 3:
            msg += f", ahead of {names[1]} and {names[2]}"
        rows = [[f"P{x['position']}", f"{x['Driver']['givenName'][0]}. {x['Driver']['familyName']}",
                 x["Constructor"]["name"], (x.get("Time") or {}).get("time") or x.get("status", ""),
                 f"+{x['points']}"] for x in res]
        show_or_say(msg + ".", {"title": "FORMULA 1", "subtitle": "RESULT",
                                "caption": f"{race['season']} {race['raceName']}", "rows": rows,
                                "cols": [[0, "w"], [0.1, "w"], [0.42, "w"], [0.86, "e"], [1.0, "e"]],
                                "row_colors": ["amber"], "text": msg + "."})
        log.info(f"F1 results: {race['raceName']} {names}")
    except Exception as e:
        log.error(f"F1 results error: {e}")
        speak("F1 results are unavailable right now.")


def handle_f1_standings(kind: str = "drivers") -> None:
    ep = "driverstandings" if kind == "drivers" else "constructorstandings"
    try:
        lists = _f1_get(f"current/{ep}.json?limit=10")["StandingsTable"]["StandingsLists"]
        if not lists:  # new season, no races yet — use last year's final table
            year = datetime.date.today().year - 1
            lists = _f1_get(f"{year}/{ep}.json?limit=10")["StandingsTable"]["StandingsLists"]
        sl = lists[0]
        key = "DriverStandings" if kind == "drivers" else "ConstructorStandings"
        rows = sl[key]
        who = [(r["Driver"]["familyName"] if kind == "drivers" else r["Constructor"]["name"],
                r["points"]) for r in rows]
        msg = f"{who[0][0]} leads the {sl['season']} {'drivers' if kind == 'drivers' else 'constructors'} championship on {who[0][1]} points"
        if len(who) >= 3:
            msg += f", {who[1][0]} second on {who[1][1]}, {who[2][0]} third on {who[2][1]}"
        if kind == "drivers":
            table = [[f"P{r['position']}", f"{r['Driver']['givenName'][0]}. {r['Driver']['familyName']}",
                      (r.get("Constructors") or [{}])[-1].get("name", ""), r["points"]] for r in rows]
            cols = [[0, "w"], [0.1, "w"], [0.5, "w"], [1.0, "e"]]
        else:
            table = [[f"P{r['position']}", r["Constructor"]["name"], f"{r.get('wins', 0)} wins", r["points"]]
                     for r in rows]
            cols = [[0, "w"], [0.1, "w"], [0.75, "e"], [1.0, "e"]]
        show_or_say(msg + ".", {"title": "FORMULA 1",
                                "subtitle": f"{sl['season']} {'DRIVERS' if kind == 'drivers' else 'CONSTRUCTORS'}",
                                "caption": f"After round {sl.get('round', '?')}", "rows": table,
                                "cols": cols, "row_colors": ["amber"], "text": msg + "."})
        log.info(f"F1 standings ({kind}): {who}")
    except Exception as e:
        log.error(f"F1 standings error: {e}")
        speak("F1 standings are unavailable right now.")


# ── Translate ─────────────────────────────────────────────────────────────────
def handle_translate(phrase: str, language: str) -> None:
    code = TRANSLATE_LANGS.get(language)
    if not code:
        speak(f"I can't translate to {language} yet.")
        return
    try:
        r = requests.get("https://api.mymemory.translated.net/get",
                         params={"q": phrase, "langpair": f"en|{code}"}, timeout=_TIMEOUT)
        r.raise_for_status()
        out = html.unescape(r.json()["responseData"]["translatedText"]).strip()
        if not out:
            raise ValueError("empty translation")
        try:
            import pyperclip
            pyperclip.copy(out)
        except Exception:
            pass
        speak(f"In {language.title()}: {out}")
        log.info(f"Translate [{code}]: {phrase!r} → {out!r} (copied to clipboard)")
    except Exception as e:
        log.error(f"Translate error: {e}")
        speak("Translation is unavailable right now.")


# ── Morning briefing ──────────────────────────────────────────────────────────
def _note_count() -> int:
    try:
        with open(NOTES_FILE, encoding="utf-8") as f:
            return sum(1 for line in f if line.strip())
    except OSError:
        return 0


def _weather_now_bundle():
    loc = _home_location()
    return (loc, _fetch_weather(loc)) if loc else None


def handle_briefing() -> None:
    """Spoken rundown — or, with the Command Center on screen (or quiet mode),
    a one-line greeting and the whole day as a dashboard card."""
    import hud_bridge
    import state
    from handlers.misc import _fetch_headlines

    now = datetime.datetime.now()
    greet = ("Good morning" if now.hour < 12 else
             "Good afternoon" if now.hour < 18 else "Good evening")
    opening = (f"{greet}. It's {now.strftime('%A, %B')} {now.day}, "
               f"{now.strftime('%I:%M %p').lstrip('0')}.")
    dashboard = (state.quiet_mode and not state.game_active) or hud_bridge.hud_visible()
    speak(f"{greet}. Here's your day." if dashboard else opening)

    def _safe(fn, *a):
        try:
            return fn(*a)
        except Exception as e:
            log.warning(f"Briefing part failed ({fn.__name__}): {e}")
            return None

    from handlers.agenda import agenda_sentence, deadlines_sentence, agenda_section, deadlines_section
    from handlers.transit import bus_sentence, bus_section
    from handlers.prayer import briefing_sentence as prayer_briefing

    with ThreadPoolExecutor(max_workers=8) as pool:
        wx      = pool.submit(_safe, _weather_now_bundle)
        f1      = pool.submit(_safe, get_f1_next_sentence, 7)
        news    = pool.submit(_safe, _fetch_headlines, 1)
        agenda  = pool.submit(_safe, agenda_sentence, 0)
        due     = pool.submit(_safe, deadlines_sentence, 3)
        prayer  = pool.submit(_safe, prayer_briefing)
        if dashboard:
            bus_sec = pool.submit(_safe, bus_section)
            ag_sec  = pool.submit(_safe, agenda_section, 0)
            due_sec = pool.submit(_safe, deadlines_section, 3)
        else:
            bus = pool.submit(_safe, bus_sentence)
        wx, f1, news, agenda, due = wx.result(), f1.result(), news.result(), agenda.result(), due.result()
        prayer = prayer.result()
        weather = _weather_sentence(wx[1], wx[0]["name"], "now") if wx else None
        if dashboard:
            bus_sec, ag_sec, due_sec = bus_sec.result(), ag_sec.result(), due_sec.result()
            bus = None
            if bus_sec:
                d0 = bus_sec["rows"][0]
                bus = f"Next bus: the {d0[0]}{' to ' + d0[1] if d0[1] else ''}."
        else:
            bus = bus.result()

    notes = _note_count()
    notes_line = f"You have {notes} note{'s' if notes != 1 else ''} saved." if notes else None
    news_line = ("Top headlines: " + ". ".join(t for t, _ in news[:3]) + ".") if news else None
    parts = [p for p in (weather, prayer, agenda, due, bus, f1, notes_line, news_line) if p]

    if dashboard:
        card = {"title": "BRIEFING", "subtitle": f"{now:%A %d %B}".upper(),
                "text": " ".join([opening] + parts), "sections": []}
        if wx:
            wcard = _weather_card(wx[1], wx[0]["name"], "now", weather)
            card.update(big=wcard["big"], caption=f"{wcard['caption']} \u00b7 {wx[0]['name']}",
                        details=wcard["details"][:4])
        secs = card["sections"]
        if prayer:
            secs.append({"heading": "PRAYER", "body": prayer})
        if ag_sec:
            secs.append(ag_sec)
        elif agenda:
            secs.append({"heading": "TODAY", "body": agenda})
        if due_sec:
            secs.append(due_sec)
        if bus_sec:
            secs.append(bus_sec)
        if f1:
            secs.append({"heading": "FORMULA 1", "body": f1})
        if news:
            secs.append({"heading": "HEADLINES", "rows": [[t] for t, _ in news[:4]],
                         "right": f"{notes} NOTE{'S' * (notes != 1)}" if notes else ""})
        if show_or_say(" ".join(parts) or opening, card):    # spoken only if the card can't show
            log.info("Briefing shown as a dashboard.")
            return
        log.info("Briefing delivered (dashboard unavailable — spoken).")
        return

    for p in parts:
        speak(p)
    log.info("Briefing delivered.")


# ── Sports (ESPN public site API — free, no key) ──────────────────────────────
_ESPN = "https://site.api.espn.com/apis/site/v2/sports"


def _espn(path: str) -> dict:
    r = requests.get(f"{_ESPN}/{path}", timeout=_TIMEOUT, headers={"User-Agent": "JARVIS/2.0"})
    r.raise_for_status()
    return r.json()


def _team_candidates(words: str, league: str | None) -> list:
    nick = SPORTS_ALIASES.get(words, words)
    return [(lg, tid, full) for lg, tid, full, n in SPORTS_TEAMS
            if (n == nick or full.lower() == words) and (league is None or lg == league)]


def _score(c: dict) -> int:
    sc = c.get("score")
    if isinstance(sc, dict):
        sc = sc.get("value")
    try:
        return int(float(sc))
    except (TypeError, ValueError):
        return 0


def _event_dt(e: dict) -> datetime.datetime:
    return datetime.datetime.fromisoformat(e["date"].replace("Z", "+00:00"))


def _local_when(dt: datetime.datetime) -> str:
    """Upcoming game time, spoken: 'tonight at 7 PM', 'tomorrow at 1:35 PM', 'Friday at…'."""
    loc = dt.astimezone()
    today = datetime.datetime.now().astimezone().date()
    days = (loc.date() - today).days
    clock = f"{loc:%I:%M %p}".lstrip("0").replace(":00 ", " ")
    if days == 0:
        return f"{'tonight' if loc.hour >= 17 else 'today'} at {clock}"
    if days == 1:
        return f"tomorrow{' night' if loc.hour >= 17 else ''} at {clock}"
    if 1 < days < 7:
        return f"{loc:%A} at {clock}"
    return f"{loc:%B} {_ordinal(loc.day)} at {clock}"


def _ago(dt: datetime.datetime) -> str:
    """Finished game, spoken: 'last night', 'earlier today', 'on Saturday', 'on November 3rd'."""
    loc = dt.astimezone()
    days = (datetime.datetime.now().astimezone().date() - loc.date()).days
    if days == 0:
        return "earlier today" if loc.hour < 17 else "tonight"
    if days == 1:
        return "last night" if loc.hour >= 17 else "yesterday"
    if days < 7:
        return f"on {loc:%A}"
    return f"on {loc:%B} {_ordinal(loc.day)}"


def _team_schedule(lg: str, tid: str) -> list:
    return _espn(f"{SPORTS_LEAGUES[lg]}/teams/{tid}/schedule").get("events", [])


def _pick_team(cands: list) -> tuple:
    """Shared nicknames (Kings, Rangers…): the team whose games are nearest to now."""
    if len(cands) == 1:
        return cands[0], _team_schedule(cands[0][0], cands[0][1])
    now = datetime.datetime.now(datetime.timezone.utc)
    best, best_gap, best_events = cands[0], None, []
    for cand in cands:
        try:
            ev = _team_schedule(cand[0], cand[1])
        except Exception:
            continue
        gaps = [abs((_event_dt(e) - now).total_seconds()) for e in ev]
        gap = min(gaps) if gaps else 1e12
        if best_gap is None or gap < best_gap:
            best, best_gap, best_events = cand, gap, ev
    return best, best_events


def _describe_game(e: dict, tid: str, full: str) -> str:
    comp = e["competitions"][0]
    st = comp["status"]["type"]
    us = next(c for c in comp["competitors"] if c["team"]["id"] == tid)
    them = next(c for c in comp["competitors"] if c["team"]["id"] != tid)
    opp = them["team"].get("shortDisplayName") or them["team"]["displayName"]
    a, b = _score(us), _score(them)
    nick = full.split()[-1] if full.split()[-1] not in ("Sox", "Jays", "Leafs", "Wings", "Knights", "Jackets", "Blazers") \
        else " ".join(full.split()[-2:])
    if st.get("state") == "in":
        lead = "lead" if a > b else "trail" if a < b else "are tied with"
        detail = comp["status"]["type"].get("shortDetail", "")
        return (f"The {nick} {lead} the {opp} {max(a, b)} to {min(a, b)}, {detail}."
                if a != b else f"The {nick} are tied with the {opp} at {a}, {detail}.")
    if st.get("completed"):
        when = _ago(_event_dt(e))
        if a == b:
            return f"The {nick} tied the {opp} {a} all, {when}."
        ot = " in overtime" if "OT" in st.get("shortDetail", "") else \
             " in a shootout" if "SO" in st.get("shortDetail", "") else ""
        verb = "beat" if a > b else "lost to"
        return f"The {nick} {verb} the {opp} {max(a, b)} to {min(a, b)}{ot}, {when}."
    return f"The {nick} play the {opp} {_local_when(_event_dt(e))}."


def _game_row(e: dict, tid: str) -> tuple:
    """([date, opponent, result/time], colour) for a team card."""
    comp = e["competitions"][0]
    st = comp["status"]["type"]
    us = next(c for c in comp["competitors"] if c["team"]["id"] == tid)
    them = next(c for c in comp["competitors"] if c["team"]["id"] != tid)
    opp = ("vs " if us.get("homeAway") == "home" else "@ ") + (
        them["team"].get("shortDisplayName") or them["team"]["displayName"])
    when = _event_dt(e).astimezone()
    a, b = _score(us), _score(them)
    if st.get("state") == "in":
        return [f"{when:%a %d}".upper(), opp, f"LIVE {a}\u2013{b}"], "green"
    if st.get("completed"):
        res = "W" if a > b else "L" if a < b else "T"
        return ([f"{when:%a %d}".upper(), opp, f"{res} {a}\u2013{b}"],
                "green" if res == "W" else "red" if res == "L" else None)
    return [f"{when:%a %d}".upper(), opp, f"{when:%H:%M}"], "dim"


def _team_card(lg: str, tid: str, full: str, events: list, text: str) -> dict:
    now = datetime.datetime.now(datetime.timezone.utc)
    st = lambda e: e["competitions"][0]["status"]["type"]
    past = sorted((e for e in events if st(e).get("completed") or st(e).get("state") == "in"),
                  key=_event_dt)[-4:]
    ahead = sorted((e for e in events if not st(e).get("completed") and st(e).get("state") != "in"
                    and _event_dt(e) > now - datetime.timedelta(hours=1)), key=_event_dt)[:3]
    rows, colors = [], []
    for e in past + ahead:
        row, col = _game_row(e, tid)
        rows.append(row)
        colors.append(col)
    return {"title": lg.upper(), "subtitle": full.upper(), "caption": text, "rows": rows,
            "row_colors": colors, "cols": [[0, "w"], [0.2, "w"], [1.0, "e"]],
            "rows_title": "RECENT & UPCOMING", "text": text}


def handle_sports(kind: str, team: str | None = None, league: str | None = None) -> None:
    try:
        if kind == "scoreboard":
            _sports_scoreboard(league)
            return
        cands = _team_candidates(team, league)
        if not cands:
            speak(f"I don't know a team called {team}.")
            return
        (lg, tid, full), events = _pick_team(cands)
        if not events:
            speak(f"I couldn't find the {full} schedule.")
            return
        now = datetime.datetime.now(datetime.timezone.utc)
        say = lambda msg: show_or_say(msg, _team_card(lg, tid, full, events, msg))
        live = [e for e in events if e["competitions"][0]["status"]["type"].get("state") == "in"]
        done = [e for e in events if e["competitions"][0]["status"]["type"].get("completed")]
        upcoming = sorted((e for e in events if not e["competitions"][0]["status"]["type"].get("completed")
                           and _event_dt(e) > now - datetime.timedelta(hours=1)), key=_event_dt)
        if kind == "next":
            if live:
                say("They're playing right now. " + _describe_game(live[0], tid, full))
            elif upcoming:
                say(_describe_game(upcoming[0], tid, full))
            else:
                say(f"The {full} have no games scheduled.")
            return
        if live:
            say(_describe_game(live[0], tid, full))
        elif done:
            msg = _describe_game(max(done, key=_event_dt), tid, full)
            if upcoming and (_event_dt(upcoming[0]) - now).days < 3:
                msg += " Next: " + _describe_game(upcoming[0], tid, full).split(" play ", 1)[-1]
            say(msg)
        else:
            say(f"The {full} haven't played yet this season.")
        log.info(f"Sports {kind}: {full}")
    except Exception as e:
        log.warning(f"Sports lookup failed: {e}")
        speak("I couldn't reach the scores right now.")


def _sports_scoreboard(league: str) -> None:
    events = _espn(f"{SPORTS_LEAGUES[league]}/scoreboard").get("events", [])
    if not events:
        speak(f"No {league.upper()} games today.")
        return
    lines = []
    for e in events[:6]:
        comp = e["competitions"][0]
        st = comp["status"]["type"]
        home = next(c for c in comp["competitors"] if c["homeAway"] == "home")
        away = next(c for c in comp["competitors"] if c["homeAway"] == "away")
        h, a = home["team"]["shortDisplayName"], away["team"]["shortDisplayName"]
        if st.get("state") == "pre":
            lines.append(f"{a} at {h}, {_event_dt(e).astimezone():%I:%M}".replace(", 0", ", "))
        else:
            lines.append(f"{a} {_score(away)}, {h} {_score(home)}"
                         + ("" if st.get("completed") else " live"))
    more = f" And {len(events) - 6} more." if len(events) > 6 else ""
    msg = (f"{len(events)} {league.upper()} game{'s' * (len(events) != 1)} today. "
           + ". ".join(lines) + "." + more)
    rows, colors = [], []
    for e in events:
        comp = e["competitions"][0]
        st = comp["status"]["type"]
        home = next(c for c in comp["competitors"] if c["homeAway"] == "home")
        away = next(c for c in comp["competitors"] if c["homeAway"] == "away")
        match = f"{away['team']['shortDisplayName']} @ {home['team']['shortDisplayName']}"
        if st.get("state") == "pre":
            rows.append([match, "", f"{_event_dt(e).astimezone():%H:%M}"])
            colors.append("dim")
        else:
            rows.append([match, f"{_score(away)} \u2013 {_score(home)}",
                         "FINAL" if st.get("completed") else (st.get("shortDetail") or "LIVE").upper()])
            colors.append(None if st.get("completed") else "green")
    show_or_say(msg, {"title": league.upper(), "subtitle": "TODAY", "rows": rows, "row_colors": colors,
                      "cols": [[0, "w"], [0.68, "e"], [1.0, "e"]], "text": msg})
