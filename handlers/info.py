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
from tts import speak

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


def handle_weather(location: str | None = None, when: str = "now") -> None:
    try:
        msg = get_weather_sentence(location, when)
        if msg is None:
            speak(f"I couldn't find {location}." if location else "I couldn't work out where you are.")
            return
        speak(msg)
        log.info(f"Weather: {msg}")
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
        speak(f"{amt} {_CURRENCY_SPOKEN.get(src, src)} is "
              f"{_money(result)} {_CURRENCY_SPOKEN.get(dst, dst)}.")
        log.info(f"Currency: {amount} {src} → {result} {dst}")
    except Exception as e:
        log.error(f"Currency error: {e}")
        speak("Exchange rates are unavailable right now.")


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
        speak(msg + ".")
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
        speak(f"{name} is at {_money(price)} {unit}" + (f", {change}." if change else "."))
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


def get_f1_next_sentence(within_days: int | None = None) -> str | None:
    table = _f1_get("current/next.json")["RaceTable"]
    races = table.get("Races") or []
    if not races:
        return None if within_days else f"The {table.get('season')} calendar isn't out yet."
    race = races[0]
    start = _race_start_local(race)
    days = (start.date() - datetime.date.today()).days
    if within_days is not None and days > within_days:
        return None
    when = ("today" if days == 0 else "tomorrow" if days == 1
            else start.strftime("%A %B ") + str(start.day))
    hour = start.strftime("%I:%M %p").lstrip("0")
    return f"The {race['raceName']} is {when}, lights out at {hour}."


def handle_f1_next() -> None:
    try:
        speak(get_f1_next_sentence())
    except Exception as e:
        log.error(f"F1 next-race error: {e}")
        speak("F1 data is unavailable right now.")


def handle_f1_results() -> None:
    try:
        race = _f1_get("current/last/results.json?limit=3")["RaceTable"]["Races"][0]
        res = race["Results"]
        names = [x["Driver"]["familyName"] for x in res]
        msg = f"{names[0]} won the {race['season']} {race['raceName']}"
        if len(names) >= 3:
            msg += f", ahead of {names[1]} and {names[2]}"
        speak(msg + ".")
        log.info(f"F1 results: {race['raceName']} {names}")
    except Exception as e:
        log.error(f"F1 results error: {e}")
        speak("F1 results are unavailable right now.")


def handle_f1_standings(kind: str = "drivers") -> None:
    ep = "driverstandings" if kind == "drivers" else "constructorstandings"
    try:
        lists = _f1_get(f"current/{ep}.json?limit=3")["StandingsTable"]["StandingsLists"]
        if not lists:  # new season, no races yet — use last year's final table
            year = datetime.date.today().year - 1
            lists = _f1_get(f"{year}/{ep}.json?limit=3")["StandingsTable"]["StandingsLists"]
        sl = lists[0]
        key = "DriverStandings" if kind == "drivers" else "ConstructorStandings"
        rows = sl[key]
        who = [(r["Driver"]["familyName"] if kind == "drivers" else r["Constructor"]["name"],
                r["points"]) for r in rows]
        msg = f"{who[0][0]} leads the {sl['season']} {'drivers' if kind == 'drivers' else 'constructors'} championship on {who[0][1]} points"
        if len(who) >= 3:
            msg += f", {who[1][0]} second on {who[1][1]}, {who[2][0]} third on {who[2][1]}"
        speak(msg + ".")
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


def handle_briefing() -> None:
    from handlers.misc import _fetch_headlines

    now = datetime.datetime.now()
    greet = ("Good morning" if now.hour < 12 else
             "Good afternoon" if now.hour < 18 else "Good evening")
    speak(f"{greet}. It's {now.strftime('%A, %B')} {now.day}, "
          f"{now.strftime('%I:%M %p').lstrip('0')}.")

    def _safe(fn, *a):
        try:
            return fn(*a)
        except Exception as e:
            log.warning(f"Briefing part failed ({fn.__name__}): {e}")
            return None

    from handlers.agenda import agenda_sentence
    from handlers.outlook import unread_sentence
    from handlers.transit import bus_sentence

    with ThreadPoolExecutor(max_workers=6) as pool:
        weather = pool.submit(_safe, get_weather_sentence, None, "now")
        f1      = pool.submit(_safe, get_f1_next_sentence, 7)
        news    = pool.submit(_safe, _fetch_headlines, 1)
        agenda  = pool.submit(_safe, agenda_sentence, 0)
        mail    = pool.submit(_safe, unread_sentence)
        bus     = pool.submit(_safe, bus_sentence)
        weather, f1, news, agenda = weather.result(), f1.result(), news.result(), agenda.result()
        mail, bus = mail.result(), bus.result()

    if weather:
        speak(weather)
    if agenda:
        speak(agenda)
    if mail:
        speak(mail)
    if bus:
        speak(bus)
    if f1:
        speak(f1)
    notes = _note_count()
    if notes:
        speak(f"You have {notes} note{'s' if notes != 1 else ''} saved.")
    if news:
        speak("Top headlines: " + ". ".join(t for t, _ in news[:3]) + ".")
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
        live = [e for e in events if e["competitions"][0]["status"]["type"].get("state") == "in"]
        done = [e for e in events if e["competitions"][0]["status"]["type"].get("completed")]
        upcoming = sorted((e for e in events if not e["competitions"][0]["status"]["type"].get("completed")
                           and _event_dt(e) > now - datetime.timedelta(hours=1)), key=_event_dt)
        if kind == "next":
            if live:
                speak("They're playing right now. " + _describe_game(live[0], tid, full))
            elif upcoming:
                speak(_describe_game(upcoming[0], tid, full))
            else:
                speak(f"The {full} have no games scheduled.")
            return
        if live:
            speak(_describe_game(live[0], tid, full))
        elif done:
            msg = _describe_game(max(done, key=_event_dt), tid, full)
            if upcoming and (_event_dt(upcoming[0]) - now).days < 3:
                msg += " Next: " + _describe_game(upcoming[0], tid, full).split(" play ", 1)[-1]
            speak(msg)
        else:
            speak(f"The {full} haven't played yet this season.")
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
    speak(f"{len(events)} {league.upper()} game{'s' * (len(events) != 1)} today. "
          + ". ".join(lines) + "." + more)
