"""Bus times — "when's the bus coming", "when's the 88 coming", "next bus to carleton".

Sources, best first:
  • Transit app API (TRANSIT_API_KEY): live departures at the stops around BUS_HOME.
  • Google Routes API (GOOGLE_MAPS_API_KEY): next transit trip from BUS_HOME to a place.
  • Neither key: open Google Maps transit directions in the browser.

BUS_HOME is "lat,lon" (best) or an address, which is geocoded once via OpenStreetMap.
"""
import datetime
import json
import logging
import os
import re
import threading
import time
import urllib.parse
import webbrowser

import requests

from config import (
    TRANSIT_API_KEY, GOOGLE_MAPS_API_KEY, BUS_HOME, BUS_DESTINATION, BUS_ROUTES,
    BUS_STOP_RADIUS, BUS_WALK_MINUTES, BUS_SCREEN_SECONDS, BUS_DOOR_MINUTES, BUS_WALK_SPEED, BUS_USUAL,
    BUS_CHANGE_MINUTES,
)
from paths import data, write_atomic
from tts import speak, show_or_say

log = logging.getLogger("JARVIS")

_TIMEOUT = 8
_TRANSIT_URL = "https://external.transitapp.com/v3/public/nearby_routes"
_ROUTES_URL = "https://routes.googleapis.com/directions/v2:computeRoutes"
_UA = {"User-Agent": "JARVIS/2.0"}

_leave_timer: threading.Timer | None = None
_leave_bus: dict | None = None       # the departure the alert is for
_leave_lock = threading.Lock()
_ALERT_FILE = data(".bus_alert.json")
# How often a set alert looks at the live time: (leaving within, look every), seconds. The free
# Transit key allows 5 calls a minute and 1,500 a month; a 30-minute alert uses about 12.
_CHECK_EVERY = ((20 * 60, 120), (60 * 60, 300), (float("inf"), 900))
_FOLLOW_EVERY = 90                   # after "time to leave", until the bus is about to come

_coords_cache: dict = {}
_coords_lock = threading.Lock()


# ── Location ──────────────────────────────────────────────────────────────────
def _parse_coords(text: str) -> tuple | None:
    m = re.fullmatch(r"\s*(-?\d{1,2}(?:\.\d+)?)\s*,\s*(-?\d{1,3}(?:\.\d+)?)\s*", text or "")
    if not m:
        return None
    lat, lon = float(m.group(1)), float(m.group(2))
    return (lat, lon) if -90 <= lat <= 90 and -180 <= lon <= 180 else None


def _home_coords() -> tuple | None:
    """(lat, lon) for BUS_HOME — parsed, or geocoded once per session."""
    if not BUS_HOME:
        return None
    direct = _parse_coords(BUS_HOME)
    if direct:
        return direct
    with _coords_lock:
        if "home" in _coords_cache:
            return _coords_cache["home"]
        try:
            r = requests.get("https://nominatim.openstreetmap.org/search",
                             params={"q": BUS_HOME, "format": "json", "limit": 1},
                             headers=_UA, timeout=_TIMEOUT)
            hits = r.json()
            coords = (float(hits[0]["lat"]), float(hits[0]["lon"])) if hits else None
        except Exception as e:
            log.warning(f"Bus: geocoding BUS_HOME failed: {type(e).__name__}: {e}")
            return None                       # not cached — retry next time
        _coords_cache["home"] = coords
        return coords


def _metres(lat1, lon1, lat2, lon2) -> float | None:
    """Straight-line distance in metres (None if a stop has no coordinates)."""
    import math
    if None in (lat1, lon1, lat2, lon2):
        return None
    p1, p2 = math.radians(lat1), math.radians(lat2)
    a = (math.sin((p2 - p1) / 2) ** 2
         + math.cos(p1) * math.cos(p2) * math.sin(math.radians(lon2 - lon1) / 2) ** 2)
    return 6371000 * 2 * math.asin(math.sqrt(a))


def walk_seconds(dep: dict) -> float:
    """Door to this bus's stop: out the door + the walk (straight line × 1.3 for streets).
    BUS_WALK_MINUTES when the stop's position is unknown."""
    if dep.get("dist") is None:
        return BUS_WALK_MINUTES * 60
    return (BUS_DOOR_MINUTES + dep["dist"] * 1.3 / BUS_WALK_SPEED) * 60


# ── Spoken helpers ────────────────────────────────────────────────────────────
def _in_minutes(ts: float, now: float) -> str:
    mins = int(round((ts - now) / 60))
    if mins <= 0:
        return "now"
    return "in 1 minute" if mins == 1 else f"in {mins} minutes"


def _clock(dt: datetime.datetime) -> str:
    return f"{dt:%I:%M %p}".lstrip("0")


def _clock_at(ts: float) -> str:
    return _clock(datetime.datetime.fromtimestamp(ts))


def _to(bus: dict) -> str:
    return f" to {bus['headsign']}" if bus["headsign"] else ""


def _route_matches(name: str, wanted: list) -> bool:
    return not wanted or str(name).lower() in wanted


# ── Transit app ───────────────────────────────────────────────────────────────
def _transit_departures(lat: float, lon: float, wanted: list) -> list:
    """[{'route', 'headsign', 'stop', 'time', 'live'}] sorted by time."""
    r = requests.get(_TRANSIT_URL, headers={"apiKey": TRANSIT_API_KEY},
                     params={"lat": lat, "lon": lon, "max_distance": BUS_STOP_RADIUS,
                             "should_update_realtime": "true"},
                     timeout=_TIMEOUT)
    r.raise_for_status()
    now = time.time()
    out = []
    for route in r.json().get("routes", []):
        name = route.get("route_short_name") or route.get("route_long_name") or "?"
        if not _route_matches(name, wanted):
            continue
        for it in route.get("itineraries", []):
            head = (it.get("merged_headsign") or it.get("direction_headsign")
                    or it.get("headsign") or "")
            cs = it.get("closest_stop") or {}
            stop = cs.get("stop_name", "")
            dist = _metres(lat, lon, cs.get("stop_lat"), cs.get("stop_lon"))
            for item in it.get("schedule_items", []):
                ts = item.get("departure_time")
                if not ts or item.get("is_cancelled") or ts < now - 30:
                    continue
                out.append({"route": str(name), "headsign": head, "stop": stop, "dist": dist,
                            "time": float(ts), "live": bool(item.get("is_real_time"))})
    return sorted(out, key=lambda d: d["time"])


def _later_minutes(ds: list, now: float) -> str:
    return " and ".join(str(int(round((d["time"] - now) / 60))) for d in ds)


def _speak_transit(deps: list, route: str | None) -> None:
    now = time.time()
    # Group by route + direction; say the next two times for each (three when one
    # route was asked for), soonest first.
    groups: dict = {}
    for d in deps:
        groups.setdefault((d["route"], d["headsign"]), []).append(d)
    parts = []
    for (name, head), ds in sorted(groups.items(), key=lambda kv: kv[1][0]["time"])[:3]:
        first = ds[0]
        to = f" to {head}" if head else ""
        tail = "" if first["live"] else ", scheduled"
        txt = f"The {name}{to} {_in_minutes(first['time'], now)}{tail}"
        if len(ds) > 1:
            txt += ", then " + _later_minutes(ds[1:3 if route else 2], now)
        parts.append(txt)
    msg = ". ".join(parts) + "."
    _remember_shown(deps)
    show_or_say(msg, bus_card(deps, msg))
    log.info(f"Bus (Transit): {len(deps)} departures, route={route}")


def bus_rows(deps: list, limit: int = 8) -> list:
    """Card rows; the countdown cell ticks live on the Command Center."""
    return [[d["route"], d["headsign"] or d["stop"], {"until": d["time"]},
             {"t": "LIVE", "color": "green"} if d["live"] else {"t": "SCHED", "color": "dim"}]
            for d in deps[:limit]]


_BUS_COLS = [[0, "w"], [0.12, "w"], [0.84, "e"], [1.0, "e"]]


def bus_card(deps: list, text: str) -> dict:
    stop = next((d["stop"] for d in deps if d["stop"]), "")
    return {"title": "BUS", "subtitle": stop.upper()[:36], "rows": bus_rows(deps),
            "cols": _BUS_COLS, "text": text}


# "this bus" = the first bus of the last answer or board (route + direction), for "I'll take this bus".
_last_shown: dict = {}
_KNOWN_FILE = data(".bus_known.json")
_known: list = []                    # [route, headsign] seen before, newest first; survives a restart


def _hint_stt(names: list) -> None:
    """Whisper spells the places these buses go to right."""
    import sys
    if "stt" in sys.modules:
        sys.modules["stt"].context_hint = f" Remind me to leave for {', '.join(names[:4])}." if names else ""


def _load_known() -> None:
    """At startup: without this "remind me when the 86 comes" meant nothing until a board was shown."""
    try:
        with open(_KNOWN_FILE, encoding="utf-8") as f:
            _known[:] = [[str(r), str(h)] for r, h in json.load(f)]
    except FileNotFoundError:
        return
    except (OSError, ValueError, TypeError) as e:
        log.warning(f"Known bus routes unreadable: {type(e).__name__}")
        return
    _hint_stt([f"the {r} to {h}" for r, h in _known if h])


def _save_known(deps: list) -> None:
    seen = list(dict.fromkeys((d["route"], d["headsign"]) for d in deps))
    new = ([list(k) for k in seen] + [k for k in _known if tuple(k) not in seen])[:20]
    if new == _known:
        return
    _known[:] = new
    try:
        write_atomic(_KNOWN_FILE, json.dumps(new))
    except OSError as e:
        log.warning(f"Known bus routes not saved: {e}")


def _remember_shown(deps: list) -> None:
    if deps:
        _last_shown.clear()
        _last_shown.update(route=deps[0]["route"], headsign=deps[0]["headsign"], at=time.time(),
                           routes={d["route"].lower() for d in deps},
                           heads={d["headsign"].lower() for d in deps if d["headsign"]})
        _hint_stt(list(dict.fromkeys(f"the {d['route']} to {d['headsign']}" for d in deps if d["headsign"])))
        _save_known(deps)


def match_headsign(t: str, heads, least: float = 0.7) -> str | None:
    """The headsign that part of t sounds like ("bani's meadow" = Bunney's Meadow), else None."""
    import difflib
    words = re.findall(r"[a-z']+", t.lower())
    best, score = None, least
    for head in heads:
        name = max(re.findall(r"[a-z' ]+", head.lower()) or [""], key=len).strip()
        flat, n = re.sub(r"[^a-z]", "", name), len(name.split())
        if len(flat) < 4:
            continue
        for size in range(max(1, n - 1), n + 2):
            for i in range(len(words) - size + 1):
                part = re.sub(r"[^a-z]", "", "".join(words[i:i + size]))
                r = difflib.SequenceMatcher(None, part, flat).ratio()
                if r > score:
                    best, score = name, r
    return best


def _board_recent() -> bool:
    return time.time() - _last_shown.get("at", 0) < 1800


def heard_route(heard: str) -> str | None:
    """A route from the last board, or "the 86" / "86 bus", in a phrase the AI turned into
    plain "show bus times" (which would show every route)."""
    t = heard.lower()
    for m in re.finditer(r"\b(\d{1,3}[a-z]?)(?:st|nd|rd|th)?\b(?!\s*(?:minutes?|mins?|hours?))", t):
        if m.group(1) in _last_shown.get("routes", ()):
            return m.group(1)
    m = re.search(r"\b(?:the|route|bus|number)\s+(\d{1,3})\b(?!\s*(?:minutes?|mins?|hours?))|\b(\d{1,3})\s+bus\b", t)
    return (m.group(1) or m.group(2)) if m else None


def leave_alert_set() -> bool:
    return _leave_timer is not None


_LEAVE_ASK = re.compile(r"\b(?:remind\s+me|reminder|alert|notify\s+me|(?:to|should)\s+leave|i(?:'ll|\s+will)\s+(?:take|catch)"
                        r"|i\s+want(?:\s+to\s+(?:take|catch))?)\b")


# The words of the request itself: "remind me for the" sounds enough like "Riverside" to
# match it, so headsigns are only looked for in what's left between them.
_LEAVE_WORDS = re.compile(
    r"\b(?:(?:remind|alert|notify|tell|give|let)\s+me(?:\s+know)?|(?:set\s+)?(?:an?\s+)?(?:reminder|alert)"
    r"|i(?:'ll|\s+will)\s+(?:take|catch)|i\s+want(?:\s+to\s+(?:take|catch))?|(?:when\s+)?(?:(?:to|should\s+i)\s+)?leav(?:e|ing)"
    r"|(?:that's|which\s+is)|com(?:es?|ing)|arriv\w+|next|first|second|third|fourth|\d\w*|bus|one)\b"
    r"(?:\s+(?:for|of|about|in|on|at|when|to|before)\b)?(?:\s+(?:the|an?)\b)?")


def _asked_headsign(rest: str, heads, rough: bool = False) -> str | None:
    """The headsign named in a request: said exactly, else what the words between the
    request's own sound like. rough: accept a badly misheard name too."""
    said = [h for h in heads if len(h) > 3 and re.search(rf"(?<!\w){re.escape(h.lower())}(?!\w)", rest)]
    if said:
        return match_headsign(max(said, key=len), said)
    parts = _LEAVE_WORDS.split(rest)
    for least in (0.7, 0.55) if rough else (0.7,):
        for part in parts:
            if head := match_headsign(part, heads, least):
                return head
    return None


def misheard_leave(heard: str, from_ai: bool = False) -> str | None:
    """Any wording that asks to be told about a bus, rebuilt from its parts — route, which
    one, where it goes, how far away — as a command the parser knows. Real ones:
    "remind me in the third bus for bani's meadow", "remind me of the 16 minute bani's mead
    oh one to leave". from_ai: the AI made a timer of it ("therefore the 86th time … in 30
    minutes"), so a route from the last board is enough. None = not about a bus."""
    t = heard.lower()
    if (re.search(r"\btimer\b|\bbus\s+(?:driver|pass|ticket|card)\b|\bschool\s+bus\b"
                  r"|\b(?:don't|do\s+not|stop|cancel|never|delete|remove)\b", t)
            or re.match(r"(?:what|how|why|who|where|did|do|does|is|are)\b", t)
            or re.match(r"remind\s+me\s+in\s+(?:an?\s+|\d+\s*)(?:minutes?|mins?|hours?|seconds?|secs?)\b", t)):
        return None
    asked = bool(_LEAVE_ASK.search(t))
    if not asked and not from_ai:
        return None
    t = re.sub(r"\b\d+\s*(?:minutes?|mins?)\s+before\b", " ", t)      # the walk decides when to leave
    clock = re.search(r"\b(?:at\s+)?(\d{1,2}):(\d{2})\b(?:\s*[ap]\.?m\b\.?)?", t)
    if clock and int(clock.group(1)) < 24 and int(clock.group(2)) < 60:    # "the 9:32 bus"
        now = datetime.datetime.now()
        gap = (int(clock.group(1)) * 60 + int(clock.group(2)) - now.hour * 60 - now.minute) % 720
        t = f"{t[:clock.start()]} in {gap} minutes {t[clock.end():]}"
    mins = re.search(r"\b(?:in\s+)?(?:about\s+|around\s+)?(\d{1,3})[\s-]*(?:minutes?|mins?)\b", t)
    rest = t[:mins.start()] + " " + t[mins.end():] if mins else t
    recent = _board_recent()
    routes = _last_shown.get("routes", ()) if recent else ()
    heads = _last_shown.get("heads", ()) if recent else ()
    if asked and not recent:            # no board up lately: buses seen before, if it's clearly about one
        known = {h.lower() for _, h in _known if h}
        if (_asked_headsign(rest, known) or re.search(r"\bbus\b", rest)
                or re.search(r"\bwhen\b.*\b(?:comes?|coming|arriv\w+|here|due|leaves?|leaving)\b", rest)):
            routes, heads = {r.lower() for r, _ in _known}, known
    route = next((m.group(1) for m in re.finditer(r"\b(\d{1,3}[a-z]?)(?:st|nd|rd|th)?\b", rest)
                  if m.group(1) in routes), None)
    if not route and asked:
        m = re.search(r"\b(\d{1,3})\s+bus\b|\bbus\s+(\d{1,3})\b", rest)
        route = (m.group(1) or m.group(2)) if m else None
    # With the minutes to back it up, a rougher match of the name is safe.
    head = _asked_headsign(rest, heads, rough=bool(mins))
    nth = re.search(r"\b(second|2nd|third|3rd|fourth|4th)\b", rest)
    # "the third one" / "the 9:32" right after the board
    pointed = recent and (nth or mins) and (re.search(r"\bone\b", rest) or clock)
    wants = "i want" in t and not re.search(r"\b(?:take|catch)\b", t)     # "i want a bus" isn't an alert
    if not route and not (asked and (head or pointed or (re.search(r"\bbus\b", rest) and not wants))):
        return None
    return (f"remind me to leave for the {nth.group(1) + ' ' if nth else ''}{route or 'bus'}"
            + (f" to {head}" if head else "") + (f" that's in {mins.group(1)} minutes" if mins else ""))


def pointed_when(heard: str) -> str | None:
    """"when's the third one" right after bus times."""
    m = re.fullmatch(r"(?:when(?:'s|\s+is|\s+does)|what\s+time\s+is|how\s+long\s+(?:until|till))\s+the\s+"
                     r"(second|2nd|third|3rd|fourth|4th)\s+one(?:\s+(?:come|coming|here|due))?", heard.lower().strip())
    return f"when is the {m.group(1)} bus" if m and _board_recent() else None


def shown_route(heard: str) -> str | None:
    """Just "86" / "the 86" / "86 only" while bus times are fresh: show that route. With where
    it goes ("86 bani's medor"), any bus seen before will do."""
    named = re.fullmatch(r"(?:the\s+)?(?:bus\s+)?(\d{1,3}[a-z]?)(?:st|nd|rd|th)?\s+(?:to\s+)?(?!minutes?\b|times\b|percent\b|hours?\b)([a-z' ]+)", heard.lower().strip())
    if named and match_headsign(named.group(2), {h.lower() for r, h in _known if h and r.lower() == named.group(1)}, 0.49):
        return named.group(1)
    m = re.fullmatch(r"(?:(?:just|only)\s+)?(?:the\s+)?(?:bus\s+|route\s+)?(\d{1,3}[a-z]?)(?:\s+(?:bus|only|please))*", heard.lower().strip())
    return m.group(1) if m and _board_recent() and m.group(1) in _last_shown.get("routes", ()) else None


# ── "Show me the bus times": a bus board on the Command Center ────────────────
_BOARD_COLS = [[0, "w"], [0.64, "e"], [0.82, "e"], [1.0, "e"]]
_BOARD_COLS_ONE = [[0, "w"], [0.52, "e"], [0.68, "e"], [0.84, "e"], [1.0, "e"]]    # one route: three times
_board_lock = threading.Lock()
_board_gen = 0                       # a newer board stops the older one's refresh loop
_board_hud: float | None = None      # hud_bridge.opened_at when a board opened the HUD itself
_BOARD_REFRESH = 30                  # seconds between live updates
_PINNED_MAX = 15 * 60                # a pinned board stops refreshing after this


def bus_board_card(deps: list, now: float | None = None) -> dict:
    """One section per route (soonest first), one row per direction: where it goes, the
    next two departures (three when it's a single route) as live countdowns, LIVE/SCHED
    for the first."""
    now = now or time.time()
    routes: dict = {}
    for d in deps:
        routes.setdefault(d["route"], {}).setdefault(d["headsign"] or d["stop"], []).append(d)
    order = sorted(routes, key=lambda r: min(x["time"] for ds in routes[r].values() for x in ds))
    sections, spoken = [], []
    shown = 3 if len(routes) == 1 else 2
    for r in order:
        dirs = sorted(routes[r].items(), key=lambda kv: kv[1][0]["time"])
        stops = {ds[0]["stop"] for _, ds in dirs if ds[0]["stop"]}
        one_stop = len(stops) == 1
        rows = []
        for head, ds in dirs[:3]:
            label = head if one_stop or not ds[0]["stop"] else f"{head} · {ds[0]['stop']}"
            rows.append([label, *({"until": ds[k]["time"]} if len(ds) > k else "" for k in range(shown)),
                         {"t": "LIVE", "color": "green"} if ds[0]["live"] else {"t": "SCHED", "color": "dim"}])
        walk = round(walk_seconds(dirs[0][1][0]) / 60)
        right = f"{stops.pop().upper()} · {walk} MIN WALK" if one_stop else f"{walk} MIN WALK"
        sections.append({"heading": f"ROUTE {r}", "right": right,
                         "rows": rows, "cols": _BOARD_COLS_ONE if shown == 3 else _BOARD_COLS})
        if shown == 3:
            spoken = [f"The {r} to {head} {_in_minutes(ds[0]['time'], now)}"
                      + (f", then {_later_minutes(ds[1:3], now)}" if len(ds) > 1 else "") for head, ds in dirs[:3]]
            break
        first = dirs[0]
        spoken.append(f"The {r} to {first[0]} {_in_minutes(first[1][0]['time'], now)}")
    first = deps[0]
    return {"title": "BUS TIMES", "subtitle": f"UPDATED {_clock_at(now)}",
            "caption": f"Next: {first['route']} to {first['headsign'] or first['stop']}",
            "sections": sections, "text": ". ".join(spoken[:4]) + "."}


def _board_departures(route: str | None) -> list:
    coords = _home_coords()
    if not coords:
        return []
    wanted = [route.lower()] if route else [r.lower() for r in BUS_ROUTES]
    return _transit_departures(*coords, wanted)


def _open_hud_visible() -> bool:
    import hud_bridge
    if hud_bridge.hud_visible():
        return True
    if not hud_bridge.open_hud():
        return False
    for _ in range(40):
        if hud_bridge.hud_visible():
            return True
        time.sleep(0.15)
    return hud_bridge.hud_running()


def _board_refresh(gen: int, route: str | None, card_id: float) -> None:
    """While the board is up: fresh live times redrawn in place, without extending its time
    (a pinned board keeps refreshing for _PINNED_MAX). Then close the HUD if we opened it."""
    import hud_bridge
    start = last = time.time()
    while time.time() - start < _PINNED_MAX:
        time.sleep(1)
        if gen != _board_gen:
            return                                   # a newer board took over
        cur = hud_bridge.card_on_screen()
        if cur is None or cur.get("id") != card_id:
            break                                    # timed out, dismissed, replaced, or HUD closed
        if time.time() - last < _BOARD_REFRESH:
            continue
        last = time.time()
        try:
            deps = _board_departures(route)
        except Exception as e:
            log.warning(f"Bus board refresh failed: {type(e).__name__}: {e}")
            continue                                 # keep the old card; its countdowns still tick
        cur = hud_bridge.card_on_screen()
        left = card_id + BUS_SCREEN_SECONDS - time.time()
        if deps and gen == _board_gen and cur and cur.get("id") == card_id and (left > 0 or cur.get("pinned")):
            hud_bridge.update_card(bus_board_card(deps), left)
    _close_board_hud(gen)
    log.info("Bus board: done")


def _close_board_hud(gen: int) -> None:
    """Close the Command Center if the board opened it, nobody asked for it since, and
    nothing else is showing on it."""
    global _board_hud
    import hud_bridge
    if gen != _board_gen or _board_hud is None or hud_bridge.card_on_screen() is not None:
        return
    if _board_hud == hud_bridge.opened_at:
        hud_bridge.close_hud()
    _board_hud = None


def handle_bus_screen(route: str | None = None) -> None:
    """"show me the bus times": open the Command Center with a live bus board."""
    global _board_gen, _board_hud
    import hud_bridge
    import state
    if not TRANSIT_API_KEY or not BUS_HOME:
        handle_bus(route)                            # same "set it up" answers / Maps fallback
        return
    try:
        deps = _board_departures(route)
    except Exception as e:
        log.warning(f"Bus board lookup failed: {type(e).__name__}: {e}")
        speak("I couldn't reach the transit service.")
        return
    if not deps:
        speak(f"No {route} coming to the stops near you right now." if route
              else "No buses coming to the stops near you right now.")
        return
    card = bus_board_card(deps)
    _remember_shown(deps)
    was_open = hud_bridge.hud_running()
    if state.game_active or not _open_hud_visible():
        speak(card["text"])                           # never pop the HUD over a game
        return
    if not was_open:
        _board_hud = hud_bridge.opened_at
    if not hud_bridge.show_card(card, seconds=BUS_SCREEN_SECONDS, force=True):
        speak(card["text"])
        return
    with _board_lock:
        _board_gen += 1
        gen = _board_gen
    log.info(f"\U0001f5a5 Bus board: {len(deps)} departures, route={route}")
    threading.Thread(target=_board_refresh, args=(gen, route, hud_bridge.last_card()["id"]),
                     daemon=True, name="bus-board").start()


# ── Google Routes ─────────────────────────────────────────────────────────────
def _waypoint(place: str) -> dict:
    c = _parse_coords(place)
    if c:
        return {"location": {"latLng": {"latitude": c[0], "longitude": c[1]}}}
    return {"address": place}


def _google_trips(origin: str, destination: str, wanted: list) -> list:
    body = {
        "origin": _waypoint(origin), "destination": _waypoint(destination),
        "travelMode": "TRANSIT", "computeAlternativeRoutes": True,
        "transitPreferences": {"allowedTravelModes": ["BUS"]},
    }
    r = requests.post(_ROUTES_URL, json=body, timeout=_TIMEOUT, headers={
        "X-Goog-Api-Key": GOOGLE_MAPS_API_KEY,
        "X-Goog-FieldMask": "routes.duration,routes.legs.steps.transitDetails",
    })
    r.raise_for_status()
    trips = []
    for route in r.json().get("routes", []):
        steps = [s for leg in route.get("legs", []) for s in leg.get("steps", [])
                 if s.get("transitDetails")]
        if not steps:
            continue
        td = steps[0]["transitDetails"]
        line = td.get("transitLine", {})
        name = line.get("nameShort") or line.get("name") or "bus"
        if not _route_matches(name, wanted):
            continue
        sd = td.get("stopDetails", {})
        dep = sd.get("departureTime")
        if not dep:
            continue
        dep_dt = datetime.datetime.fromisoformat(dep.replace("Z", "+00:00")).astimezone()
        secs = int(str(route.get("duration", "0s")).rstrip("s") or 0)
        trips.append({"route": name, "headsign": td.get("headsign", ""),
                      "stop": sd.get("departureStop", {}).get("name", ""),
                      "time": dep_dt.timestamp(), "transfers": len(steps) - 1,
                      "arrive": dep_dt if not secs else
                      datetime.datetime.now().astimezone() + datetime.timedelta(seconds=secs)})
    return sorted(trips, key=lambda d: d["time"])


def _speak_google(trips: list, destination: str) -> None:
    now = time.time()
    first = trips[0]
    stop = f" from {first['stop']}" if first["stop"] else ""
    change = ("" if not first["transfers"] else
              ", with 1 transfer" if first["transfers"] == 1 else f", with {first['transfers']} transfers")
    msg = (f"The {first['route']}{stop} leaves {_in_minutes(first['time'], now)}"
           f"{change}, getting you to {destination} around {_clock(first['arrive'])}.")
    if len(trips) > 1:
        nxt = trips[1]
        same = nxt["route"] == first["route"]
        msg += f" After that, {'another one' if same else 'the ' + nxt['route']} {_in_minutes(nxt['time'], now)}."
    speak(msg)
    log.info(f"Bus (Google): {len(trips)} trips to {destination!r}")


# ── Fallback ──────────────────────────────────────────────────────────────────
def _open_maps(destination: str | None) -> None:
    params = {"api": "1", "travelmode": "transit"}
    if BUS_HOME:
        params["origin"] = BUS_HOME
    if destination:
        params["destination"] = destination
        url = "https://www.google.com/maps/dir/?" + urllib.parse.urlencode(params)
    else:
        url = "https://www.google.com/maps/search/?" + urllib.parse.urlencode(
            {"api": "1", "query": "bus stops near me"})
    webbrowser.open(url)


# ── Entry point ───────────────────────────────────────────────────────────────
def _resolve(deps: list, route: str | None, headsign: str | None, assume: bool = True) -> tuple:
    """(departures, route, headsign) with a spoken direction matched by sound and, when no
    route was said, the one route the board was showing."""
    if assume and not route and _board_recent() and len(_last_shown.get("routes", ())) == 1:
        route = next(iter(_last_shown["routes"]))
        deps = [d for d in deps if d["route"].lower() == route]
    if headsign and not any(headsign.lower() in d["headsign"].lower() for d in deps):
        headsign = match_headsign(headsign, {d["headsign"] for d in deps}) or headsign   # "bani's meadow"
    return deps, route, headsign


def _which(nth: int | None) -> str:
    return {2: "second ", 3: "third ", 4: "fourth "}.get(nth, "")


def _speak_nth(deps: list, route: str | None, headsign: str | None, nth: int) -> None:
    now = time.time()
    deps, route, headsign = _resolve(deps, route, headsign)
    bus = pick_bus(deps, now, route, headsign, nth)
    if not bus:
        to = f" to {headsign}" if headsign else ""
        speak(f"I don't see a {_which(nth)}{route or 'bus'}{to} coming to the stops near you.")
        return
    speak(f"The {_which(nth)}{bus['route']}{_to(bus)} comes {_in_minutes(bus['time'], now)}, "
          f"at {_clock_at(bus['time'])}.")


def handle_bus(route: str | None = None, destination: str | None = None, nth: int | None = None) -> None:
    wanted = [route.lower()] if route else [r.lower() for r in BUS_ROUTES]
    try:
        dest = destination or (BUS_DESTINATION if not TRANSIT_API_KEY else None)
        if dest and GOOGLE_MAPS_API_KEY and BUS_HOME:
            trips = _google_trips(BUS_HOME, dest, [route.lower()] if route else [])
            if trips:
                _speak_google(trips, dest)
            else:
                speak(f"I couldn't find a bus to {dest} right now.")
            return

        if TRANSIT_API_KEY:
            coords = _home_coords()
            if not coords:
                speak("Tell me where you catch the bus first. Put your stop's location "
                      "in local secrets, under BUS_HOME.")
                return
            deps = _transit_departures(*coords, wanted)
            if nth:
                _speak_nth(deps, route, destination, nth)
                return
            if destination:              # "the 86 to fairmont": that direction only, if it's one we know
                _, _, head = _resolve(deps, route, destination, assume=False)
                deps = [d for d in deps if head.lower() in d["headsign"].lower()] or deps
            if deps:
                _speak_transit(deps, route)
            elif route:
                speak(f"No {route} coming to the stops near you right now.")
            else:
                speak("No buses coming to the stops near you right now.")
            return
    except requests.HTTPError as e:
        code = e.response.status_code if e.response is not None else 0
        log.warning(f"Bus lookup HTTP {code}: {e}")
        if code in (401, 403):
            speak("The transit service rejected my key. Check it in local secrets.")
            return
        speak("The transit service isn't answering. I'll open Google Maps instead.")
        _open_maps(destination or BUS_DESTINATION or None)
        return
    except Exception as e:
        log.warning(f"Bus lookup failed: {type(e).__name__}: {e}")
        speak("I couldn't reach the transit service. I'll open Google Maps instead.")
        _open_maps(destination or BUS_DESTINATION or None)
        return

    # No usable key — hand off to Google Maps in the browser.
    dest = destination or BUS_DESTINATION or None
    speak("I don't have a transit key yet, so here's Google Maps"
          + (f" transit directions to {dest}." if dest else "."))
    _open_maps(dest)


def bus_section() -> dict | None:
    """Briefing dashboard section — same rules as bus_sentence()."""
    now = datetime.datetime.now()
    if not (TRANSIT_API_KEY and BUS_HOME) or now.weekday() >= 5 or now.hour >= 12:
        return None
    deps = _live_departures(None)
    if not deps:
        return None
    return {"heading": "BUS", "rows": bus_rows(deps, 3), "cols": _BUS_COLS}


def bus_sentence() -> str | None:
    """For the briefing — weekday mornings, live Transit data only, else None."""
    now = datetime.datetime.now()
    if not (TRANSIT_API_KEY and BUS_HOME) or now.weekday() >= 5 or now.hour >= 12:
        return None
    deps = _live_departures(None)
    if not deps:
        return None
    d = deps[0]
    return f"Next bus: the {d['route']}{_to(d)}, {_in_minutes(d['time'], time.time())}."


# ── "Tell me when to leave for the bus" ──────────────────────────────────────
def _live_departures(route: str | None) -> list:
    coords = _home_coords()
    if not coords:
        return []
    wanted = [route.lower()] if route else [r.lower() for r in BUS_ROUTES]
    return _transit_departures(*coords, wanted)


def _save_alert(bus: dict | None) -> None:
    """Keep the alert on disk so restarting JARVIS doesn't lose it."""
    try:
        if bus is None:
            if os.path.exists(_ALERT_FILE):
                os.remove(_ALERT_FILE)
            return
        write_atomic(_ALERT_FILE, json.dumps(bus))
    except OSError as e:
        log.warning(f"Bus alert not saved: {e}")


def _cancel_leave() -> bool:
    global _leave_timer, _leave_bus
    with _leave_lock:
        t, _leave_timer, _leave_bus = _leave_timer, None, None
        if t:
            t.cancel()
            _save_alert(None)
    return bool(t)


def _leave_at(bus: dict) -> float:
    return bus.get("leave_at") or bus["time"] - walk_seconds(bus) - 60          # a minute early


def _fresh_time(bus: dict) -> dict:
    """The same bus with its latest live time (unchanged if it can't be looked up). "said" =
    the time you were last told, "told" = you've been told to leave."""
    try:
        near = [d for d in _live_departures(bus["route"])
                if d["headsign"] == bus["headsign"] and abs(d["time"] - bus["time"]) < 600]
        if near:
            fresh = min(near, key=lambda d: abs(d["time"] - bus["time"]))
            new = {**bus, **fresh, "said": bus.get("said", bus["time"])}
            if bus.get("leave_at"):       # a time you chose stays, unless the bus is now early
                new["leave_at"] += min(0, fresh["time"] - bus["time"])
            return new
    except Exception as e:
        log.info(f"Bus leave alert: refresh failed ({type(e).__name__}) — using the plan")
    return bus


def _next_look(bus: dict, now: float) -> float:
    """Seconds until the alert should look at the live time again (or ring)."""
    if bus.get("told"):
        return _FOLLOW_EVERY
    lead = _leave_at(bus) - now
    step = next(every for within, every in _CHECK_EVERY if lead <= within)
    return max(0.0, lead if lead < step + 45 else step)


def _arm_leave(bus: dict, replacing=None) -> bool:
    """Wait until the next look at the live time, or the moment to leave. replacing: the timer
    that just ran; False (nothing set) if the alert was cancelled or replaced meanwhile."""
    global _leave_timer, _leave_bus
    t = threading.Timer(_next_look(bus, time.time()), lambda: _leave_due(t))
    t.daemon = True
    t.name = "bus-leave-alert"
    with _leave_lock:
        if replacing is not None and _leave_timer is not replacing:
            return False
        _leave_timer, _leave_bus = t, bus
        _save_alert(bus)
        t.start()
    return True


def _finish_leave(timer) -> bool:
    """The alert is over. False if it was cancelled or replaced meanwhile."""
    global _leave_timer, _leave_bus
    with _leave_lock:
        if _leave_timer is not timer:
            return False
        _leave_timer = _leave_bus = None
        _save_alert(None)
    return True


def _moved(bus: dict) -> str:
    """"4 minutes later" / "3 minutes earlier" than you were last told, "" if about the same."""
    mins = round((bus["time"] - bus.get("said", bus["time"])) / 60)
    if abs(mins) < max(1, BUS_CHANGE_MINUTES):
        return ""
    return f"{abs(mins)} minute{'s' * (abs(mins) != 1)} {'later' if mins > 0 else 'earlier'}"


def _leave_due(timer) -> None:
    """A look at the live time: say so if the bus moved, ring when it's time to leave, then keep
    an eye on it until it's about to come."""
    with _leave_lock:
        if _leave_timer is not timer:
            return                                        # cancelled or replaced
        bus = _leave_bus
    bus, now = _fresh_time(bus), time.time()
    moved, lead = _moved(bus), _leave_at(bus) - now
    name = f"the {bus['route']}{_to(bus)}"

    if bus.get("told"):
        if bus["time"] - now < 90:                        # about to come: later times are the next bus
            _finish_leave(timer)
            return
        if moved:
            again = lead > 120 and not bus.get("leave_at")        # late enough to wait inside
            if _arm_leave({**bus, "said": bus["time"], "told": not again}, timer):
                _bus_update(f"Bus update: {name} is now {moved}, at {_clock_at(bus['time'])}."
                            + (f" No rush, I'll tell you again around {_clock_at(_leave_at(bus))}." if again
                               else " Hurry." if moved.endswith("earlier") else ""))
            return
        _arm_leave(bus, timer)
        return

    if lead > 45:
        if _arm_leave({**bus, "said": bus["time"]} if moved else bus, timer) and moved:
            _bus_update(f"Bus update: {name} is now {moved}, at {_clock_at(bus['time'])}. "
                        f"I'll tell you to leave around {_clock_at(_leave_at(bus))}.")
        return

    if bus["time"] < now - 60:
        if _finish_leave(timer):
            speak(f"You missed your bus, {name}.")
        return
    if _arm_leave({**bus, "said": bus["time"], "told": True}, timer):
        _ring(f"Time to leave. The {bus['route']}{_to(bus)} comes {_in_minutes(bus['time'], now)}"
              f" at {bus['stop'] or 'your stop'}{f', {moved} than I told you' if moved else ''}."
              + (" You'll have to hurry." if bus["time"] - now < walk_seconds(bus) - 60 else ""))


def _to_phone(title: str, text: str, urgent: bool = False) -> None:
    from handlers.phone import push                  # lazy
    push("bus", title, text, urgent)


def _bus_update(text: str) -> None:
    """The bus moved: spoken, mid-game too (Windows may not be showing notifications)."""
    import state
    log.info(f"\U0001f68c {text}")
    state.notify("Bus update", text.removeprefix("Bus update: "))
    _to_phone("Bus update", text.removeprefix("Bus update: "))
    speak(text)


def _ring(text: str) -> None:
    """Time to leave: a chime, a Windows notification and the voice, mid-game too."""
    import state
    log.info(f"\U0001f68c {text}")
    state.notify("Time to leave", text.removeprefix("Time to leave. "))
    _to_phone("Time to leave", text.removeprefix("Time to leave. "), urgent=True)
    _chime()
    speak(text)


def _chime() -> None:
    """Three rising bell notes, twice. The file is made once, in the JARVIS data folder."""
    try:
        path = data("bus_chime.wav")
        if not os.path.isfile(path):
            _make_chime(path)
        import tts
        tts.play_audio(path, 0.8)
    except Exception as e:
        log.warning(f"Bus chime not played: {type(e).__name__}: {e}")


def _make_chime(path: str) -> None:
    import array
    import math
    import wave
    rate, notes = 44100, (784, 988, 1319)
    out = [0.0] * int(rate * 2.3)
    for n in range(6):
        start, hz = int(rate * (n % 3 * 0.16 + n // 3 * 0.95)), notes[n % 3]
        for i in range(min(int(rate * 0.9), len(out) - start)):
            s = i / rate
            tone = math.sin(2 * math.pi * hz * s) + 0.3 * math.sin(4 * math.pi * hz * s)
            out[start + i] += tone * math.exp(-5 * s) * min(1.0, s / 0.004)
    peak = max(map(abs, out))
    with wave.open(path + ".tmp", "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(rate)
        w.writeframes(array.array("h", (int(v / peak * 26000) for v in out)).tobytes())
    os.replace(path + ".tmp", path)


def restore_leave_alert() -> None:
    """At startup: carry on with an alert set before JARVIS was restarted."""
    _load_known()
    try:
        with open(_ALERT_FILE, encoding="utf-8") as f:
            bus = json.load(f)
        gone = bus["time"] < time.time() - 60
        walk_seconds(bus), bus["route"], bus["headsign"], bus["stop"]
    except FileNotFoundError:
        return
    except (OSError, ValueError, KeyError, TypeError) as e:
        log.warning(f"Saved bus alert unreadable ({type(e).__name__}) — dropped.")
        _save_alert(None)
        return
    if gone:
        _save_alert(None)
        return
    _arm_leave(bus)
    log.info(f"Bus leave alert carried over: {bus['route']} ({bus['headsign']}).")


def alert_sentence() -> str | None:
    """The bus reminder that's set, in words, else None."""
    bus = _leave_bus
    if not bus:
        return None
    if bus.get("told"):
        return f"It's time to leave for the {bus['route']}{_to(bus)}, which comes at {_clock_at(bus['time'])}."
    return (f"I'll tell you to leave around {_clock_at(_leave_at(bus))} for the {bus['route']}{_to(bus)}, "
            f"which comes at {_clock_at(bus['time'])}.")


def _speak_alert_status() -> None:
    said = alert_sentence()
    speak(f"Yes. {said}" if said else "No, there's no bus reminder set.")


def pick_bus(deps: list, now: float, route: str | None = None, headsign: str | None = None,
             nth: int | None = None, minutes: int | None = None) -> dict | None:
    """The first bus you can still walk to in time (each stop's own walk), matching the
    route and — if given — the direction (a word of the headsign, "downtown").
    minutes: "the 86 that's in 30 minutes" = the one closest to that (within 6 min).
    nth: "the second 86" = the nth in one direction, as the board lists them — the direction
    last shown for that route, else the one that comes first."""
    fits = [d for d in deps if (not route or d["route"].lower() == route.lower())
            and (not headsign or headsign.lower() in d["headsign"].lower())]
    if minutes is not None:
        near = [d for d in fits if abs(d["time"] - now - minutes * 60) <= 360]
        if near:
            return min(near, key=lambda d: abs(d["time"] - now - minutes * 60))
        if not nth:
            return None
    if nth:
        if not fits:
            return None
        shown = (_last_shown.get("route"), _last_shown.get("headsign"))
        fresh = now - _last_shown.get("at", 0) < 1800
        lead = next((d for d in fits if fresh and (d["route"], d["headsign"]) == shown), fits[0])
        same = fits if headsign and not route else [d for d in fits if (d["route"], d["headsign"]) == (lead["route"], lead["headsign"])]
        return same[nth - 1] if len(same) >= nth else None
    return next((d for d in fits if d["time"] - now >= walk_seconds(d)), None)


def move_request(heard: str) -> str | None:
    """"remind me at 950 instead", "make it 5 minutes earlier" while a bus alert is set, as the
    full command, else None."""
    from intent_parser import BUS_MOVE_WHEN, _digits
    if not leave_alert_set():
        return None
    t = _digits(re.sub(r"^(?:(?:no|actually|please|wait|can\s+you|could\s+you)\s+)+", "", heard.lower().strip()))
    t = re.sub(r"\s+please$", "", t)
    instead = bool(re.search(r"\binstead\b", t))
    t = re.sub(r"\s*\binstead\b\s*", " ", t).strip()
    m = (re.fullmatch(r"(?P<say>(?:remind|tell|alert|notify)\s+me)\s+(?:(?:about|for)\s+the\s+bus\s+)?(?:to\s+leave\s+)?"
                      rf"(?P<at>at\s+)?(?P<when>{BUS_MOVE_WHEN})(?:\s+to\s+leave)?", t)
         or re.fullmatch(r"(?:make|change|move|set|switch|push)\s+(?:it|that|(?P<say>(?:the|my)\s+(?:reminder|alert|alarm)))\s+"
                         rf"(?P<at>(?:to|for|at)\s+)?(?P<when>{BUS_MOVE_WHEN})", t)
         or re.fullmatch(rf"(?P<say>)(?P<at>at\s+)?(?P<when>{BUS_MOVE_WHEN})", t))
    if not m:
        return None
    when = m.group("when").replace(".", "")               # "a.m."
    if when.startswith("in ") and not (instead or m.group("say")):
        return None
    if when.startswith("in ") and not instead and "me" in (m.group("say") or "").split():
        return None                                       # "remind me in 5 minutes": its own reminder
    if re.fullmatch(r"\d{1,4}", when) and not (instead or m.group("say") or (len(when) > 2 and t != when)):
        return None                                       # "make it 10", "950": could be anything
    return f"move the bus reminder to {when}"


def _move_time(when: str, bus: dict, now: float) -> float | None:
    """The moment a BUS_MOVE_WHEN phrase means for this bus. A clock time without am/pm is the
    one nearest the bus."""
    m = re.match(r"(?:in\s+)?(\d+)\s+(?:minutes?|mins?)\b\s*(\w*)", when)
    if m:
        secs, how = int(m.group(1)) * 60, m.group(2)
        if when.startswith("in "):
            return now + secs
        return bus["time"] - secs if how == "before" else _leave_at(bus) + (secs if how == "later" else -secs)
    m = re.fullmatch(r"(\d{1,2}?)(?::?(\d{2}))?\s*(?:([ap])\.?m\.?)?", when)
    if not m or int(m.group(1)) > 23 or int(m.group(2) or 0) > 59:
        return None
    hour, minute, half = int(m.group(1)), int(m.group(2) or 0), m.group(3)
    hours = [hour % 12 + (12 if half == "p" else 0)] if half else [hour] if hour > 12 or not hour else [hour % 12, hour % 12 + 12]
    day = datetime.datetime.fromtimestamp(bus["time"]).replace(minute=minute, second=0, microsecond=0)
    times = [(day.replace(hour=h) + datetime.timedelta(days=d)).timestamp() for h in hours for d in (-1, 0, 1)]
    return min(times, key=lambda ts: abs(ts - bus["time"]))


def _move_alert(when: str) -> None:
    bus, now = _leave_bus, time.time()
    if not bus:
        speak("There's no bus reminder to move.")
        return
    ts = _move_time(when, bus, now)
    if ts is None:
        speak("I didn't catch the time for that.")
        return
    keep = f"I've kept it at {_clock_at(_leave_at(bus))}."
    if ts >= bus["time"]:
        speak(f"The {bus['route']} comes at {_clock_at(bus['time'])}, so {_clock_at(ts)} is too late. {keep}")
        return
    if ts <= now:
        speak(f"{_clock_at(ts)} has already passed. {keep}")
        return
    walk = walk_seconds(bus)
    _cancel_leave()
    _arm_leave({**bus, "leave_at": ts, "said": bus["time"], "told": False})
    late = (f" Careful, it's about {round(walk / 60)} minutes to the stop, so you could miss it."
            if bus["time"] - ts < walk else "")
    speak(f"Okay, I'll tell you at {_clock_at(ts)} for the {bus['route']}{_to(bus)}, which comes at {_clock_at(bus['time'])}.{late}")


_offer: dict = {}                    # the other direction just suggested: {route, heads, other, until}


def _suggest_other(deps: list, bus: dict, now: float) -> str:
    """No direction was said: name the other way the same route goes, and take "hillcrest"
    or "the other one" as the answer for the next two minutes."""
    _offer.clear()
    other = pick_bus([d for d in deps if d["headsign"] and d["headsign"] != bus["headsign"]], now, bus["route"])
    if not other:
        return ""
    _offer.update(route=bus["route"], other=other["headsign"].lower(), until=now + 120,
                  heads={d["headsign"].lower() for d in deps if d["headsign"] and d["route"] == bus["route"]})
    return (f" Or say {other['headsign']} for the other way, at "
            f"{_clock_at(other['time'])}.")


def offer_reply(heard: str) -> str | None:
    """The answer to _suggest_other as a command, else None."""
    if time.time() > _offer.get("until", 0):
        return None
    t = heard.lower().strip()
    if re.fullmatch(r"yes(?:\s+please)?|yeah|yep|yup|sure|ok(?:ay)?|that\s+one|that's\s+(?:the\s+one|right|fine|good)", t):
        return "what's my bus alert"
    m = re.fullmatch(r"(?:no\s+|actually\s+|make\s+it\s+|i\s+want\s+|i\s+meant\s+)*(?:the\s+|to\s+)?([a-z' ]+?)"
                     r"(?:\s+(?:one|way|direction|bus|please))*", t)
    if not m or len(m.group(1).split()) > 3:
        return None
    head = _offer["other"] if m.group(1) == "other" else m.group(1)
    head = match_headsign(head, _offer["heads"])
    return f"remind me to leave for the {_offer['route']} to {head}" if head else None


def handle_bus_leave(action: str = "start", route: str | None = None, headsign: str | None = None,
                     nth: int | None = None, minutes: int | None = None) -> None:
    """"tell me when to leave for the 88", "I'll take this bus" (action "this": the first
    bus on the last board/answer, same direction), "I'll take the 88 to Downtown",
    "remind me to leave for the second 86 that's in 30 minutes" (nth, minutes)."""
    if action == "status":
        _speak_alert_status()
        return
    if action == "move":
        _move_alert(route)
        return
    if action == "cancel":
        speak("Bus alert cancelled." if _cancel_leave() else "There's no bus alert set.")
        return
    if not TRANSIT_API_KEY or not BUS_HOME:
        speak("I need live bus times for that. Add a Transit key and BUS_HOME to local secrets.")
        return
    if action == "this":
        if not _last_shown or time.time() - _last_shown.get("at", 0) > 1800:
            speak("Which bus? Say show me the bus times first, or I'll take the 88.")
            return
        route, headsign = _last_shown["route"], _last_shown["headsign"]
    try:
        deps = _live_departures(route)
    except Exception as e:
        log.warning(f"Bus leave alert: lookup failed: {type(e).__name__}: {e}")
        speak("I couldn't reach the transit service.")
        return
    now = time.time()
    deps, route, headsign = _resolve(deps, route, headsign, assume=action == "start")
    said_way, bus = bool(headsign), None
    if not headsign and BUS_USUAL:                        # the way you normally go, if it's running
        usual = match_headsign(BUS_USUAL, {d["headsign"] for d in deps if d["headsign"]})
        bus = pick_bus(deps, now, route, usual, nth, minutes) if usual else None
    bus = bus or pick_bus(deps, now, route, headsign, nth, minutes)
    what = f"{route} to {headsign}" if route and headsign else route or ""
    if not bus and (nth or minutes is not None):
        speak(f"I don't see a {_which(nth)}{what or 'bus'}" + (f" in about {minutes} minutes." if minutes is not None
              else " coming to the stops near you."))
        return
    if not bus:
        speak(f"I don't see a{' ' + what if what else ''} bus you can still make.")
        return
    walk, lead = walk_seconds(bus), _leave_at(bus) - now
    _cancel_leave()                                       # one alert at a time
    _offer.clear()
    other = "" if said_way or nth or minutes is not None else _suggest_other(deps, bus, now)
    if lead < 60:
        speak(f"Leave now. The {bus['route']}{_to(bus)} comes {_in_minutes(bus['time'], now)}"
              f" at {bus['stop'] or 'your stop'}.{other}")
        return
    _arm_leave(bus)
    speak(f"I'll tell you when to leave, around {_clock_at(now + lead)}, "
          f"for the {bus['route']}{_to(bus)} at {_clock_at(bus['time'])}. "
          f"That's about {round(walk / 60)} minutes to {bus['stop'] or 'the stop'}. I'll let you know if its time changes.{other}")
    log.info(f"Bus leave alert in {lead / 60:.0f} min for route {bus['route']} ({bus['headsign']}).")
