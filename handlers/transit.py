"""Bus times — "when's the bus coming", "when's the 88 coming", "next bus to carleton".

Sources, best first:
  • Transit app API (TRANSIT_API_KEY): live departures at the stops around BUS_HOME.
  • Google Routes API (GOOGLE_MAPS_API_KEY): next transit trip from BUS_HOME to a place.
  • Neither key: open Google Maps transit directions in the browser.

BUS_HOME is "lat,lon" (best) or an address, which is geocoded once via OpenStreetMap.
"""
import datetime
import logging
import re
import threading
import time
import urllib.parse
import webbrowser

import requests

from config import (
    TRANSIT_API_KEY, GOOGLE_MAPS_API_KEY, BUS_HOME, BUS_DESTINATION, BUS_ROUTES,
    BUS_STOP_RADIUS, BUS_WALK_MINUTES, BUS_SCREEN_MINUTES, BUS_DOOR_MINUTES, BUS_WALK_SPEED,
)
from tts import speak, show_or_say

log = logging.getLogger("JARVIS")

_TIMEOUT = 8
_TRANSIT_URL = "https://external.transitapp.com/v3/public/nearby_routes"
_ROUTES_URL = "https://routes.googleapis.com/directions/v2:computeRoutes"
_UA = {"User-Agent": "JARVIS/2.0"}

_leave_timer: threading.Timer | None = None
_leave_lock = threading.Lock()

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


def _speak_transit(deps: list, route: str | None) -> None:
    now = time.time()
    # Group by route + direction; say the next two times for each, soonest first.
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
            mins = int(round((ds[1]["time"] - now) / 60))
            txt += f", then {mins}"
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


def _remember_shown(deps: list) -> None:
    if deps:
        _last_shown.clear()
        _last_shown.update(route=deps[0]["route"], headsign=deps[0]["headsign"], at=time.time())


# ── "Show me the bus times": a bus board on the Command Center ────────────────
_BOARD_COLS = [[0, "w"], [0.64, "e"], [0.82, "e"], [1.0, "e"]]
_board_lock = threading.Lock()
_board_gen = 0                       # a newer board stops the older one's refresh loop
_BOARD_TTL = 90                      # seconds each refresh keeps the card up (refresh is every 60)


def bus_board_card(deps: list, now: float | None = None) -> dict:
    """One section per route (soonest first), one row per direction: where it goes, the
    next two departures as live countdowns, LIVE/SCHED for the first."""
    now = now or time.time()
    routes: dict = {}
    for d in deps:
        routes.setdefault(d["route"], {}).setdefault(d["headsign"] or d["stop"], []).append(d)
    order = sorted(routes, key=lambda r: min(x["time"] for ds in routes[r].values() for x in ds))
    sections, spoken = [], []
    for r in order:
        dirs = sorted(routes[r].items(), key=lambda kv: kv[1][0]["time"])
        stops = {ds[0]["stop"] for _, ds in dirs if ds[0]["stop"]}
        one_stop = len(stops) == 1
        rows = []
        for head, ds in dirs[:3]:
            label = head if one_stop or not ds[0]["stop"] else f"{head} · {ds[0]['stop']}"
            rows.append([label, {"until": ds[0]["time"]},
                         {"until": ds[1]["time"]} if len(ds) > 1 else "",
                         {"t": "LIVE", "color": "green"} if ds[0]["live"] else {"t": "SCHED", "color": "dim"}])
        walk = round(walk_seconds(dirs[0][1][0]) / 60)
        right = f"{stops.pop().upper()} · {walk} MIN WALK" if one_stop else f"{walk} MIN WALK"
        sections.append({"heading": f"ROUTE {r}", "right": right,
                         "rows": rows, "cols": _BOARD_COLS})
        first = dirs[0]
        spoken.append(f"The {r} to {first[0]} {_in_minutes(first[1][0]['time'], now)}")
    first = deps[0]
    return {"title": "BUS TIMES", "subtitle": f"UPDATED {_clock(datetime.datetime.fromtimestamp(now))}",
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


def _board_refresh(gen: int, route: str | None) -> None:
    """Every minute while the card is still up: fresh live times, redrawn in place."""
    import hud_bridge
    end = time.time() + BUS_SCREEN_MINUTES * 60
    while time.time() < end:
        time.sleep(60)
        if gen != _board_gen or hud_bridge.card_on_screen() is None:
            return                                   # dismissed, replaced, or HUD closed
        try:
            deps = _board_departures(route)
        except Exception as e:
            log.warning(f"Bus board refresh failed: {type(e).__name__}: {e}")
            continue                                 # keep the old card; its countdowns still tick
        if not deps or gen != _board_gen:
            return
        last = time.time() + 60 >= end
        if not hud_bridge.update_card(bus_board_card(deps), _BOARD_TTL if not last else 45):
            return
    log.info("Bus board: stopped refreshing")


def handle_bus_screen(route: str | None = None) -> None:
    """"show me the bus times": open the Command Center with a live bus board."""
    global _board_gen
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
    if state.game_active or not _open_hud_visible():
        speak(card["text"])                           # never pop the HUD over a game
        return
    if not hud_bridge.show_card(card, seconds=_BOARD_TTL, force=True):
        speak(card["text"])
        return
    with _board_lock:
        _board_gen += 1
        gen = _board_gen
    log.info(f"\U0001f5a5 Bus board: {len(deps)} departures, route={route}")
    threading.Thread(target=_board_refresh, args=(gen, route), daemon=True, name="bus-board").start()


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
def handle_bus(route: str | None = None, destination: str | None = None) -> None:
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
    to = f" to {d['headsign']}" if d["headsign"] else ""
    return f"Next bus: the {d['route']}{to}, {_in_minutes(d['time'], time.time())}."


# ── "Tell me when to leave for the bus" ──────────────────────────────────────
def _live_departures(route: str | None) -> list:
    coords = _home_coords()
    if not coords:
        return []
    wanted = [route.lower()] if route else [r.lower() for r in BUS_ROUTES]
    return _transit_departures(*coords, wanted)


def _cancel_leave() -> bool:
    global _leave_timer
    with _leave_lock:
        t, _leave_timer = _leave_timer, None
    if t:
        t.cancel()
    return bool(t)


def pick_bus(deps: list, now: float, route: str | None = None, headsign: str | None = None) -> dict | None:
    """The first bus you can still walk to in time (each stop's own walk), matching the
    route and — if given — the direction (a word of the headsign, "downtown")."""
    for d in deps:
        if route and d["route"].lower() != route.lower():
            continue
        if headsign and headsign.lower() not in d["headsign"].lower():
            continue
        if d["time"] - now >= walk_seconds(d):
            return d
    return None


def handle_bus_leave(action: str = "start", route: str | None = None, headsign: str | None = None) -> None:
    """"tell me when to leave for the 88", "I'll take this bus" (action "this": the first
    bus on the last board/answer, same direction), "I'll take the 88 to Downtown"."""
    global _leave_timer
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
    bus = pick_bus(deps, now, route, headsign)
    what = f"{route} to {headsign}" if route and headsign else route or ""
    if not bus:
        speak(f"I don't see a{' ' + what if what else ''} bus you can still make.")
        return
    walk = walk_seconds(bus)
    lead = bus["time"] - now - walk - 60          # leave a minute early
    to = f" to {bus['headsign']}" if bus["headsign"] else ""
    if lead < 60:
        speak(f"Leave now. The {bus['route']}{to} comes {_in_minutes(bus['time'], now)}"
              f" at {bus['stop'] or 'your stop'}.")
        return

    def _fire():
        global _leave_timer
        with _leave_lock:
            _leave_timer = None
        eta = bus["time"]
        try:                                       # refresh with live data
            fresh = [d for d in _live_departures(bus["route"])
                     if d["headsign"] == bus["headsign"] and abs(d["time"] - bus["time"]) < 600]
            if fresh:
                eta = fresh[0]["time"]
        except Exception as e:
            log.info(f"Bus leave alert: refresh failed ({type(e).__name__}) — using the plan")
        speak(f"Time to leave. The {bus['route']}{to} comes {_in_minutes(eta, time.time())}"
              f" at {bus['stop'] or 'your stop'}.")

    _cancel_leave()
    t = threading.Timer(lead, _fire)
    t.daemon = True
    t.name = "bus-leave-alert"
    with _leave_lock:
        _leave_timer = t
    t.start()
    leave_at = datetime.datetime.fromtimestamp(now + lead)
    speak(f"I'll tell you when to leave, around {_clock(leave_at)}, for the {bus['route']}{to} "
          f"at {_clock(datetime.datetime.fromtimestamp(bus['time']))}. "
          f"That's about {round(walk / 60)} minutes to {bus['stop'] or 'the stop'}.")
    log.info(f"Bus leave alert in {lead / 60:.0f} min for route {bus['route']} ({bus['headsign']}).")