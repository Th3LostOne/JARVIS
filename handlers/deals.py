"""Game deals: Epic's free games, "is hades on sale", and "tell me when hades goes on sale".

Epic's free-games feed is the one its own store page uses (unofficial, no key). Prices come
from Steam in your currency when the game is on Steam, else from CheapShark (US dollars).
The "deal-watch" thread looks at watched games every few hours; each one is announced once
and then dropped from the list.
"""
import datetime
import difflib
import json
import logging
import re
import threading
import time

import requests

from config import DEAL_CHECK_HOURS, HOME_COUNTRY
from paths import data, write_atomic
from tts import speak, show_or_say
from wording import join_and
import state

log = logging.getLogger("JARVIS")

_UA = {"User-Agent": "JARVIS/2.0"}
_EPIC = "https://store-site-backend-static.ak.epicgames.com/freeGamesPromotions"
_SHARK = "https://www.cheapshark.com/api/1.0"
_STEAM = "https://store.steampowered.com/api/appdetails"
WATCH_FILE = data("game_sales.json")
_lock = threading.Lock()
# A key shop is nearly always 10–20% off: only a real cut there counts as a sale.
_SHOP_SALE = 25


# ── Epic's free games ─────────────────────────────────────────────────────────
def _when(iso: str) -> datetime.datetime:
    return datetime.datetime.fromisoformat(iso.replace("Z", "+00:00")).astimezone()


def _free_window(element: dict, key: str) -> tuple | None:
    """(start, end) of a 100%-off promotion. discountPercentage is what you still pay: 0 = free."""
    for block in (element.get("promotions") or {}).get(key) or []:
        for o in block.get("promotionalOffers") or []:
            if (o.get("discountSetting") or {}).get("discountPercentage") == 0 and o.get("startDate") and o.get("endDate"):
                return _when(o["startDate"]), _when(o["endDate"])
    return None


def free_games(feed: dict, now: datetime.datetime) -> tuple:
    """([(title, until)] free right now, [(title, from)] coming next)."""
    current, coming = [], []
    for e in feed["data"]["Catalog"]["searchStore"]["elements"]:
        w = _free_window(e, "promotionalOffers")
        if w and w[0] <= now < w[1]:
            current.append((e["title"], w[1]))
            continue
        w = _free_window(e, "upcomingPromotionalOffers")
        if w and w[0] > now:
            coming.append((e["title"], w[0]))
    return sorted(current, key=lambda x: x[1]), sorted(coming, key=lambda x: x[1])


def _day(d: datetime.datetime, now: datetime.datetime) -> str:
    days = (d.date() - now.date()).days
    clock = d.strftime("%I:%M %p").lstrip("0").replace(":00", "")
    if days <= 1:
        return f"{'today' if days <= 0 else 'tomorrow'} at {clock}"
    return f"{d:%A} at {clock}" if days < 7 else f"{d:%B} {d.day}"


def handle_free_games() -> None:
    try:
        r = requests.get(_EPIC, headers=_UA, timeout=12, params={
            "locale": "en-US", "country": HOME_COUNTRY, "allowCountries": HOME_COUNTRY})
        r.raise_for_status()
        now = datetime.datetime.now().astimezone()
        current, coming = free_games(r.json(), now)
    except Exception as e:
        log.warning(f"Epic free games failed: {type(e).__name__}: {e}")
        speak("I couldn't reach the Epic store.")
        return
    if current:
        text = f"Free on Epic now: {join_and([t for t, _ in current])}, until {_day(current[0][1], now)}."
    else:
        text = "Nothing's free on Epic right now."
    named = [(t, d) for t, d in coming if not t.lower().startswith("mystery game")]
    if named:
        text += f" Next up: {join_and([t for t, _ in named])}, {_day(named[0][1], now)}."
    elif coming:
        text += f" The next one is a mystery until {_day(coming[0][1], now)}."
    show_or_say(text, {
        "title": "FREE GAMES", "subtitle": "EPIC GAMES STORE", "text": text,
        "rows": [[t, {"t": f"until {_day(d, now)}", "color": "green"}] for t, d in current]
                + [[t, {"t": f"from {_day(d, now)}", "color": "dim"}] for t, d in coming]})


# ── Finding a game and its price ──────────────────────────────────────────────
_NUMBERS = {w: str(i) for i, w in enumerate(
    "one two three four five six seven eight nine ten".split(), 1)}
_NUMBERS |= {r: str(i) for i, r in enumerate("ii iii iv v vi vii viii ix x".split(), 2)}


def _key(title: str) -> str:
    """"Hades II" and "hades two" compare equal."""
    words = re.sub(r"[^a-z0-9 ]", " ", re.sub(r"['’™®]", "", title.lower().replace("&", " and "))).split()
    return " ".join(_NUMBERS.get(w, w) for w in words if w != "the")


def pick_game(said: str, found: list) -> dict | None:
    """The search result that is the game you named — never a lookalike or its soundtrack."""
    want = _key(said)
    best, score = None, 0.0
    for g in found:
        have = _key(g["external"])
        s = difflib.SequenceMatcher(None, want, have).ratio()
        if have == want:
            s = 2.0
        elif have.startswith(want + " "):            # "witcher 3" → "witcher 3 wild hunt"
            s = max(s, 0.9)
        if re.findall(r"\d+", want) != re.findall(r"\d+", have):
            s -= 0.3                                 # Portal is not Portal 2
        if s > score:
            best, score = g, s
    return best if score >= 0.72 else None


def _search(said: str) -> dict | None:
    # CheapShark knows titles by their spelling: try "hades 2" as "hades ii" too
    tries = [said]
    roman = {v: k for k, v in _NUMBERS.items() if k in "ii iii iv v vi vii viii ix x".split()}
    alt = " ".join(roman.get(_NUMBERS.get(w, w), w) for w in said.split())
    if alt != said:
        tries.append(alt)
    found = []
    for t in tries:
        r = requests.get(f"{_SHARK}/games", params={"title": t, "limit": 30}, headers=_UA, timeout=12)
        r.raise_for_status()
        found += r.json()
    return pick_game(said, found)


def _title(g: dict) -> str:
    """The shop's title, said nicely: no double spaces, no "ELDEN RING"."""
    t = " ".join(re.sub(r"[™®]", "", g["external"]).split())
    return t.title() if t.isupper() and len(t) > 5 else t


def _money(amount: float, currency: str = "") -> str:
    return f"${amount:.2f}" + (" US" if currency == "USD" else "")


def price_of(game: dict) -> dict:
    """{"shop", "now", "was", "off" (percent), "currency"} for a watched/looked-up game."""
    app = game.get("steamAppID")
    if app:
        r = requests.get(_STEAM, params={"appids": app, "cc": HOME_COUNTRY.lower(), "filters": "price_overview"},
                         headers=_UA, timeout=12)
        r.raise_for_status()
        entry = (r.json() or {}).get(str(app)) or {}
        p = entry.get("data") or {}
        p = p.get("price_overview") if isinstance(p, dict) else None      # [] when it has no price
        if p:
            return {"shop": "Steam", "now": p["final"] / 100, "was": p["initial"] / 100,
                    "off": p["discount_percent"], "currency": p["currency"]}
    r = requests.get(f"{_SHARK}/games", params={"id": game["gameID"]}, headers=_UA, timeout=12)
    r.raise_for_status()
    deals = (r.json() or {}).get("deals") or []
    if not deals:
        raise LookupError("no price")
    d = min(deals, key=lambda x: float(x["price"]))
    off = round(float(d["savings"]))
    return {"shop": _shop(d["storeID"]), "now": float(d["price"]), "was": float(d["retailPrice"]),
            "off": off if off >= _SHOP_SALE else 0, "currency": "USD"}


_shops: dict = {}


def _shop(store_id: str) -> str:
    if not _shops:
        try:
            r = requests.get(f"{_SHARK}/stores", headers=_UA, timeout=12)
            _shops.update({s["storeID"]: s["storeName"] for s in r.json()})
        except Exception as e:
            log.debug(f"Shop names failed: {e}")
    return _shops.get(store_id, "another store")


def _sale_text(title: str, p: dict) -> str:
    was = _money(p["was"]).split(" ")[0]
    return f"{title} is {p['off']}% off on {p['shop']}: {_money(p['now'], p['currency'])}, down from {was}."


# ── The watch list ────────────────────────────────────────────────────────────
def _load() -> list:
    try:
        with open(WATCH_FILE, encoding="utf-8") as f:
            got = json.load(f)
        return got if isinstance(got, list) else []
    except (OSError, ValueError):
        return []


def _save(games: list) -> None:
    write_atomic(WATCH_FILE, json.dumps(games))


def handle_game_sale(action: str, name: str | None = None) -> None:
    if action == "list":
        names = [g["title"] for g in _load()]
        speak(f"I'm watching {join_and(names)} for a sale." if names else "I'm not watching any games for a sale.")
        return
    if action == "stop":
        with _lock:
            games = _load()
            if not games:
                speak("I'm not watching any games.")
                return
            hit = pick_game(name, [{**g, "external": g["title"]} for g in games]) if name else None
            if name and not hit:
                speak(f"I wasn't watching {name}.")
                return
            _save([g for g in games if hit and g["gameID"] != hit["gameID"]])
        speak(f"I've stopped watching {hit['title']}." if hit else "I've stopped watching for sales.")
        return
    try:
        g = _search(name)
        if not g:
            speak(f"I couldn't find a game called {name}.")
            return
        p = price_of(g)
    except LookupError:
        p = None
    except Exception as e:
        log.warning(f"Game price lookup failed: {type(e).__name__}: {e}")
        speak("I couldn't reach the game stores.")
        return
    title = _title(g)
    if p and p["off"]:
        text = _sale_text(title, p)
        show_or_say(text if action == "check" else f"It's on sale already. {text}", {
            "title": title.upper()[:34], "subtitle": p["shop"].upper(), "big": _money(p["now"], p["currency"]),
            "caption": f"{p['off']}% off, was {_money(p['was'])}", "text": text})
        return
    now = f"It's {_money(p['now'], p['currency'])} on {p['shop']}" if p else "I can't see a price yet"
    if action == "check":
        speak(f"{title} isn't on sale. {now}. Say tell me when {title} goes on sale, and I'll watch it."
              if p else f"I can't see a price for {title}.")
        return
    with _lock:
        games = [x for x in _load() if x["gameID"] != g["gameID"]]
        games.append({"gameID": g["gameID"], "steamAppID": g.get("steamAppID"), "title": title,
                      "added": time.time()})
        _save(games)
    speak(f"I'll tell you when {title} goes on sale. {now}.")


def check_sales() -> list:
    """Look up every watched game. Returns [(game, line to say)] for the ones on sale."""
    out = []
    for g in _load():
        try:
            p = price_of(g)
        except Exception as e:
            log.info(f"Sale check for {g['title']} failed: {type(e).__name__}: {e}")
            continue
        if p["off"]:
            out.append((g, _sale_text(g["title"], p)))
        time.sleep(1)                                # be polite to the free APIs
    return out


def announce_sales(found: list) -> None:
    """Say each sale once and stop watching that game."""
    for g, line in found:
        with _lock:
            games = _load()
            if not any(x["gameID"] == g["gameID"] for x in games):
                continue                             # you stopped watching it meanwhile
            _save([x for x in games if x["gameID"] != g["gameID"]])
        log.info(f"Sale: {line}")
        if not state.say_or_hold(line):
            state.notify("On sale", line)
            speak(line)


def _watch_loop() -> None:
    from handlers.screentime import _idle_seconds    # lazy
    time.sleep(120)                                  # after the startup chatter
    checked = 0.0
    while True:
        try:
            # Nobody at the PC: look later, so the alert isn't spoken to an empty room.
            if _load() and time.time() - checked > DEAL_CHECK_HOURS * 3600 and _idle_seconds() < 600:
                checked = time.time()
                announce_sales(check_sales())
        except Exception as e:
            log.warning(f"Sale watch failed: {type(e).__name__}: {e}")
        time.sleep(300)


def start_deal_watch() -> None:
    threading.Thread(target=_watch_loop, daemon=True, name="deal-watch").start()
