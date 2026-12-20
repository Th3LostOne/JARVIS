"""Miscellaneous handlers: jokes, news, convert, define, wiki, random, clipboard, calc."""
import ast
import re
import time
import random
import logging
import datetime
import urllib.parse

import requests

from config import _UNIT_GROUPS, _CITY_TIMEZONES
from tts import speak
import state

log = logging.getLogger("JARVIS")

# ── Safe AST evaluator ────────────────────────────────────────────────────────
_SAFE_OPS = {
    ast.Add:  lambda a, b: a + b,
    ast.Sub:  lambda a, b: a - b,
    ast.Mult: lambda a, b: a * b,
    ast.Div:  lambda a, b: a / b,
    ast.Pow:  lambda a, b: a ** b,
    ast.USub: lambda a:    -a,
    ast.UAdd: lambda a:    +a,
}
_SAFE_EVAL_MAX_BASE = 1_000
_SAFE_EVAL_MAX_EXP  = 100


def _safe_eval(expr: str) -> float:
    def _eval(node):
        if isinstance(node, ast.Constant):
            if not isinstance(node.value, (int, float)):
                raise ValueError(f"Unsupported constant: {node.value}")
            return node.value
        if isinstance(node, ast.BinOp):
            op = type(node.op)
            if op not in _SAFE_OPS:
                raise ValueError(f"Unsupported operator: {op}")
            left, right = _eval(node.left), _eval(node.right)
            if op is ast.Pow and (abs(right) > _SAFE_EVAL_MAX_EXP
                                   or abs(left) > _SAFE_EVAL_MAX_BASE):
                raise ValueError("Exponent too large — refusing to compute.")
            return _SAFE_OPS[op](left, right)
        if isinstance(node, ast.UnaryOp):
            op = type(node.op)
            if op not in _SAFE_OPS:
                raise ValueError(f"Unsupported unary: {op}")
            return _SAFE_OPS[op](_eval(node.operand))
        if isinstance(node, ast.Expression):
            return _eval(node.body)
        raise ValueError(f"Unsupported node: {type(node)}")
    return _eval(ast.parse(expr, mode="eval"))


# ── Utilities ─────────────────────────────────────────────────────────────────
def _fetch_f1_headlines(max_per_feed: int = 3) -> list:
    import xml.etree.ElementTree as ET
    feeds = [
        "https://www.autosport.com/rss/f1/news/",
        "https://www.motorsport.com/rss/f1/news/",
        "https://feeds.feedburner.com/SkySportsF1",
        "https://www.racefans.net/feed/",
        "https://www.bbc.co.uk/sport/formula1/rss.xml",
    ]
    headlines = []
    for feed_url in feeds:
        try:
            r = requests.get(feed_url, timeout=5, headers={"User-Agent": "Mozilla/5.0"})
            root = ET.fromstring(r.content)
            for item in root.findall(".//item")[:max_per_feed]:
                title = item.findtext("title", "").strip()
                link  = item.findtext("link",  "").strip()
                if title and link:
                    headlines.append((title, link))
            if headlines:
                break
        except Exception as e:
            log.warning(f"F1 RSS fetch failed ({feed_url}): {e}")
    return headlines


def _fetch_headlines(max_per_feed: int = 2) -> list:
    import xml.etree.ElementTree as ET
    feeds = [
        "http://feeds.bbci.co.uk/news/rss.xml",
        "https://www.aljazeera.com/xml/rss/all.xml",
        "https://www.theguardian.com/world/rss",
        "https://feeds.npr.org/1001/rss.xml",
    ]
    headlines = []
    for feed_url in feeds:
        try:
            r = requests.get(feed_url, timeout=5, headers={"User-Agent": "Mozilla/5.0"})
            root = ET.fromstring(r.content)
            for item in root.findall(".//item")[:max_per_feed]:
                title = item.findtext("title", "").strip()
                link  = item.findtext("link",  "").strip()
                if title and link:
                    headlines.append((title, link))
        except Exception as e:
            log.warning(f"RSS fetch failed ({feed_url}): {e}")
    return headlines


def _fetch_joke() -> tuple | None:
    try:
        r = requests.get("https://official-joke-api.appspot.com/random_joke", timeout=5)
        if r.status_code == 200:
            data = r.json()
            return data.get("setup", ""), data.get("punchline", "")
    except Exception as e:
        log.warning(f"Joke API failed: {e}")
    return None


def _convert_units(value: float, from_unit: str, to_unit: str) -> tuple:
    temp_map = {
        "f": "fahrenheit", "c": "celsius", "k": "kelvin",
        "fahrenheit": "fahrenheit", "celsius": "celsius", "kelvin": "kelvin",
    }
    if from_unit in temp_map and to_unit in temp_map:
        f, t = temp_map[from_unit], temp_map[to_unit]
        if f == t:                                    return value, "temperature"
        if f == "celsius"    and t == "fahrenheit":   return value * 9/5 + 32, "temperature"
        if f == "fahrenheit" and t == "celsius":      return (value - 32) * 5/9, "temperature"
        if f == "celsius"    and t == "kelvin":       return value + 273.15, "temperature"
        if f == "kelvin"     and t == "celsius":      return value - 273.15, "temperature"
        if f == "fahrenheit" and t == "kelvin":       return (value - 32) * 5/9 + 273.15, "temperature"
        if f == "kelvin"     and t == "fahrenheit":   return (value - 273.15) * 9/5 + 32, "temperature"
    for category, table in _UNIT_GROUPS.items():
        if from_unit in table and to_unit in table:
            return value * table[from_unit] / table[to_unit], category
    return None, None


def _get_time_in_city(city: str) -> str | None:
    tz_name = _CITY_TIMEZONES.get(city.lower().strip())
    if not tz_name:
        return None
    try:
        from zoneinfo import ZoneInfo
        tz  = ZoneInfo(tz_name)
        now = datetime.datetime.now(tz)
        hour = now.strftime("%I").lstrip("0") or "12"
        return f"{hour}:{now.strftime('%M')} {now.strftime('%p')}"
    except Exception as e:
        log.warning(f"Timezone lookup error: {e}")
        return None


# ── Handlers ──────────────────────────────────────────────────────────────────
def handle_f1_news() -> None:
    from handlers.ai_handler import ask_ai
    from handlers.apps import open_in_brave
    headlines = _fetch_f1_headlines()
    if not headlines:
        speak("F1 feeds unavailable.")
        return
    titles = [title for title, _ in headlines]
    prompt = (
        "Here are the latest Formula 1 news headlines:\n"
        + "\n".join(f"- {t}" for t in titles)
        + "\n\nBriefly summarise what is happening in Formula 1 based on these in 2-3 sentences."
    )
    speak(ask_ai(prompt))
    links = [link for _, link in headlines[:2] if link.startswith("http")]
    for i, link in enumerate(links):
        open_in_brave(link, new_tab=i > 0)
    log.info(f"F1 news: {len(headlines)} headlines, {len(links)} articles opened.")


def handle_world_news() -> None:
    from handlers.ai_handler import ask_ai
    from handlers.apps import open_in_brave
    headlines = _fetch_headlines()
    if not headlines:
        speak("News feeds unavailable.")
        return
    titles = [title for title, _ in headlines]
    prompt = (
        "Here are today's top news headlines:\n"
        + "\n".join(f"- {t}" for t in titles)
        + "\n\nBriefly summarise what is going on in the world based on these in 2-3 sentences."
    )
    speak(ask_ai(prompt))
    links = [link for _, link in headlines[:2] if link.startswith("http")]
    for i, link in enumerate(links):
        open_in_brave(link, new_tab=i > 0)
    log.info(f"World news: {len(headlines)} headlines, {len(links)} articles opened.")


def handle_joke() -> None:
    from handlers.ai_handler import ask_ai
    joke = _fetch_joke()
    if joke:
        setup, punchline = joke
        speak(setup)
        time.sleep(1.5)
        speak(punchline)
    else:
        speak(ask_ai(
            "Tell me a short clever joke. One setup line, one punchline. No markdown."
        ))
    log.info("Joke delivered.")


def handle_repeat_last() -> None:
    with state.state_lock:
        last = state._last_spoken
    if last:
        speak(last)
    else:
        speak("Nothing to repeat.")


def handle_time_in(city: str) -> None:
    result = _get_time_in_city(city)
    if result:
        speak(f"It is {result} in {city.title()}.")
    else:
        speak(f"No data for {city}.")
    log.info(f"Time in {city}: {result}")


def handle_unit_convert(value: float, from_unit: str, to_unit: str) -> None:
    result, category = _convert_units(value, from_unit, to_unit)
    if result is None:
        speak(f"Can't convert {from_unit} to {to_unit}.")
    else:
        formatted = f"{result:.6f}".rstrip("0").rstrip(".")
        speak(f"{value} {from_unit} is {formatted} {to_unit}.")
    log.info(f"Unit convert: {value} {from_unit} \u2192 {to_unit} = {result}")


def handle_define(word: str) -> None:
    try:
        r = requests.get(
            f"https://api.dictionaryapi.dev/api/v2/entries/en/{urllib.parse.quote(word)}",
            timeout=5,
        )
        if r.status_code == 200:
            data     = r.json()
            meanings = data[0].get("meanings", [])
            if meanings:
                part = meanings[0].get("partOfSpeech", "")
                defn = meanings[0].get("definitions", [{}])[0].get("definition", "")
                if defn:
                    speak(f"{word.capitalize()}, {part}: {defn}")
                else:
                    speak("No clean definition found.")
            else:
                speak(f"No definition for {word}.")
        else:
            speak("Not found.")
    except Exception as e:
        speak("Dictionary unavailable.")
        log.error(f"Dictionary lookup error: {e}")
    log.info(f"Define: {word}")


def handle_wikipedia(query: str) -> None:
    from handlers.apps import open_in_brave
    try:
        search_term = urllib.parse.quote(query.replace(" ", "_"))
        r = requests.get(
            f"https://en.wikipedia.org/api/rest_v1/page/summary/{search_term}",
            timeout=5, headers={"User-Agent": "JARVIS/2.0"},
        )
        if r.status_code == 200:
            data    = r.json()
            extract = data.get("extract", "")
            if extract:
                sentences = re.split(r"(?<=[.!?])\s+", extract)
                speak(" ".join(sentences[:2]))
                page_url = data.get("content_urls", {}).get("desktop", {}).get("page", "")
                if page_url:
                    open_in_brave(page_url)
            else:
                speak("No summary available.")
        else:
            # "who is the prime minister of canada" — a role, not a page title. Wolfram knows.
            from handlers.ai_handler import ask_wolfram          # lazy — handlers don't import each other at load
            ans = ask_wolfram(f"who is {query}") or ask_wolfram(f"what is {query}")
            speak(ans or "Nothing on Wikipedia for that.")
    except Exception as e:
        speak("Wikipedia unavailable.")
        log.error(f"Wikipedia error: {e}")
    log.info(f"Wikipedia lookup: {query}")


def handle_random(kind: str, *args) -> None:
    if kind == "coin":
        result = random.choice(["Heads", "Tails"])
        speak(f"{result}.")
        log.info(f"Coin flip: {result}.")
    elif kind == "dice":
        result = random.randint(1, 6)
        speak(f"{result}.")
        log.info(f"Dice roll: {result}.")
    elif kind == "number":
        lo, hi = args[0], args[1]
        if lo > hi:
            lo, hi = hi, lo
        result = random.randint(lo, hi)
        speak(f"{result}.")
        log.info(f"Random number ({lo}-{hi}): {result}.")


def handle_clipboard_read() -> None:
    try:
        try:
            import pyperclip  # thread-safe; tkinter off the main thread is not
            content = pyperclip.paste()
        except ImportError:
            import tkinter as tk
            root = tk.Tk()
            root.withdraw()
            content = root.clipboard_get()
            root.destroy()
        if content:
            short = content[:100] + ("..." if len(content) > 100 else "")
            speak(f"{short}.")
        else:
            speak("Clipboard's empty.")
    except Exception:
        speak("Clipboard unavailable.")


_CLIP_PROMPTS = {
    "summarize": ("Summarize the following text in two or three short spoken sentences. "
                  "No lists, no markdown.\n\n"),
    "explain":   ("Explain the following in plain, simple language in a few short spoken "
                  "sentences. If it is code, say what it does. No lists, no markdown.\n\n"),
}


def handle_clipboard_ai(mode: str = "summarize") -> None:
    try:
        import pyperclip
        content = (pyperclip.paste() or "").strip()
    except Exception:
        speak("Clipboard unavailable.")
        return
    if not content:
        speak("Your clipboard's empty. Copy something first.")
        return
    if len(content) < 40 and mode == "summarize":
        speak(f"That's short enough to read. It says: {content}.")
        return
    from handlers.ai_handler import ask_ai     # lazy: keeps handlers decoupled at import
    speak("Reading it now." if mode == "summarize" else "Let me take a look.")
    state.ai_processing = True
    try:
        reply = ask_ai(_CLIP_PROMPTS[mode] + content[:6000])
    finally:
        state.ai_processing = False
    speak(reply or "I couldn't get an answer from the AI.")
    log.info(f"Clipboard {mode}: {len(content)} chars")


def handle_calculate(expr: str) -> None:
    try:
        safe_expr = re.sub(r"[^\d\s\+\-\*\/\.\(\)\^]", "", expr).replace("^", "**")
        if not safe_expr.strip():
            raise ValueError("Empty expression")
        result = _safe_eval(safe_expr)
        if isinstance(result, float):
            # "20" not "20.0"; trim long tails like 3.3333333333 for speech
            result = int(result) if result.is_integer() else round(result, 4)
        speak(f"{result}.")
        log.info(f"Calculated: {expr} = {result}")
    except Exception:
        speak("I couldn't compute that.")


# ── Percentages, tips, splitting the bill ─────────────────────────────────────
def _num(v: float) -> str:
    v = round(v, 2)
    return str(int(v)) if float(v).is_integer() else f"{v:.2f}"


def _money_words(v: float) -> str:
    """'$18', '$34.50' — edge-tts reads these as dollars and cents."""
    return f"${v:,.2f}" if round(v % 1, 2) else f"${v:,.0f}"


def handle_percent(kind: str, a: float, b: float | None = None, people: int | None = None) -> None:
    if kind == "of":
        speak(f"{_num(a)} percent of {_num(b)} is {_num(a / 100 * b)}.")
    elif kind == "tip":
        pct = a if a else 15.0
        tip = b * pct / 100
        msg = (f"A {_num(pct)} percent tip on {_money_words(b)} is {_money_words(tip)}, "
               f"so {_money_words(b + tip)} in total")
        if people and people > 1:
            msg += f", or {_money_words((b + tip) / people)} each for {people} people"
        speak(msg + ".")
    elif kind == "split":
        speak(f"{_money_words(a)} split {people} ways is {_money_words(a / people)} each.")
    elif kind == "change":                 # what percent is a of b
        speak(f"{_num(a)} is {_num(a / b * 100)} percent of {_num(b)}.")
    log.info(f"Percent: {kind} {a} {b} {people}")


# ── Moon phase (computed locally — no API) ────────────────────────────────────
_PHASES = ["new moon", "waxing crescent", "first quarter", "waxing gibbous",
           "full moon", "waning gibbous", "last quarter", "waning crescent"]
_SYNODIC = 29.530588853


def moon_age(when: datetime.datetime | None = None) -> float:
    """Days since the last new moon (reference new moon 2000-01-06 18:14 UTC)."""
    when = when or datetime.datetime.now(datetime.timezone.utc)
    ref = datetime.datetime(2000, 1, 6, 18, 14, tzinfo=datetime.timezone.utc)
    return ((when - ref).total_seconds() / 86400) % _SYNODIC


def handle_moon() -> None:
    import math
    age = moon_age()
    phase = _PHASES[int((age / _SYNODIC) * 8 + 0.5) % 8]
    lit = round((1 - math.cos(2 * math.pi * age / _SYNODIC)) / 2 * 100)
    to_full = (_SYNODIC / 2 - age) % _SYNODIC
    to_new = _SYNODIC - age
    nxt = (f"Full moon in {round(to_full)} day{'s' * (round(to_full) != 1)}." if to_full < to_new
           else f"New moon in {round(to_new)} day{'s' * (round(to_new) != 1)}.")
    if phase in ("full moon", "new moon"):
        nxt = ""
    speak(f"It's a {phase}, {lit} percent illuminated. {nxt}".strip())
    log.info(f"Moon: {phase} {lit}%")


# ── Pay maths ─────────────────────────────────────────────────────────────────
# "yearly salary at 35 an hour" → 35 × 40 h × 52 weeks. A follow-up ("how about 30
# an hour") keeps the last question's period and hours. Worked out here, not by the
# AI: it rewrote follow-ups into the first question's sum.
_WAGE_WEEKS = 52
_WAGE_DEFAULT_HOURS = 40.0
_PER_YEAR = {"year": 1, "month": 12, "week": _WAGE_WEEKS}


def _money(x: float) -> str:
    return f"${x:,.2f}" if x < 100 and round(x, 2) != int(x) else f"${x:,.0f}"


def wage(amount: float, unit: str, period: str, hours: float) -> float:
    yearly = amount * hours * _WAGE_WEEKS if unit == "hour" else amount
    if period == "hour":
        return yearly / (hours * _WAGE_WEEKS)
    if period == "day":
        return yearly / (_WAGE_WEEKS * 5)
    return yearly / _PER_YEAR[period]


def handle_wage(amount: float | None, unit: str | None, period: str | None, hours: float | None) -> None:
    last = state.last_wage or {}
    new_hours = hours is not None and period is None   # "how about 35 hours a week"
    if amount is not None and period is not None:      # a new question, not a follow-up:
        last = {}                                       # 40 h/week unless it says otherwise
    if amount is None:                          # a follow-up: the last pay again
        if not last.get("amount"):
            speak("Which pay? Say something like 35 an hour monthly.")
            return
        amount, unit = last["amount"], last["unit"]
    if period is None:
        period = last.get("period") if last.get("unit", "hour") == unit else None
        period = period or ("year" if unit == "hour" else "hour")
    if hours is None:
        hours = last.get("hours") or _WAGE_DEFAULT_HOURS     # changed hours stick for follow-ups
    if period == unit:
        period = "year" if unit == "hour" else "hour"
    state.last_wage = {"period": period, "hours": hours, "unit": unit, "amount": amount}
    per = {"hour": "an hour", "day": "a day", "week": "a week", "month": "a month", "year": "a year"}
    hrs = f"{hours:g}"
    if new_hours and unit == "hour":
        # New hours change every total: give the year and the month together.
        y, m = wage(amount, unit, "year", hours), wage(amount, unit, "month", hours)
        speak(f"{_money(amount)} an hour at {hrs} hours a week is about {_money(y)} a year, "
              f"or {_money(m)} a month.")
        return
    result = wage(amount, unit, period, hours)
    speak(f"{_money(amount)} {per[unit]} is about {_money(result)} {per[period]}, at {hrs} hours a week.")
