"""Personal facts JARVIS remembers ("remember my locker code is 4512").

Stored as plain JSON in .jarvis_memory.json (gitignored, local only). Recall is
wired into the AI fallback: "what's my locker code" answers from here first and
only goes to Ollama when nothing matches.
"""
import datetime
import difflib
import json
import logging
import os
import re
import threading

from config import BASE_DIR
from tts import speak

log = logging.getLogger("JARVIS")

_FILE = os.path.join(BASE_DIR, ".jarvis_memory.json")
_lock = threading.Lock()


def _norm(key: str) -> str:
    key = re.sub(r"[^a-z0-9' ]+", " ", key.lower())
    key = re.sub(r"^(?:the|my)\s+", "", key.strip())
    return re.sub(r"\s+", " ", key).strip()


def _load() -> dict:
    try:
        with open(_FILE, encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _save(data: dict) -> None:
    tmp = _FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    os.replace(tmp, _FILE)


def _find(data: dict, key: str) -> str | None:
    k = _norm(key)
    if k in data:
        return k
    close = difflib.get_close_matches(k, list(data), n=1, cutoff=0.8)
    return close[0] if close else None


def recall(key: str) -> tuple | None:
    """(stored key, value) or None."""
    with _lock:
        data = _load()
    k = _find(data, key)
    return (k, data[k]) if k else None


def _verb(key: str) -> str:
    return "are" if key.endswith("s") and not key.endswith(("ss", "'s")) else "is"


def handle_remember_fact(key: str, value: str) -> None:
    k, v = _norm(key), value.strip().rstrip(".")
    if not k or not v:
        speak("What should I remember?")
        return
    with _lock:
        data = _load()
        old = data.get(k)
        data[k] = v
        _save(data)
    speak(f"Updated. Your {k} {_verb(k)} {v}." if old and old != v else f"Got it. Your {k} {_verb(k)} {v}.")
    log.info(f"Memory: stored '{k}'")


def handle_recall_fact(key: str) -> bool:
    """Speaks the fact and returns True, or returns False so the caller can fall back."""
    hit = recall(key)
    if not hit:
        return False
    k, v = hit
    speak(f"Your {k} {_verb(k)} {v}.")
    log.info(f"Memory: recalled '{k}'")
    return True


def handle_forget_fact(key: str | None) -> None:
    with _lock:
        data = _load()
        if key in (None, "everything"):
            n = len(data)
            _save({})
            speak(f"Forgotten. I've cleared {n} thing{'s' * (n != 1)}." if n else "There was nothing to forget.")
            return
        k = _find(data, key)
        if not k:
            speak(f"I don't have anything saved for {_norm(key)}.")
            return
        del data[k]
        _save(data)
    speak(f"Forgotten your {k}.")
    log.info(f"Memory: forgot '{k}'")


def handle_list_facts() -> None:
    with _lock:
        data = _load()
    if not data:
        speak("Nothing yet. Tell me, for example: remember my locker code is 4512.")
        return
    keys = list(data)
    listed = ", ".join(keys[:8]) + (f", and {len(keys) - 8} more" if len(keys) > 8 else "")
    speak(f"I remember {len(keys)} thing{'s' * (len(keys) != 1)} about you: your {listed}. Ask me for any of them.")


_RECALL_RX = re.compile(r"(?:what(?:'s|\s+is|\s+are|\s+was|\s+were)|tell\s+me|remind\s+me\s+(?:of|what))\s+"
                        r"my\s+(.+?)(?:\s+(?:is|are|was))?(?:\s+again)?")


def recall_from_question(text: str) -> bool:
    """For the AI fallback: answer 'what's my X' from memory if X is stored."""
    t = text.strip(" ?.")
    m = _UNTIL_RX.fullmatch(t)
    if m and handle_days_until_fact(m.group(1)):
        return True
    m = _RECALL_RX.fullmatch(t)
    return bool(m) and handle_recall_fact(m.group(1))


_MONTHS = {m.lower(): i for i, m in enumerate(
    ["January", "February", "March", "April", "May", "June", "July", "August",
     "September", "October", "November", "December"], 1)}
_MONTHS.update({k[:3]: v for k, v in list(_MONTHS.items())})
_MONTHS["sept"] = 9


def parse_day(value: str) -> tuple | None:
    """'june 4th' / '4 june' / 'june 4, 1990' / '06/04' → (month, day)."""
    v = value.lower().replace(",", " ")
    m = re.search(r"\b([a-z]+)\.?\s+(\d{1,2})(?:st|nd|rd|th)?\b", v)
    if m and m.group(1) in _MONTHS:
        return _MONTHS[m.group(1)], int(m.group(2))
    m = re.search(r"\b(\d{1,2})(?:st|nd|rd|th)?\s+(?:of\s+)?([a-z]+)\b", v)
    if m and m.group(2) in _MONTHS:
        return _MONTHS[m.group(2)], int(m.group(1))
    m = re.fullmatch(r"\s*(\d{4})-(\d{1,2})-(\d{1,2})\s*", v)
    if m:
        return int(m.group(2)), int(m.group(3))
    return None


def handle_days_until_fact(key: str) -> bool:
    """'how many days until my birthday' → countdown if a date-like fact is saved."""
    hit = recall(key)
    if not hit:
        return False
    k, v = hit
    md = parse_day(v)
    if not md:
        speak(f"Your {k} is {v}, but I can't read that as a date.")
        return True
    today = datetime.date.today()
    try:
        d = datetime.date(today.year, *md)
        if d < today:
            d = datetime.date(today.year + 1, *md)
    except ValueError:                     # Feb 29 in a non-leap year
        d = datetime.date(today.year if datetime.date(today.year, 3, 1) > today else today.year + 1, 3, 1)
    days = (d - today).days
    suffix = "th" if 10 <= d.day % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(d.day % 10, "th")
    when = ("today!" if days == 0 else "tomorrow!" if days == 1 else
            f"in {days} days, on {d:%A}." if days < 7 else f"in {days} days, on {d:%A}, {d:%B} {d.day}{suffix}.")
    speak(f"Your {k} is {when}")
    return True


_UNTIL_RX = re.compile(r"(?:how\s+(?:many|long)\s+(?:days\s+)?(?:is\s+it\s+)?(?:until|till|til|before)|when(?:'s|\s+is)"
                       r"|what\s+(?:day|date)\s+is)"
                       r"\s+my\s+(.+?)")
