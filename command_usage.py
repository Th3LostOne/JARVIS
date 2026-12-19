"""Which Command Center commands you use — for the HUD's ★ FREQUENT list.

Each command JARVIS runs is matched to its command_catalog entry; the catalog phrase gets a
use count and its recent use times (%LOCALAPPDATA%\\JARVIS\\command_usage.json). What you
actually said is never stored. Ranking mixes how often and how recently ("frecency"): a use
counts half as much after USAGE_HALF_LIFE_DAYS.

Imports only paths + command_catalog, so the standalone HUD (hud_app.py) can read it too.
"""
import json
import os
import re
import threading
import time

import command_catalog
from paths import data

USAGE_FILE = data("command_usage.json")
USAGE_HALF_LIFE_DAYS = 14
_KEEP_TIMES = 25                       # recent use times kept per command
# Not worth a shortcut: the fallback, yes/no, stop, and the Command Center itself.
_SKIP = {"ai", "confirm", "abort", "card", "hud", "quiz", "send_pending"}
_STOP = {"the", "a", "an", "my", "to", "on", "in", "of", "for", "and", "is", "it", "me", "what's",
         "whats", "what", "this", "that", "please", "jarvis"}
_lock = threading.Lock()


def _words(text: str) -> set:
    text = re.sub(r"\[[^\]]+\]", " ", text.lower())        # slots match anything
    return {w for w in re.findall(r"[a-z0-9']+", text) if w not in _STOP}


def entry_for(intent: str, heard: str) -> str | None:
    """The catalog phrase a command belongs to: among the entries for its intent, the one
    sharing the most words with what was said (the first listed on a tie)."""
    if not intent or intent in _SKIP:
        return None
    rows = [phrase for *_, phrase, _, i in command_catalog.iter_commands() if i == intent]
    if len(rows) <= 1:
        return rows[0] if rows else None
    hw = _words(heard)
    return max(rows, key=lambda p: (len(hw & _words(p)), -rows.index(p)))


def load() -> dict:
    try:
        with open(USAGE_FILE, encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def record(intent: str, heard: str, now: float | None = None) -> str | None:
    """Count one use of the command `heard` (parsed as `intent`). Returns the catalog phrase."""
    phrase = entry_for(intent, heard)
    if not phrase:
        return None
    now = time.time() if now is None else now
    with _lock:
        d = load()
        e = d.get(phrase) or {}
        e["n"] = int(e.get("n", 0)) + 1
        e["times"] = (list(e.get("times") or []) + [round(now)])[-_KEEP_TIMES:]
        d[phrase] = e
        try:
            tmp = USAGE_FILE + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(d, f)
            os.replace(tmp, USAGE_FILE)
        except OSError:
            pass
    return phrase


def top(n: int = 8, usage: dict | None = None, now: float | None = None) -> list:
    """[(phrase, count, last_used_epoch)] best first — only phrases still in the catalog."""
    usage = load() if usage is None else usage
    now = time.time() if now is None else now
    known = {phrase for *_, phrase, _, _ in command_catalog.iter_commands()}
    half = USAGE_HALF_LIFE_DAYS * 86400
    ranked = []
    for phrase, e in usage.items():
        times = [float(t) for t in (e.get("times") or [])]
        if phrase not in known or not times:
            continue
        score = sum(0.5 ** (max(0.0, now - t) / half) for t in times)
        ranked.append((score, max(times), phrase, int(e.get("n", len(times)))))
    ranked.sort(reverse=True)
    return [(phrase, count, last) for _, last, phrase, count in ranked[:n]]


def ago(epoch: float, now: float | None = None) -> str:
    s = max(0, (time.time() if now is None else now) - epoch)
    if s < 90:
        return "just now"
    if s < 3600:
        return f"{int(s // 60)} min ago"
    if s < 86400:
        return f"{int(s // 3600)} h ago"
    days = int(s // 86400)
    return "yesterday" if days == 1 else f"{days} days ago"
