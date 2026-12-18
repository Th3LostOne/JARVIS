"""Modes = built-in SEQUENCES (config.py) + modes you make by voice.

Custom modes live in %LOCALAPPDATA%\\JARVIS\\custom_modes.json as
{"racing mode": ["iracing", "crew chief", "https://garage61.net"]} — app names
(resolved through APP_MAP at launch) and URLs. A custom mode with a built-in's
name replaces it; deleting it brings the built-in back.

The parser reads all_modes() on every command, so this keeps the file's
contents in memory and only re-reads it when its mtime changes.
"""
import json
import logging
import os
import threading

from config import SEQUENCES
from paths import data

log = logging.getLogger("JARVIS")

MODES_FILE = data("custom_modes.json")

# Names that already mean something else — "dark mode", "party mode", …
RESERVED = {"dark", "light", "night", "party", "discord", "focus", "sleep", "repair",
            "debug", "airplane", "night time", "nighttime", "conversation", "startup",
            "quiet", "silent", "screen", "voice"}

_lock = threading.Lock()
_cache: dict = {}
_mtime = None


def _load() -> dict:
    global _cache, _mtime
    try:
        m = os.path.getmtime(MODES_FILE)
    except OSError:
        _cache, _mtime = {}, None
        return _cache
    if m != _mtime:
        try:
            with open(MODES_FILE, encoding="utf-8") as f:
                raw = json.load(f)
            _cache = {str(k).lower(): [str(i) for i in v] for k, v in raw.items()
                      if isinstance(v, list)}
        except Exception as e:
            log.warning(f"custom_modes.json unreadable ({type(e).__name__}: {e}) — ignoring it.")
            _cache = {}
        _mtime = m
    return _cache


def custom_modes() -> dict:
    with _lock:
        return dict(_load())


def all_modes() -> dict:
    """{'work mode': [items…], …} — custom modes override built-ins of the same name."""
    with _lock:
        return {**SEQUENCES, **_load()}


def is_builtin(name: str) -> bool:
    return name in SEQUENCES


def save_mode(name: str, items: list) -> None:
    with _lock:
        modes = dict(_load())
        modes[name] = list(items)
        _write(modes)


def delete_mode(name: str) -> bool:
    """True if a custom mode was removed."""
    with _lock:
        modes = dict(_load())
        if name not in modes:
            return False
        del modes[name]
        _write(modes)
        return True


def _write(modes: dict) -> None:
    global _cache, _mtime
    tmp = MODES_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(modes, f, indent=2)
    os.replace(tmp, MODES_FILE)
    _cache, _mtime = modes, os.path.getmtime(MODES_FILE)


def mode_key(name: str) -> str:
    """'racing' / 'racing mode' / 'the racing mode' → 'racing mode'."""
    n = name.lower().strip()
    for pre in ("the ", "my ", "a "):
        if n.startswith(pre):
            n = n[len(pre):]
    return n if n.endswith(" mode") else f"{n} mode"
