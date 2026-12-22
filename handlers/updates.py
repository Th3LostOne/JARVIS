"""App updates through winget: "check for updates", "update my apps" → "do it".

Nothing is installed without a spoken yes (state.pending_action). Packages in
config.WINGET_SKIP (Python, the py launcher — JARVIS runs on them) are never
upgraded here. Each package is upgraded on its own, so one failure doesn't stop
the rest; some installers still show a Windows admin prompt.
"""
import logging
import re
import subprocess
import threading
import time

import state
from config import WINGET_SKIP
from logging_config import _NO_WINDOW
from tts import speak

log = logging.getLogger("JARVIS")

_CONFIRM_SECS = 120
_COMMON = ["--accept-source-agreements", "--disable-interactivity"]


def _winget(args: list, timeout: int) -> str:
    r = subprocess.run(["winget", *args, *_COMMON], capture_output=True, timeout=timeout,
                       creationflags=_NO_WINDOW)
    return r.stdout.decode("utf-8", "replace")


def parse_upgrades(out: str) -> list:
    """winget's table → [{'name', 'id', 'current', 'available'}]. Columns are found
    from the header line, since names contain spaces."""
    lines = [ln.rstrip() for ln in re.split(r"[\r\n]+", out)]
    hdr = next((i for i, ln in enumerate(lines)
                if re.search(r"\bName\b", ln) and re.search(r"\bId\b", ln) and "Available" in ln), None)
    if hdr is None:
        return []
    h = lines[hdr]
    h = h[h.index("Name"):]                           # drop the progress-spinner junk before it
    cols = [h.index("Id"), h.index("Version"), h.index("Available")]
    src = h.find("Source")
    pkgs = []
    for ln in lines[hdr + 1:]:
        if not ln.strip() or set(ln.strip()) <= {"-"}:
            if pkgs and not ln.strip():
                break                                  # end of the first table
            continue
        if re.match(r"^\d+ upgrades? available", ln.strip()):
            break
        if len(ln) <= cols[2]:
            continue
        name = ln[:cols[0]].strip()
        pid = ln[cols[0]:cols[1]].strip()
        cur = ln[cols[1]:cols[2]].strip()
        avail = (ln[cols[2]:src] if src > 0 else ln[cols[2]:]).strip()
        if pid and " " not in pid:
            pkgs.append({"name": name.rstrip("…"), "id": pid, "current": cur, "available": avail})
    return pkgs


def _skipped(pkg: dict) -> bool:
    return any(pkg["id"].startswith(s) for s in WINGET_SKIP)


def list_upgrades() -> list:
    return parse_upgrades(_winget(["upgrade"], timeout=90))


def _short(name: str) -> str:
    """'Malwarebytes version 5.4.3.221' → 'Malwarebytes'; 'Wireshark 4.6.3 x64' → 'Wireshark'."""
    n = re.sub(r"\s+(?:version\s+)?v?\d[\w.\-]*.*$", "", name, flags=re.I)
    n = re.sub(r"\s*\(x\d\d\)|\s+x\d\d$", "", n).strip(" -")
    return n or name


def handle_app_updates(action: str = "check") -> None:
    speak("Checking for app updates. This takes a few seconds.")
    try:
        pkgs = list_upgrades()
    except FileNotFoundError:
        speak("winget isn't installed. It comes with App Installer from the Microsoft Store.")
        return
    except subprocess.TimeoutExpired:
        speak("winget took too long to answer. Try again in a minute.")
        return
    todo = [p for p in pkgs if not _skipped(p)]
    held = len(pkgs) - len(todo)
    log.info(f"winget: {len(pkgs)} upgrades, {held} skipped: {[p['id'] for p in pkgs]}")
    if not todo:
        speak("Everything's up to date." + (f" I left {held} Python package{'s' * (held != 1)} alone."
                                            if held else ""))
        return
    names = list(dict.fromkeys(_short(p["name"]) for p in todo))
    listed = ", ".join(names[:6]) + (f", and {len(names) - 6} more" if len(names) > 6 else "")
    n = len(todo)
    note = f" I'll skip {held} Python update{'s' * (held != 1)}, since I run on Python." if held else ""
    state.pending_action = {"kind": "app_updates", "data": todo, "at": time.time()}
    speak(f"{n} app{'s have' if n != 1 else ' has'} updates: {listed}.{note} Want me to update them?")


def run_pending_updates(pkgs: list) -> None:
    def _run():
        ok, failed = [], []
        for p in pkgs:
            try:
                out = _winget(["upgrade", "--id", p["id"], "--exact", "--silent",
                               "--accept-package-agreements"], timeout=900)
                (ok if re.search(r"Successfully installed|No newer package|"
                                 r"No available upgrade", out, re.I) else failed).append(p)
                log.info(f"winget upgrade {p['id']}: {out.strip().splitlines()[-1] if out.strip() else '?'}")
            except Exception as e:
                failed.append(p)
                log.warning(f"winget upgrade {p['id']} failed: {type(e).__name__}: {e}")
        msg = f"Updates done. {len(ok)} of {len(pkgs)} updated."
        if failed:
            msg += " These didn't: " + ", ".join(_short(p["name"]) for p in failed[:5]) + "."
        if not state.say_or_hold(msg):
            speak(msg)
    speak(f"Updating {len(pkgs)} app{'s' * (len(pkgs) != 1)} in the background. "
          "Some may ask for admin permission.")
    threading.Thread(target=_run, daemon=True, name="app-updates").start()


def handle_confirm(yes: bool) -> bool:
    """Answer a pending action. False when nothing was waiting."""
    act = state.pending_action
    if not act or time.time() - act["at"] > _CONFIRM_SECS:
        state.pending_action = None
        return False
    state.pending_action = None
    if act["kind"] == "power":
        if not yes:
            speak("Okay, staying on.")
            return True
        from handlers import system           # lazy: handlers don't import each other at load
        {"shutdown": system.handle_shutdown, "restart": system.handle_restart,
         "sleep": system.handle_sleep}[act["data"]]()
        return True
    if act["kind"] == "close_game":
        if not yes:
            speak("Okay. It's still study time, though.")
            return True
        import game_watch                     # lazy: game_watch imports tts/state at load
        if game_watch.close_game(act["data"]):
            speak(f"Closed {act['data']}. Back to studying.")
        else:
            speak(f"Couldn't close {act['data']}. You'll have to quit it yourself.")
        return True
    if act["kind"] == "reopen":
        if not yes:
            speak("Okay, fresh start.")
            return True
        from handlers.session import reopen   # lazy
        reopen(act["data"])
        return True
    if not yes:
        speak("Okay, leaving them.")
        return True
    if act["kind"] == "app_updates":
        run_pending_updates(act["data"])
    return True
