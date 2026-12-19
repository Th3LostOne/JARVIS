"""Game watch: notices when a game starts and stops.

While a game runs:
  * state.game_active holds its name, and JARVIS's own non-urgent announcements
    (deadline alerts) wait in state.held_messages instead of talking over it;
  * a heartbeat file (GAME_FLAG) tells timer_app.py to hold reminder pop-ups —
    a topmost window can knock a full-screen game out of focus;
  * iRacing gets the race setup and live telemetry (handlers/racing.py).
When it closes, everything held is read out in one go.

Detection: a known game process (GAME_PROCS), or Steam's RunningAppID registry
value for any installed Steam game — so new Steam games need no config.
"""
import json
import logging
import os
import threading
import time

import state
from config import GAME_PROCS, GAME_WATCH_IGNORE_APPIDS, STEAM_GAMES
from paths import data
from tts import speak

log = logging.getLogger("JARVIS")

GAME_FLAG     = data(".game_active")            # heartbeat while a game runs
HELD_REMINDER = data(".held_reminders.json")    # written by timer_app.py
_POLL         = 5                                # seconds
_END_GRACE    = 2                                # polls without the game before "closed"
IRACING       = "iRacing"


def _steam_running_game() -> str | None:
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Valve\Steam") as k:
            appid = str(winreg.QueryValueEx(k, "RunningAppID")[0])
    except OSError:
        return None
    if appid in ("0", "") or appid in GAME_WATCH_IGNORE_APPIDS:
        return None
    return next((n for n, a in STEAM_GAMES.items() if str(a) == appid), None)


def detect_game() -> str | None:
    """Display name of the running game, or None."""
    import psutil
    for p in psutil.process_iter(["name"]):
        name = (p.info.get("name") or "").lower().removesuffix(".exe")
        if name in GAME_PROCS:
            return GAME_PROCS[name]
    return _steam_running_game()


def _steam_game_dir(game: str) -> str | None:
    """Install folder of a Steam game, from its appmanifest."""
    import re
    from config import steam_libraries
    appid = STEAM_GAMES.get(game)
    if not appid:
        return None
    for lib in steam_libraries():
        apps = os.path.join(lib, "steamapps")
        try:
            with open(os.path.join(apps, f"appmanifest_{appid}.acf"),
                      encoding="utf-8", errors="replace") as f:
                m = re.search(r'"installdir"\s+"(.+?)"', f.read())
        except OSError:
            continue
        if m:
            return os.path.normcase(os.path.join(apps, "common", m.group(1)))
    return None


def close_game(game: str) -> bool:
    """Close the running game (focus mode). Asks politely first, then forces.
    True when none of its processes are left."""
    import psutil
    gdir = _steam_game_dir(game)
    procs = []
    for p in psutil.process_iter(["name", "exe"]):
        name = (p.info.get("name") or "").lower().removesuffix(".exe")
        exe = os.path.normcase(p.info.get("exe") or "")
        if GAME_PROCS.get(name) == game or (gdir and exe.startswith(gdir + os.sep)):
            procs.append(p)
    if not procs:
        return detect_game() != game
    for p in procs:
        try:
            p.terminate()
        except psutil.Error:
            pass
    _, alive = psutil.wait_procs(procs, timeout=8)
    for p in alive:
        try:
            p.kill()
        except psutil.Error:
            pass
    _, alive = psutil.wait_procs(alive, timeout=3)
    log.info(f"Focus mode: closed {game} ({len(procs)} process(es), {len(alive)} left).")
    return not alive


def _touch_flag(game: str) -> None:
    try:
        with open(GAME_FLAG, "w", encoding="utf-8") as f:
            f.write(game)
    except OSError as e:
        log.debug(f"Game flag write failed: {e}")


def _clear_flag() -> None:
    try:
        os.remove(GAME_FLAG)
    except OSError:
        pass


def _take_held_reminders() -> list:
    try:
        with open(HELD_REMINDER, encoding="utf-8") as f:
            items = json.load(f)
        os.remove(HELD_REMINDER)
        return [str(i) for i in items if str(i).strip()]
    except (OSError, ValueError):
        return []


def announce_held(game: str | None) -> None:
    msgs = [f"Reminder: {m}" for m in _take_held_reminders()] + state.held_messages
    state.held_messages = []
    if not msgs:
        return
    lead = f"While you were in {game}" if game else "While you were away"
    if len(msgs) == 1:
        speak(f"{lead}, {msgs[0]}")
    else:
        speak(f"{lead}, {len(msgs)} things. " + " ".join(
            m if m.endswith((".", "!", "?")) else m + "." for m in msgs))


def _on_start(game: str) -> None:
    state.game_active = game
    _touch_flag(game)
    log.info(f"🎮 Game started: {game} — holding reminders until it closes.")
    if state.focus_session:
        # Focus mode is for studying: no race setup, and offer to shut the game.
        state.pending_action = {"kind": "close_game", "data": game, "at": time.time()}
        speak(f"You're meant to be studying. Want me to close {game}? Say yes.")
        return
    if game == IRACING:
        from handlers import racing
        racing.on_sim_start()


def _on_stop(game: str) -> None:
    state.game_active = None
    _clear_flag()
    log.info(f"🎮 Game closed: {game}.")
    if game == IRACING:
        from handlers import racing
        racing.on_sim_stop()
    announce_held(game)


def _loop() -> None:
    current, misses = None, 0
    while True:
        try:
            game = detect_game()
            if game:
                misses = 0
                if current and game != current:     # switched games without a gap
                    _on_stop(current)
                    current = None
                if not current:
                    current = game
                    _on_start(game)
                _touch_flag(game)
            elif current:
                misses += 1
                if misses >= _END_GRACE:
                    _on_stop(current)
                    current, misses = None, 0
        except Exception as e:
            log.error(f"Game watch error: {e}", exc_info=True)
        time.sleep(_POLL)


def start() -> None:
    _clear_flag()                                   # left behind by a crash
    if os.path.exists(HELD_REMINDER):               # held when JARVIS died mid-game
        t = threading.Timer(15, announce_held, args=(None,))
        t.daemon, t.name = True, "held-notice"
        t.start()
    threading.Thread(target=_loop, daemon=True, name="game-watch").start()
