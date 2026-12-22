"""Racing: the race setup ("racing mode" / iRacing starting) and live iRacing info.

Setup (config.RACE_*): open missing companion apps, party mode on (so spotter
chatter isn't taken as a follow-up), Discord quieter, racing playlist if nothing
is playing. Everything changed is remembered and put back when the sim closes
or you say "close racing mode".

Telemetry: iRacing's shared-memory feed via pyirsdk (local, no network). While
the sim runs a sampler records fuel at every lap line, so "how much fuel" can
say how many laps it's good for.
"""
import datetime
import json
import logging
import re
import statistics
import threading
import time

import state
from config import (
    APP_MAP, RACE_AUTO_SETUP, RACE_COMPANIONS, RACE_DISCORD_VOLUME, RACE_PARTY_MODE,
    RACE_PLAYLIST,
)
from paths import data, write_atomic
from tts import speak, show_or_say

log = logging.getLogger("JARVIS")

_setup_lock = threading.Lock()
_setup: dict | None = None      # what apply_setup changed, for restore_setup()


# ── Race setup ────────────────────────────────────────────────────────────────
def _discord_sessions() -> list:
    from handlers.media import _app_sessions      # lazy: handlers don't import each other at load
    return _app_sessions("discord")


def _spotify():
    try:
        from handlers.media import _get_spotify_client
        return _get_spotify_client()
    except Exception:
        return None


def apply_setup(launch_companions: bool = False) -> None:
    """Idempotent: a second call while already set up does nothing."""
    global _setup
    with _setup_lock:
        if _setup is not None:
            return
        _setup = {"party": state.party_mode, "discord": [], "music": False}
    changed = []

    if launch_companions:
        from handlers.apps import _exe_for, _is_running
        import os
        for app in RACE_COMPANIONS:
            path = APP_MAP.get(app)
            if path and not _is_running(_exe_for(app)):
                try:
                    os.startfile(path)
                    changed.append(f"opened {app}")
                except OSError as e:
                    log.warning(f"Race setup: couldn't open {app}: {e}")

    if RACE_PARTY_MODE and not state.party_mode:
        state.set_party_mode(True)
        changed.append("party mode on")

    if RACE_DISCORD_VOLUME is not None:
        try:
            for s in _discord_sessions():
                vol = s.SimpleAudioVolume
                _setup["discord"].append((s, vol.GetMasterVolume()))
                vol.SetMasterVolume(RACE_DISCORD_VOLUME / 100, None)
            if _setup["discord"]:
                changed.append(f"Discord at {RACE_DISCORD_VOLUME} percent")
        except Exception as e:
            log.warning(f"Race setup: Discord volume: {e}")

    if RACE_PLAYLIST:
        sp = _spotify()
        try:
            from handlers.media import _spotify_needs_reauth
            if sp and _spotify_needs_reauth(sp):
                sp = None                      # never pop an approval page mid-race
            playing = bool(sp and (sp.current_playback() or {}).get("is_playing"))
        except Exception:
            playing = True                     # can't tell — don't start music over something
        if sp and not playing:
            from handlers.media import handle_spotify_play
            handle_spotify_play("playlist", RACE_PLAYLIST, "shuffle")
            _setup["music"] = True

    log.info(f"🏁 Race setup applied: {', '.join(changed) or 'nothing to change'}"
             f"{' + playlist' if _setup['music'] else ''}.")


def restore_setup() -> bool:
    """Undo apply_setup(). True if there was something to undo."""
    global _setup
    with _setup_lock:
        saved, _setup = _setup, None
    if saved is None:
        return False
    for s, vol in saved["discord"]:
        try:
            s.SimpleAudioVolume.SetMasterVolume(vol, None)
        except Exception:
            pass                               # Discord restarted — its new session is at its own level
    if not saved["party"] and state.party_mode:
        try:
            import presence
            in_call = presence.in_discord_call()
        except Exception:
            in_call = False
        if not in_call:
            state.set_party_mode(False)
    if saved["music"]:
        sp = _spotify()
        try:
            if sp:
                sp.pause_playback()
        except Exception:
            pass
    log.info("🏁 Race setup restored.")
    return True


def on_sim_start() -> None:
    if RACE_AUTO_SETUP:
        threading.Thread(target=apply_setup, kwargs={"launch_companions": True},
                         daemon=True, name="race-setup").start()
    _sampler.start()


def on_sim_stop() -> None:
    _sampler.stop()
    restore_setup()


# ── iRacing telemetry ─────────────────────────────────────────────────────────
class _Telemetry:
    def __init__(self):
        self.lock = threading.Lock()
        self.ir = None
        self.fuel_per_lap: list = []         # litres used on each recent lap
        self._last_lap = None
        self._lap_fuel = None
        self._stop = threading.Event()
        self._thread = None
        self._stats_at = 0.0

    def connect(self) -> bool:
        with self.lock:
            try:
                import irsdk
            except ImportError:
                return False
            if self.ir is None:
                self.ir = irsdk.IRSDK()
            if not (self.ir.is_initialized and self.ir.is_connected):
                try:
                    self.ir.shutdown()
                except Exception:
                    pass
                if not self.ir.startup():
                    return False
            return bool(self.ir.is_connected)

    def get(self, key, default=None):
        with self.lock:
            try:
                v = self.ir[key] if self.ir else None
            except Exception:
                v = None
        return default if v is None else v

    # Sampler: one reading a second, fuel noted at each lap line.
    def start(self) -> None:
        if self._thread and self._thread.is_alive():
            return
        self._stop.clear()
        self.fuel_per_lap, self._last_lap, self._lap_fuel = [], None, None
        self._thread = threading.Thread(target=self._run, daemon=True, name="iracing-telemetry")
        self._thread.start()

    def stop(self) -> None:
        self._stop.set()

    def _run(self) -> None:
        while not self._stop.is_set():
            try:
                if self.connect():
                    self._sample()
            except Exception as e:
                log.debug(f"Telemetry sample failed: {e}")
            self._stop.wait(1)
        with self.lock:
            if self.ir:
                try:
                    self.ir.shutdown()
                except Exception:
                    pass
            self.ir = None

    def _sample(self) -> None:
        if time.time() - self._stats_at > 10:
            self._stats_at = time.time()
            note_stats(self.get)
        lap, fuel = self.get("LapCompleted"), self.get("FuelLevel")
        if lap is None or fuel is None:
            return
        if self._lap_fuel is not None and fuel > self._lap_fuel + 0.5:
            self._lap_fuel = fuel                      # refuelled in the pits — restart the lap
        if self._last_lap is not None and lap == self._last_lap + 1 and self._lap_fuel is not None:
            used = self._lap_fuel - fuel
            if used > 0.05:
                self.fuel_per_lap = (self.fuel_per_lap + [used])[-5:]
        if lap != self._last_lap:
            self._last_lap, self._lap_fuel = lap, fuel


_sampler = _Telemetry()


def fuel_per_lap() -> float | None:
    """Litres per lap from recent laps (outliers — pit laps, cautions — dropped)."""
    laps = _sampler.fuel_per_lap
    if laps:
        med = statistics.median(laps)
        good = [x for x in laps if 0.6 * med <= x <= 1.5 * med]
        return sum(good) / len(good)
    burn = _sampler.get("FuelUsePerHour")           # kg/h
    lap_t = _sampler.get("LapLastLapTime")
    if burn and lap_t and lap_t > 0:
        return burn / 0.75 * lap_t / 3600           # petrol ≈ 0.75 kg per litre
    return None


def _lap_str(secs: float) -> str:
    m, s = divmod(secs, 60)
    return f"{int(m)}:{s:04.1f}" if m else f"{s:.1f} seconds"


def _driver_name(idx: int) -> str | None:
    info = _sampler.get("DriverInfo") or {}
    for d in info.get("Drivers", []):
        if d.get("CarIdx") == idx:
            name = str(d.get("UserName", "")).strip()
            return name.split()[0] if name else None   # first name is enough by voice
    return None


def _session_type() -> str:
    try:
        sess = _sampler.get("SessionInfo")["Sessions"][_sampler.get("SessionNum")]
        return str(sess.get("SessionType", ""))
    except Exception:
        return ""


def _me() -> int | None:
    idx = _sampler.get("PlayerCarIdx")
    if idx is None:
        idx = (_sampler.get("DriverInfo") or {}).get("DriverCarIdx")
    return idx


def _gap(direction: str) -> str:
    me = _me()
    pos = _sampler.get("CarIdxPosition") or []
    f2 = _sampler.get("CarIdxF2Time") or []
    if me is None or me >= len(pos) or not pos[me]:
        return "You don't have a position yet."
    my_pos = pos[me]
    if direction == "leader":
        if my_pos == 1:
            return "You're leading."
        other_pos = 1
    else:
        other_pos = my_pos - 1 if direction == "ahead" else my_pos + 1
    if other_pos < 1:
        return "Nobody ahead. You're leading."
    other = next((i for i, p in enumerate(pos) if p == other_pos), None)
    if other is None or other >= len(f2):
        return "Nobody behind you." if direction == "behind" else "I can't see that car."
    gap = abs(f2[me] - f2[other])
    who = _driver_name(other) or f"P{other_pos}"
    kind = "" if _session_type().lower() == "race" else " on best laps"
    where = {"ahead": "ahead", "behind": "behind", "leader": "the leader"}[direction]
    if direction == "leader":
        return f"{gap:.1f} seconds to {who}, the leader{kind}."
    return f"{gap:.1f} seconds to {who} {where}{kind}."


def handle_race_info(what: str) -> None:
    if not _sampler.connect():
        try:
            import irsdk  # noqa: F401
        except ImportError:
            speak("The iRacing data library isn't installed. Run pip install pyirsdk.")
            return
        speak("iRacing isn't running.")
        return
    if not _sampler._thread or not _sampler._thread.is_alive():
        _sampler.start()                              # asked before game watch noticed the sim
    try:
        if what == "position":
            pos = _sampler.get("PlayerCarPosition") or 0
            cls = _sampler.get("PlayerCarClassPosition") or 0
            if not pos:
                speak("You don't have a position yet.")
            elif cls and cls != pos:
                speak(f"P{pos} overall, P{cls} in class.")
            else:
                speak(f"P{pos}.")
        elif what == "fuel":
            fuel = _sampler.get("FuelLevel")
            if fuel is None:
                speak("I can't read your fuel.")
                return
            per = fuel_per_lap()
            if per:
                speak(f"{fuel:.1f} litres. About {fuel / per:.1f} laps at {per:.2f} a lap.")
            else:
                speak(f"{fuel:.1f} litres. I'll know how many laps that is after a full lap.")
        elif what in ("ahead", "behind", "leader"):
            speak(_gap(what))
        elif what == "last_lap":
            t = _sampler.get("LapLastLapTime") or 0
            speak(f"Last lap: {_lap_str(t)}." if t > 0 else "No lap time yet.")
        elif what == "best_lap":
            t = _sampler.get("LapBestLapTime") or 0
            speak(f"Best lap: {_lap_str(t)}." if t > 0 else "No lap time yet.")
        elif what == "laps_left":
            laps = _sampler.get("SessionLapsRemainEx")
            if laps is not None and 0 <= laps < 30000:
                speak(f"{laps} lap{'s' * (laps != 1)} to go.")
            else:
                _speak_time_left()
        elif what == "time_left":
            _speak_time_left()
        elif what == "incidents":
            inc = _sampler.get("PlayerCarMyIncidentCount") or 0
            limit = ""
            try:
                lim = str(_sampler.get("WeekendInfo")["WeekendOptions"]["IncidentLimit"])
                if lim.isdigit():
                    limit = f" of {lim}"
            except Exception:
                pass
            speak(f"{inc}x{limit}.")
        log.info(f"Race info: {what}")
    except Exception as e:
        log.warning(f"Race info {what} failed: {type(e).__name__}: {e}")
        speak("I couldn't read that from iRacing.")


def _speak_time_left() -> None:
    secs = _sampler.get("SessionTimeRemain")
    if secs is None or secs < 0 or secs > 86400:
        speak("This session has no time limit.")
        return
    m, s = divmod(int(secs), 60)
    h, m = divmod(m, 60)
    speak(f"{h} hour{'s' * (h != 1)} {m} minutes left." if h else
          f"{m} minute{'s' * (m != 1)} {s} seconds left." if m else f"{s} seconds left.")


def handle_race_setup(on: bool) -> None:
    """Voice: "racing mode" runs apply_setup after the apps; "close racing mode" restores."""
    if on:
        threading.Thread(target=apply_setup, daemon=True, name="race-setup").start()
    else:
        restore_setup()


# ── iRating, safety rating and race results ───────────────────────────────────
# iRacing's web API needs an OAuth client, and iRacing has paused giving those out. The sim's
# own feed has your rating and licence though, so they're saved whenever you drive, and
# race results are kept from now on (RACES_KEPT).
STATS_FILE = data("iracing_stats.json")
RACES_KEPT = 50
_CHECKERED = 5                       # SessionState: 5 = checkered flag, 6 = cool down


def _stats() -> dict:
    try:
        with open(STATS_FILE, encoding="utf-8") as f:
            st = json.load(f)
        return st if isinstance(st, dict) else {}
    except (OSError, ValueError):
        return {}


def note_stats(get) -> None:
    """Save your rating, licence and (once the flag falls) race result. `get` reads the sim's feed."""
    info, week = get("DriverInfo") or {}, get("WeekendInfo") or {}
    me = info.get("DriverCarIdx")
    mine = next((d for d in info.get("Drivers") or [] if d.get("CarIdx") == me), None)
    if me is None or not mine:
        return
    st = _stats()
    before = json.dumps(st, sort_keys=True)
    cat = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", str(week.get("Category") or "Road")).lower()
    rating, lic = int(mine.get("IRating") or 0), str(mine.get("LicString") or "").strip()
    if rating > 1:                                   # 0/1 = offline or not rated yet
        old = st.setdefault("ratings", {}).get(cat, {})
        new = {"irating": rating, "licence": lic}
        if {k: old.get(k) for k in new} != new:
            st["ratings"][cat] = {**new, "was": old.get("irating"), "at": time.time()}
        st["last"] = cat
    race = _race_result(get, me, week)
    if race:
        st["races"] = ([r for r in st.get("races", []) if r["id"] != race["id"]] + [race])[-RACES_KEPT:]
    if json.dumps(st, sort_keys=True) != before:
        write_atomic(STATS_FILE, json.dumps(st))


def _race_result(get, me: int, week: dict) -> dict | None:
    num = get("SessionNum")
    sessions = (get("SessionInfo") or {}).get("Sessions") or []
    if num is None or num >= len(sessions) or (get("SessionState") or 0) < _CHECKERED:
        return None
    sess = sessions[num]
    if str(sess.get("SessionType", "")).lower() != "race":
        return None
    res = next((p for p in sess.get("ResultsPositions") or [] if p.get("CarIdx") == me), None)
    if not res:
        return None
    track = str(week.get("TrackDisplayName") or "")
    return {"id": f"{week.get('SubSessionID') or time.strftime('%Y-%m-%d')}/{track}/{num}", "track": track,
            "pos": res.get("Position"), "of": len(sess["ResultsPositions"]), "inc": res.get("Incidents"),
            "best": res.get("FastestTime"), "at": time.time()}


def handle_race_stats(what: str) -> None:
    st = _stats()
    if what == "results":
        races = st.get("races") or []
        if not races:
            speak("I haven't saved a race yet. I keep each result from now on, while I'm running.")
            return
        r = races[-1]
        when = datetime.date.fromtimestamp(r["at"])
        days = (datetime.date.today() - when).days
        day = "today" if days == 0 else "yesterday" if days == 1 else f"on {when:%A}" if days < 7 else f"on {when:%B} {when.day}"
        text = f"Your last race was {day} at {r['track']}: P{r['pos']} of {r['of']}"
        text += f", with {r['inc']} incident point{'s' * (r['inc'] != 1)}." if r.get("inc") is not None else "."
        show_or_say(text, {"title": "RACE RESULTS", "subtitle": "SAVED BY JARVIS", "text": text, "rows": [
            [x["track"], f"P{x['pos']}/{x['of']}", f"{x['inc']}x" if x.get("inc") is not None else ""]
            for x in reversed(races[-10:])], "cols": [[0.0, "w"], [0.8, "e"], [1.0, "e"]]})
        return
    cat = st.get("last")
    r = (st.get("ratings") or {}).get(cat)
    if not r:
        speak("I haven't seen your iRacing ratings yet. I'll pick them up next time you join a session.")
        return
    if what == "irating":
        change = r["irating"] - r["was"] if r.get("was") else 0
        text = f"Your {cat} iRating was {r['irating']:,} when you last joined a session"
        text += f", {'up' if change > 0 else 'down'} {abs(change)} on the time before." if change else "."
    else:
        text = f"Your {cat} licence is {r['licence']}, from your last session." if r["licence"] else "I couldn't see your licence."
    show_or_say(text, {"title": "IRACING", "subtitle": "FROM YOUR LAST SESSION", "text": text, "rows": [
        [c.title(), v["licence"], f"{v['irating']:,}"] for c, v in st["ratings"].items()],
        "cols": [[0.0, "w"], [0.7, "e"], [1.0, "e"]]})
