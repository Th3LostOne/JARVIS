"""Racing: the race setup ("racing mode" / iRacing starting) and live iRacing info.

Setup (config.RACE_*): open missing companion apps, party mode on (so spotter
chatter isn't taken as a follow-up), Discord quieter, racing playlist if nothing
is playing. Everything changed is remembered and put back when the sim closes
or you say "close racing mode".

Telemetry: iRacing's shared-memory feed via pyirsdk (local, no network). While
the sim runs a sampler records fuel at every lap line, so "how much fuel" can
say how many laps it's good for.
"""
import logging
import statistics
import threading
import time

import state
from config import (
    APP_MAP, RACE_AUTO_SETUP, RACE_COMPANIONS, RACE_DISCORD_VOLUME, RACE_PARTY_MODE,
    RACE_PLAYLIST,
)
from tts import speak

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


def setup_active() -> bool:
    return _setup is not None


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
