"""Full system diagnostics ("run diagnostics") and safe self-repair ("repair jarvis").

run_diagnostics(live=True)  — inside the running JARVIS: also inspects threads,
                              stuck state flags, the TTS queue and recent errors.
run_diagnostics(live=False) — from diagnose.py / DIAGNOSE_JARVIS.bat when JARVIS
                              won't start; skips the in-process checks.

Every check reports OK / WARN / FAIL / INFO with a detail line and, for problems,
a hint. Checks that find a fixable problem register a repair, which only runs
when repair=True. Reports are written to diagnostics/ (last 20 kept).
"""
import datetime
import importlib.util
import logging
import os
import platform
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor

import requests

from config import (
    BASE_DIR, APP_NAMES, APP_MAP, _APP_MAP_READY, OLLAMA_HOST, OLLAMA_MODEL,
    OLLAMA_KEEP_ALIVE, SPOTIFY_CLIENT_ID, SPOTIFY_CLIENT_SECRET, SPOTIFY_TOKEN_CACHE,
    DISCORD_CLIENT_ID, DISCORD_TOKEN_CACHE, WOLFRAM_APP_ID, INFO_UA, _TIMER_PID,
)
import logging_config
from logging_config import _NO_WINDOW
from paths import data

log = logging.getLogger("JARVIS")

OK, WARN, FAIL, INFO = "OK", "WARN", "FAIL", "INFO"
_ICON = {OK: "✓", WARN: "!", FAIL: "✗", INFO: "·"}
REPORT_DIR = data("diagnostics")
_KEEP_REPORTS = 20

_REQUIRED_PKGS = [
    ("speech_recognition", "SpeechRecognition", "voice input"),
    ("pyaudio", "PyAudio", "microphone"),
    ("pyttsx3", "pyttsx3", "fallback voice"),
    ("edge_tts", "edge-tts", "main voice"),
    ("pygame", "pygame", "audio playback"),
    ("pystray", "pystray", "tray icon"),
    ("PIL", "Pillow", "tray icon / screenshots"),
    ("requests", "requests", "all web features"),
    ("psutil", "psutil", "system stats"),
]
_OPTIONAL_PKGS = [
    ("pycaw", "pycaw", "volume control"),
    ("comtypes", "comtypes", "volume control"),
    ("screen_brightness_control", "screen-brightness-control", "brightness"),
    ("pyperclip", "pyperclip", "clipboard"),
    ("spotipy", "spotipy", "Spotify playlists"),
    ("shazamio", "shazamio", "song recognition"),
    ("pyaudiowpatch", "PyAudioWPatch", "system-audio capture"),
    ("pypresence", "pypresence", "Discord voice join"),
    ("faster_whisper", "faster-whisper", "speech recognition on this PC"),
    ("uiautomation", "uiautomation", "WhatsApp messages by contact name"),
    ("icalendar", "icalendar", "calendar"),
    ("recurring_ical_events", "recurring-ical-events", "calendar (repeating events)"),
    ("demucs", "demucs", "anime OST vocal removal"),
    ("torch", "torch", "anime OST vocal removal"),
]
_WEB_APIS = [
    ("Open-Meteo (weather)", "https://api.open-meteo.com/v1/forecast?latitude=0&longitude=0&current=temperature_2m", None),
    ("Open-Meteo (air quality)", "https://air-quality-api.open-meteo.com/v1/air-quality?latitude=0&longitude=0&current=us_aqi", None),
    ("Frankfurter (currency)", "https://api.frankfurter.dev/v1/latest?from=USD&to=CAD", None),
    ("CoinGecko (crypto)", "https://api.coingecko.com/api/v3/ping", INFO_UA),
    ("Yahoo Finance (stocks)", "https://query1.finance.yahoo.com/v8/finance/chart/%5EGSPC?range=1d&interval=1d", INFO_UA),
    ("Jolpica (F1)", "https://api.jolpi.ca/ergast/f1/current.json?limit=1", {"User-Agent": "JARVIS/2.0"}),
    ("Cloudflare (speed test)", "https://speed.cloudflare.com/__down?bytes=1000", None),
    ("Epic (free games)", "https://store-site-backend-static.ak.epicgames.com/freeGamesPromotions?locale=en-US&country=CA&allowCountries=CA", {"User-Agent": "JARVIS/2.0"}),
    ("CheapShark (game sales)", "https://www.cheapshark.com/api/1.0/deals?pageSize=1", {"User-Agent": "JARVIS/2.0"}),
    ("LRCLIB (lyrics)", "https://lrclib.net/api/get?artist_name=Queen&track_name=Bohemian%20Rhapsody", {"User-Agent": "JARVIS/2.0"}),
    ("TVmaze (episodes)", "https://api.tvmaze.com/shows/1", {"User-Agent": "JARVIS/2.0"}),
    ("AlQuran Cloud", "https://api.alquran.cloud/v1/ayah/1:1/en.sahih", None),
    ("NVD (security holes)", "https://services.nvd.nist.gov/rest/json/cves/2.0?cveId=CVE-2021-44228", {"User-Agent": "JARVIS/2.0"}),
    ("ESPN (sports scores)", "https://site.api.espn.com/apis/site/v2/sports/hockey/nhl/scoreboard", {"User-Agent": "JARVIS/2.0"}),
    ("Nager.Date (holidays)", "https://date.nager.at/api/v3/AvailableCountries", None),
    ("MyMemory (translate)", "https://api.mymemory.translated.net/get?q=hi&langpair=en|fr", None),
    ("ipinfo (location)", "https://ipinfo.io/json", None),
    ("Dictionary", "https://api.dictionaryapi.dev/api/v2/entries/en/test", None),
    ("Wikipedia", "https://en.wikipedia.org/api/rest_v1/page/summary/Earth", {"User-Agent": "JARVIS/2.0"}),
]


# ─────────────────────────────────────────────────────────────────────────────
class Report:
    def __init__(self, live: bool, repair: bool):
        self.live, self.repair = live, repair
        self.sections: list = []          # [(title, [(status, name, detail, hint)])]
        self.fixes: list = []             # [(label, callable)] — run only in repair mode
        self.fix_results: list = []       # [(label, ok, detail)]
        self.problems: list = []          # recent log problems (live)
        self.started = time.time()
        self.elapsed = 0.0
        self._cur: list | None = None

    def section(self, title: str) -> None:
        self._cur = []
        self.sections.append((title, self._cur))

    def add(self, status: str, name: str, detail: str = "", hint: str = "") -> None:
        self._cur.append((status, name, detail, hint))

    def fix(self, label: str, fn) -> None:
        self.fixes.append((label, fn))

    def items(self):
        for _, rows in self.sections:
            yield from rows

    def count(self, status: str) -> int:
        return sum(1 for r in self.items() if r[0] == status)

    def worst(self, status: str) -> list:
        return [(n, d) for s, n, d, _ in self.items() if s == status]

    def text(self) -> str:
        W = 78
        out = [
            "JARVIS — FULL SYSTEM DIAGNOSTICS",
            f"{datetime.datetime.fromtimestamp(self.started):%Y-%m-%d %H:%M:%S}"
            f"  ·  mode: {'live (inside JARVIS)' if self.live else 'offline (JARVIS not running)'}"
            f"{'  ·  repair' if self.repair else ''}  ·  took {self.elapsed:.1f}s",
            f"Result: {self.count(OK)} OK  ·  {self.count(WARN)} warnings  ·  "
            f"{self.count(FAIL)} failures",
            "═" * W,
        ]
        for title, rows in self.sections:
            out.append(f"\n[ {title.upper()} ]")
            for status, name, detail, _ in rows:
                out.append(f"  {_ICON[status]}  {name:<30} {detail}")
        if self.problems:
            out.append("\n[ RECENT WARNINGS / ERRORS IN THIS SESSION ]")
            for ts, lvl, msg in self.problems[-25:]:
                out.append(f"  {time.strftime('%H:%M:%S', time.localtime(ts))} "
                           f"[{lvl}] {msg[:160]}")
        if self.fix_results:
            out.append("\n[ REPAIRS ]")
            for label, ok, detail in self.fix_results:
                out.append(f"  {'✓' if ok else '✗'}  {label:<30} {detail}")
        elif self.fixes and not self.repair:
            out.append("\n[ AUTO-FIXABLE ]  say “repair jarvis” to apply:")
            for label, _ in self.fixes:
                out.append(f"  ·  {label}")
        hints = [(s, n, h) for s, n, _, h in self.items() if h and s in (FAIL, WARN)]
        if hints:
            out.append("\n[ WHAT TO DO ]")
            for s, n, h in sorted(hints, key=lambda x: x[0] != FAIL):
                out.append(f"  {_ICON[s]}  {n}: {h}")
        out.append("\n" + "═" * W)
        out.append(f"Python {platform.python_version()} · {platform.platform()} · "
                   f"pid {os.getpid()}")
        return "\n".join(out) + "\n"


def _guard(rep: Report, name: str, fn) -> None:
    """A check that itself crashes is a FAIL, never a crashed diagnostic run."""
    try:
        fn(rep)
    except Exception as e:
        rep.add(FAIL, name, f"check crashed: {type(e).__name__}: {e}")


def _http_ok(url, headers=None, timeout=6) -> tuple:
    t0 = time.perf_counter()
    try:
        r = requests.get(url, headers=headers, timeout=timeout)
        ms = int((time.perf_counter() - t0) * 1000)
        return r.status_code < 400, f"HTTP {r.status_code}, {ms} ms"
    except requests.exceptions.Timeout:
        return False, f"timed out after {timeout}s"
    except Exception as e:
        return False, f"{type(e).__name__}"


# ─────────────────────────────────────────────────────────────────────────────
#  CHECKS
# ─────────────────────────────────────────────────────────────────────────────
def _check_core(rep: Report) -> None:
    rep.section("Core")
    v = sys.version_info
    rep.add(OK if (v.major, v.minor) == (3, 10) else FAIL, "Python version",
            platform.python_version(),
            "" if (v.major, v.minor) == (3, 10) else "JARVIS needs Python 3.10 — run with py -3.10")
    rep.add(INFO, "Interpreter", sys.executable)
    missing_req = []
    for mod, pkg, why in _REQUIRED_PKGS:
        if importlib.util.find_spec(mod) is None:
            missing_req.append(pkg)
            rep.add(FAIL, f"Package {pkg}", f"MISSING — needed for {why}",
                    f"py -3.10 -m pip install {pkg}")
    if not missing_req:
        rep.add(OK, "Required packages", f"all {len(_REQUIRED_PKGS)} installed")
    missing_opt = [(pkg, why) for mod, pkg, why in _OPTIONAL_PKGS
                   if importlib.util.find_spec(mod) is None]
    for pkg, why in missing_opt:
        rep.add(WARN, f"Package {pkg}", f"missing — {why} won't work",
                f"py -3.10 -m pip install {pkg}")
    if not missing_opt:
        rep.add(OK, "Optional packages", f"all {len(_OPTIONAL_PKGS)} installed")
    try:
        from importlib.metadata import version
        nv = version("numpy")
        major = int(nv.split(".")[0])
        rep.add(OK if major < 2 else FAIL, "numpy version", nv,
                "" if major < 2 else 'PyTorch 2.2 crashes on numpy 2 — py -3.10 -m pip install "numpy<2.0"')
    except Exception:
        rep.add(WARN, "numpy version", "numpy not installed")


def _check_audio(rep: Report) -> None:
    rep.section("Audio")
    # Microphone
    try:
        import pyaudio
        pa = pyaudio.PyAudio()
        try:
            n_in = sum(1 for i in range(pa.get_device_count())
                       if pa.get_device_info_by_index(i).get("maxInputChannels", 0) > 0)
            try:
                dflt = pa.get_default_input_device_info()["name"]
                rep.add(OK, "Microphone", f"{dflt}  ({n_in} input devices)")
            except IOError:
                rep.add(FAIL, "Microphone", "no default input device",
                        "Plug in / enable a mic: Settings → System → Sound → Input")
        finally:
            pa.terminate()
    except Exception as e:
        rep.add(FAIL, "Microphone", f"PyAudio error: {e}", "Reinstall PyAudio")

    # Speakers
    try:
        import comtypes
        from pycaw.pycaw import AudioUtilities
        comtypes.CoInitialize()
        dev = AudioUtilities.GetSpeakers()
        ev = dev.EndpointVolume
        vol = round(ev.GetMasterVolumeLevelScalar() * 100)
        muted = bool(ev.GetMute())
        name = getattr(dev, "FriendlyName", "default device")
        if muted:
            rep.add(WARN, "Speakers", f"{name} — MUTED ({vol}%)",
                    "You won't hear JARVIS. Say “unmute” or “repair jarvis”.")
            rep.fix("Unmute speakers", lambda: (ev.SetMute(0, None), "unmuted")[1])
        elif vol < 5:
            rep.add(WARN, "Speakers", f"{name} — volume {vol}%", "Volume is nearly zero.")
            rep.fix("Raise volume to 30%",
                    lambda: (ev.SetMasterVolumeLevelScalar(0.30, None), "volume 30%")[1])
        else:
            rep.add(OK, "Speakers", f"{name} — volume {vol}%")
    except Exception as e:
        rep.add(WARN, "Speakers", f"couldn't read output device ({type(e).__name__})")

    if rep.live:
        try:
            import pygame
            import tts
            if pygame.mixer.get_init():
                rep.add(OK, "Audio playback (pygame)", f"mixer ready {pygame.mixer.get_init()}")
            else:
                rep.add(FAIL, "Audio playback (pygame)", "mixer not initialised",
                        "JARVIS can't play its voice — “repair jarvis” re-initialises it")
                rep.fix("Re-initialise audio mixer",
                        lambda: "ok" if tts._init_pygame_mixer() else "still failing")
        except Exception as e:
            rep.add(FAIL, "Audio playback (pygame)", str(e))


def _check_voice(rep: Report) -> None:
    rep.section("Voice & network")
    t0 = time.perf_counter()
    try:
        socket.create_connection(("8.8.8.8", 53), timeout=3).close()
        rep.add(OK, "Internet", f"connected ({int((time.perf_counter() - t0) * 1000)} ms)")
    except OSError:
        rep.add(FAIL, "Internet", "no connection",
                "The voice and all live info need the internet")
        return
    try:
        socket.getaddrinfo("www.google.com", 443)
        rep.add(OK, "DNS", "resolving")
    except OSError:
        rep.add(FAIL, "DNS", "can't resolve names", "Check DNS / VPN (Proton VPN?)")
    try:
        import stt
        from config import STT_MODEL
        eng = stt.engine()
        if eng == "loading":           # run on its own, nothing has loaded the model; that's not a fault
            rep.add(INFO, "Speech recognition", f"on this PC ({STT_MODEL}), " +
                    ("still loading" if rep.live else "loaded when JARVIS runs"))
        else:
            rep.add(OK if eng == "local" else WARN, "Speech recognition",
                    f"on this PC ({STT_MODEL})" if eng == "local" else
                    f"{eng} — local model not loaded, using Google",
                    "" if eng == "local" else "pip install faster-whisper, then restart JARVIS")
    except Exception as e:
        rep.add(WARN, "Speech recognition", f"check failed ({type(e).__name__})")
    try:
        socket.getaddrinfo("speech.platform.bing.com", 443)
        rep.add(OK, "Edge TTS service", "reachable")
    except OSError:
        rep.add(WARN, "Edge TTS service", "unreachable — JARVIS will use the robotic fallback voice")

    if rep.live:
        import tts
        if not tts._tts_engine_ready.is_set():
            rep.add(WARN, "TTS engine", "still initialising")
        elif tts._USE_EDGE_TTS:
            if tts._edge_down_until > time.time():
                left = int(tts._edge_down_until - time.time())
                rep.add(WARN, "TTS engine", f"edge-tts in failure cooldown ({left}s left)",
                        "Using the fallback voice until it recovers")
                rep.fix("Reset edge-tts cooldown",
                        lambda: (setattr(tts, "_edge_down_until", 0.0), "reset")[1])
            else:
                rep.add(OK, "TTS engine", "edge-tts (neural voice)")
        else:
            rep.add(WARN, "TTS engine", "pyttsx3 fallback (edge-tts unavailable)")
        cache = data(".tts_cache")
        n = len(os.listdir(cache)) if os.path.isdir(cache) else 0
        rep.add(INFO, "TTS cache", f"{n} clips")


def _check_ai(rep: Report) -> None:
    rep.section("AI")
    from handlers.ai_handler import _ollama_is_running, _ollama_model_available, _ensure_ollama
    if not _ollama_is_running():
        rep.add(FAIL, "Ollama server", f"not running at {OLLAMA_HOST}",
                "Start it: ollama serve — or “repair jarvis”")
        rep.fix("Start Ollama", lambda: "started" if _ensure_ollama() else "failed to start")
        return
    rep.add(OK, "Ollama server", f"running at {OLLAMA_HOST}")
    if not _ollama_model_available(OLLAMA_MODEL):
        rep.add(FAIL, "Ollama model", f"'{OLLAMA_MODEL}' not pulled",
                f"ollama pull {OLLAMA_MODEL}")
        return
    rep.add(OK, "Ollama model", OLLAMA_MODEL)
    t0 = time.perf_counter()
    try:
        r = requests.post(f"{OLLAMA_HOST}/api/generate", timeout=90, json={
            "model": OLLAMA_MODEL, "prompt": "Reply with the single word OK.",
            "stream": False, "keep_alive": OLLAMA_KEEP_ALIVE, "options": {"num_predict": 4}})
        secs = time.perf_counter() - t0
        reply = (r.json().get("response") or "").strip()
        if r.status_code == 200 and reply:
            rep.add(OK if secs < 20 else WARN, "AI response test",
                    f"answered “{reply[:20]}” in {secs:.1f}s",
                    "" if secs < 20 else "Slow — model loading or GPU not used")
        else:
            rep.add(FAIL, "AI response test", f"HTTP {r.status_code}, empty reply",
                    "Restart Ollama from the tray menu")
    except requests.exceptions.Timeout:
        rep.add(FAIL, "AI response test", "no answer in 90s — Ollama is hung",
                "Tray → Restart Ollama")
    rep.add(INFO, "Wolfram|Alpha", "key set" if WOLFRAM_APP_ID else "no key (optional)")


def _check_services(rep: Report) -> None:
    rep.section("Web services")
    def probe(api):
        ok, detail = _http_ok(api[1], api[2])
        if not ok and "timed out" in detail:            # one retry: some free APIs stall at random
            ok, detail = _http_ok(api[1], api[2])
            detail += " (after a retry)" if ok else ""
        return api[0], ok, detail

    with ThreadPoolExecutor(max_workers=len(_WEB_APIS)) as pool:
        results = list(pool.map(probe, _WEB_APIS))
    for name, ok, detail in results:
        rep.add(OK if ok else WARN, name, detail,
                "" if ok else "That feature will say it's unavailable until this recovers")

    rep.section("Integrations")
    if SPOTIFY_CLIENT_ID and SPOTIFY_CLIENT_SECRET:
        if os.path.exists(SPOTIFY_TOKEN_CACHE):
            age = (time.time() - os.path.getmtime(SPOTIFY_TOKEN_CACHE)) / 86400
            rep.add(OK, "Spotify", f"credentials set, authorised (token refreshed {age:.0f}d ago)")
            try:
                from handlers.media import _get_spotify_client, _spotify_needs_reauth
                sp = _get_spotify_client()          # builds the client only, no network
                if sp is not None and _spotify_needs_reauth(sp):
                    rep.add(WARN, "Spotify playback", "not approved yet",
                            "Say “play <any song>” once and approve the Spotify page")
                elif sp is not None:
                    rep.add(OK, "Spotify playback", "approved")
            except Exception as e:
                rep.add(INFO, "Spotify playback", f"couldn't check ({type(e).__name__})")
        else:
            rep.add(WARN, "Spotify", "credentials set but never authorised",
                    "Say “set up spotify”")
    else:
        rep.add(WARN, "Spotify", "no client ID/secret in local_secrets.py",
                "Playlist saving won't work")
    try:
        from config import CALENDAR_ICS_URLS
        if CALENDAR_ICS_URLS:
            from handlers.agenda import _calendars
            n = len(_calendars())
            rep.add(OK if n == len(CALENDAR_ICS_URLS) else WARN, "Calendar",
                    f"{n}/{len(CALENDAR_ICS_URLS)} calendar link(s) readable",
                    "" if n == len(CALENDAR_ICS_URLS) else "Check CALENDAR_ICS_URL in local_secrets.py")
        else:
            rep.add(INFO, "Calendar", "not connected (optional — CALENDAR_ICS_URL)")
    except Exception as e:
        rep.add(WARN, "Calendar", f"check failed ({type(e).__name__})")
    try:
        from config import TRANSIT_API_KEY, GOOGLE_MAPS_API_KEY, BUS_HOME
        srcs = [n for n, k in (("Transit app", TRANSIT_API_KEY), ("Google Maps", GOOGLE_MAPS_API_KEY)) if k]
        if srcs and not BUS_HOME:
            rep.add(WARN, "Bus times", f"{' + '.join(srcs)} key set but no BUS_HOME",
                    "Set BUS_HOME (your stop as \"lat,lon\") in local_secrets.py")
        else:
            rep.add(OK if srcs else INFO, "Bus times",
                    f"{' + '.join(srcs)}" if srcs else "no key — opens Google Maps (optional — TRANSIT_API_KEY)")
    except Exception as e:
        rep.add(WARN, "Bus times", f"check failed ({type(e).__name__})")
    try:
        from config import WHATSAPP_CONTACTS, APP_MAP as _AM
        rep.add(OK if "whatsapp" in _AM else INFO, "WhatsApp",
                ("desktop app found" if "whatsapp" in _AM else "desktop app not found")
                + f", {len(WHATSAPP_CONTACTS)} contact(s) in local_secrets.py")
    except Exception as e:
        rep.add(WARN, "WhatsApp", f"check failed ({type(e).__name__})")
    try:
        from config import BRIGHTSPACE_ICS_URLS, CALENDAR_ICS_URLS as _CAL
        if BRIGHTSPACE_ICS_URLS:
            from handlers.agenda import _calendars
            n = len(_calendars(BRIGHTSPACE_ICS_URLS))
            rep.add(OK if n == len(BRIGHTSPACE_ICS_URLS) else WARN, "Deadlines (Brightspace)",
                    f"{n}/{len(BRIGHTSPACE_ICS_URLS)} link(s) readable",
                    "" if n == len(BRIGHTSPACE_ICS_URLS) else "Check BRIGHTSPACE_ICS_URL in local_secrets.py")
        else:
            rep.add(INFO, "Deadlines", "from calendar event titles" if _CAL else
                    "not connected (optional — BRIGHTSPACE_ICS_URL)")
    except Exception as e:
        rep.add(WARN, "Deadlines", f"check failed ({type(e).__name__})")
    try:
        import irsdk  # noqa: F401
        rep.add(OK, "iRacing telemetry", "pyirsdk installed")
    except ImportError:
        rep.add(INFO, "iRacing telemetry", "pyirsdk not installed (optional)",
                "py -3.10 -m pip install pyirsdk")
    try:
        from handlers.screen import ocr_available
        rep.add(OK if ocr_available() else WARN, "Screen reading (OCR)",
                "Windows OCR ready" if ocr_available() else "unavailable",
                "" if ocr_available() else "Run the installer (winrt OCR packages)")
    except Exception as e:
        rep.add(WARN, "Screen reading (OCR)", f"check failed ({type(e).__name__})")
    try:
        import youtube_transcript_api  # noqa: F401
        rep.add(OK, "Video summaries", "youtube-transcript-api installed")
    except ImportError:
        rep.add(INFO, "Video summaries", "youtube-transcript-api not installed — pages only")
    try:
        from handlers.layouts import _load as _layouts
        lay = _layouts()
        rep.add(OK, "Window layouts", f"{len(lay)} saved" + (f": {', '.join(lay)}" if lay else ""))
    except Exception as e:
        rep.add(WARN, "Window layouts", f"check failed ({type(e).__name__})")
    rep.add(OK if shutil.which("winget") else INFO, "App updates",
            "winget available" if shutil.which("winget") else "winget not found (App Installer)")
    try:
        import modes
        custom = modes.custom_modes()
        bad = os.path.exists(modes.MODES_FILE) and not custom and os.path.getsize(modes.MODES_FILE) > 2
        rep.add(WARN if bad else OK, "Custom modes",
                "custom_modes.json unreadable — it's being ignored" if bad else
                f"{len(custom)} custom mode(s)" + (f": {', '.join(custom)}" if custom else ""))
    except Exception as e:
        rep.add(WARN, "Custom modes", f"check failed ({type(e).__name__})")
    try:
        import offline_voice
        have = [n.title() for n in offline_voice.VOICES if offline_voice.ready(n)]
        rep.add(OK if have else INFO, "Offline voice", f"{', '.join(have)} ready, speaking with: {offline_voice.choice()}"
                if have else "none — Windows' own voice is the fallback",
                "" if have else "Say “use the George voice”")
    except Exception as e:
        rep.add(WARN, "Offline voice", f"check failed ({type(e).__name__})")
    try:
        from handlers import phone
        rep.add(INFO, "Phone reminders", "on (ntfy)" if phone.enabled() else "off — say “send reminders to my phone”")
    except Exception as e:
        rep.add(WARN, "Phone reminders", f"check failed ({type(e).__name__})")
    from config import TMDB_API_KEY
    rep.add(INFO, "Movies (TMDB)", "key set" if TMDB_API_KEY else "no TMDB_API_KEY in local_secrets.py (optional)")
    rep.add(OK if DISCORD_CLIENT_ID else WARN, "Discord",
            ("credentials set" + (", authorised" if os.path.exists(DISCORD_TOKEN_CACHE) else
                                  ", not yet authorised")) if DISCORD_CLIENT_ID
            else "no client ID in local_secrets.py")


def _check_apps(rep: Report) -> None:
    rep.section("Apps")
    if not _APP_MAP_READY.wait(timeout=15):
        rep.add(WARN, "App scan", "still running after 15s")
        return
    try:
        from config import STEAM_GAMES
        rep.add(INFO, "Steam games", f"{len(STEAM_GAMES)} installed: " + ", ".join(sorted(STEAM_GAMES))
                if STEAM_GAMES else "none found (Steam not installed?)")
    except ImportError:
        pass
    missing = [n for n in APP_NAMES if n not in APP_MAP]
    rep.add(OK if len(missing) < len(APP_NAMES) // 2 else WARN, "App discovery",
            f"{len(APP_NAMES) - len(missing)}/{len(APP_NAMES)} apps found")
    if missing:
        rep.add(INFO, "Not found", ", ".join(missing))
    for name in ("spotify", "brave", "discord"):
        if name not in APP_MAP:
            rep.add(WARN, f"{name.title()} app", "not found — features that use it may fail",
                    f"Add its path to APP_EXTRA_CANDIDATES['{name}'] in config.py")
    rep.add(INFO, "nircmd (fallback)", "present" if shutil.which("nircmd") or
            os.path.exists(os.path.join(BASE_DIR, "nircmd.exe")) else "not installed (not needed)")


def _check_runtime(rep: Report) -> None:
    rep.section("JARVIS runtime")
    import state
    import tts
    import hud_bridge
    names = {t.name: t for t in threading.enumerate()}
    for tname, what in (("listen-watchdog", "Voice listener"), ("tts-worker", "Voice output worker"),
                        ("discord-presence", "Discord call detector"), ("game-watch", "Game detector"),
                        ("clipboard-watch", "Clipboard history"), ("schedule-watch", "Scheduled commands"),
                        ("f1-watch", "F1 session alerts"), ("deal-watch", "Game sale watch"), ("prayer-watch", "Prayer reminders"), ("session-watch", "Last-session tracking"),
                        ("screen-time", "Screen time"),
                        ("message-watch", "New-message watch")):
        alive = tname in names and names[tname].is_alive()
        rep.add(OK if alive else FAIL, what, "running" if alive else "NOT RUNNING",
                "" if alive else "Say “restart jarvis” (or tray → Restart JARVIS)")
    try:
        from handlers.agenda import deadlines_configured
        if deadlines_configured():
            alive = "deadline-watch" in names and names["deadline-watch"].is_alive()
            rep.add(OK if alive else WARN, "Deadline alerts", "running" if alive else "not running",
                    "" if alive else "Say “restart jarvis”")
    except Exception:
        pass
    rep.add(INFO, "Game", f"{state.game_active} running — reminders held "
                          f"({len(state.held_messages)} waiting)" if state.game_active else "none running")
    qsize = tts._tts_queue.qsize()
    rep.add(OK if qsize < 5 else WARN, "Speech queue", f"{qsize} waiting",
            "" if qsize < 5 else "Backlog — say “stop” to flush it")
    if state.jarvis_speaking and qsize == 0 and tts._tts_queue.unfinished_tasks == 0:
        rep.add(WARN, "Speaking flag", "stuck ON with nothing queued",
                "JARVIS may ignore you — “repair jarvis” clears it")
        rep.fix("Clear stuck speaking flag",
                lambda: (setattr(state, "jarvis_speaking", False), "cleared")[1])
    else:
        rep.add(OK, "Speaking flag", "normal")
    if state.ai_processing:
        rep.add(WARN, "AI-thinking flag", "stuck ON", "Blocks new commands — “repair jarvis”")
        rep.fix("Clear stuck AI flag", lambda: (setattr(state, "ai_processing", False), "cleared")[1])
    else:
        rep.add(OK, "AI-thinking flag", "normal")
    rep.add(WARN if state.power_pending else OK, "Power action",
            f"PENDING: {state.power_pending} — say abort to cancel" if state.power_pending else "none")
    rep.add(INFO, "Party mode", "ON (follow-ups off)" if state.party_mode else "off")
    rep.add(INFO, "Conversation", "follow-up window open" if state.convo_active else "idle")
    rep.add(INFO, "Command Center", "open" if hud_bridge.hud_running() else "closed")
    if os.path.exists(hud_bridge.HUD_PID) and not hud_bridge.hud_running():
        rep.fix("Remove stale Command Center PID file",
                lambda: (os.remove(hud_bridge.HUD_PID), "removed")[1])
    try:
        import psutil
        p = psutil.Process()
        up = time.time() - p.create_time()
        rep.add(INFO, "Process", f"pid {p.pid}, {p.memory_info().rss / 2**20:.0f} MB RAM, "
                                 f"{p.num_threads()} threads, up {up / 3600:.1f} h")
    except Exception:
        pass


def _check_system(rep: Report) -> None:
    rep.section("System")
    try:
        import psutil
        cpu = psutil.cpu_percent(interval=0.5)
        ram = psutil.virtual_memory()
        rep.add(OK if cpu < 90 else WARN, "CPU", f"{cpu:.0f}%",
                "" if cpu < 90 else "CPU maxed — speech and AI will lag")
        rep.add(OK if ram.percent < 90 else WARN, "RAM",
                f"{ram.percent:.0f}% used, {ram.available / 2**30:.1f} GB free",
                "" if ram.percent < 90 else "Low memory — close something heavy")
        up = (time.time() - psutil.boot_time()) / 3600
        rep.add(INFO, "PC uptime", f"{up:.1f} h")
    except ImportError:
        rep.add(WARN, "CPU / RAM", "psutil missing")
    du = shutil.disk_usage(BASE_DIR)
    free_gb = du.free / 2**30
    rep.add(OK if free_gb > 5 else WARN if free_gb > 1 else FAIL, "Disk space",
            f"{free_gb:.1f} GB free on {os.path.splitdrive(BASE_DIR)[0] or '/'}",
            "" if free_gb > 5 else "Low disk — caches, screenshots and logs may fail to save")
    timer_alive = False
    try:
        with open(_TIMER_PID) as f:
            from hud_bridge import _pid_alive
            timer_alive = _pid_alive(int(f.read().strip()))
    except (OSError, ValueError):
        pass
    rep.add(INFO, "Timer app", "running" if timer_alive else "closed")
    try:
        import ducking
        if os.path.exists(ducking._STATE_FILE) and not ducking._ducked:
            rep.add(WARN, "App volumes", "some apps were left quieter by an interrupted reply",
                    "“repair jarvis” puts them back")
            rep.fix("Restore app volumes lowered while speaking",
                    lambda: (ducking.restore_leftovers(), "restored")[1])
        else:
            from config import DUCKING
            rep.add(OK, "Music lowering while speaking", "on" if DUCKING else "off (config.DUCKING)")
    except Exception as e:
        rep.add(INFO, "App volumes", f"couldn't check ({type(e).__name__})")
    try:
        from handlers.memory import _load
        n = len(_load())
        rep.add(INFO, "Personal memory", f"{n} fact{'s' * (n != 1)} saved")
    except Exception as e:
        rep.add(WARN, "Personal memory", f"unreadable ({type(e).__name__})",
                "Check .jarvis_memory.json is valid JSON")
    try:
        from handlers.system import autostart_enabled
        rep.add(INFO, "Starts with Windows", "yes" if autostart_enabled() else
                "no — say “start jarvis with windows”")
    except Exception:
        pass
    try:
        from handlers.system import game_bar_replay, captures_dir
        gb = game_bar_replay()
        if gb["enabled"]:
            rep.add(OK, "Game clips (clip that)", f"Game Bar keeps the last {gb['seconds']}s → "
                                                  f"{captures_dir()}")
        else:
            rep.add(WARN, "Game clips (clip that)", "Game Bar background recording is off",
                    "Settings → Gaming → Captures → turn on “Record what happened”")
    except Exception as e:
        rep.add(INFO, "Game clips", f"couldn't check ({type(e).__name__})")
    try:
        r = subprocess.run(["powercfg", "/getactivescheme"], capture_output=True, text=True,
                           timeout=5, creationflags=_NO_WINDOW)
        scheme = r.stdout.strip().split("(")[-1].rstrip(")") if r.stdout else "?"
        rep.add(INFO, "Power plan", scheme)
    except Exception:
        pass


def _running_jarvis_pids() -> list:
    """Other python processes running jarvis.py (for the standalone tool)."""
    try:
        import psutil
    except ImportError:
        return []
    pids = []
    for p in psutil.process_iter(["pid", "name", "cmdline"]):
        try:
            if (p.info["pid"] != os.getpid() and "python" in (p.info["name"] or "").lower()
                    and any(a.lower().endswith("jarvis.py") for a in (p.info["cmdline"] or []))):
                pids.append(p.info["pid"])
        except (psutil.Error, TypeError):
            continue
    return pids


def _check_health_history(rep: Report) -> None:
    rep.section("Crash history")
    ls = logging_config.last_session
    if rep.live:
        rep.add(WARN if ls == "crash" else OK, "Last shutdown",
                {"crash": "previous session CRASHED",
                 "stopped": "ended by Windows shutdown/sign-out or killed (no crash)",
                 "reboot": "PC was restarted (fine)", "clean": "clean",
                 "first": "first run"}.get(ls, ls),
                "See crash reports below / jarvis.log" if ls == "crash" else "")
    else:
        running = _running_jarvis_pids()
        if running:
            rep.add(INFO, "JARVIS process", f"running now (pid {', '.join(map(str, running))})")
        elif os.path.exists(logging_config.SESSION_FILE):
            if logging_config._crashed_since(os.path.getmtime(logging_config.SESSION_FILE)):
                rep.add(WARN, "Last shutdown", "JARVIS crashed last session",
                        "See crash reports below / jarvis.log")
            else:
                rep.add(OK, "Last shutdown",
                        "ended by Windows shutdown/sign-out or killed (no crash)")
        else:
            rep.add(OK, "Last shutdown", "clean")
    reports = []
    if os.path.isdir(logging_config.CRASH_DIR):
        reports = sorted(f for f in os.listdir(logging_config.CRASH_DIR) if f.startswith("crash_"))
    week = time.time() - 7 * 86400
    recent = [f for f in reports
              if os.path.getmtime(os.path.join(logging_config.CRASH_DIR, f)) > week]
    if recent:
        latest = os.path.join(logging_config.CRASH_DIR, recent[-1])
        try:
            with open(latest, encoding="utf-8") as f:
                lines = f.read().strip().splitlines()
            title = lines[1] if len(lines) > 1 else ""
            last_line = next((ln for ln in reversed(lines) if ln and not ln.startswith(" ")
                              and "Recent warnings" not in ln), "")
        except OSError:
            title = last_line = ""
        rep.add(WARN, "Crash reports (7 days)", f"{len(recent)} — latest {recent[-1]}",
                f"Open crash_reports\\{recent[-1]}")
        if title:
            rep.add(INFO, "Latest crash", f"{title} → {last_line[:90]}")
    else:
        rep.add(OK, "Crash reports (7 days)", f"none ({len(reports)} older)")

    if rep.live:
        hour = time.time() - 3600
        probs = [p for p in logging_config.recent_problems() if p[0] > hour]
        rep.problems = probs
        n_err = sum(1 for p in probs if p[1] in ("ERROR", "CRITICAL"))
        n_crit = sum(1 for p in probs if p[1] == "CRITICAL")
        status = FAIL if n_crit else WARN if n_err else OK
        rep.add(status, "Errors in last hour",
                f"{n_err} errors ({n_crit} critical), {len(probs) - n_err} warnings",
                "" if status == OK else "Listed under RECENT WARNINGS / ERRORS below")

    rep.section("Voice commands")
    try:
        import io
        import contextlib
        import command_catalog
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            bad = command_catalog.selftest()
        total = sum(1 for c in command_catalog.iter_commands() if c[5])
        if bad:
            fails = [ln for ln in buf.getvalue().splitlines() if ln.startswith("FAIL")]
            rep.add(FAIL, "Command routing", f"{bad}/{total} phrases route wrong",
                    "An intent_parser.py edit broke these — see list")
            for ln in fails[:8]:
                rep.add(INFO, "  misrouted", ln[5:])
        else:
            rep.add(OK, "Command routing", f"all {total} documented phrases route correctly")
    except Exception as e:
        rep.add(FAIL, "Command routing", f"parser self-test crashed: {e}",
                "intent_parser.py has an error")


# ─────────────────────────────────────────────────────────────────────────────
def run_diagnostics(live: bool = True, repair: bool = False, progress=None) -> Report:
    rep = Report(live, repair)
    steps = [("core", _check_core), ("audio", _check_audio), ("voice", _check_voice),
             ("ai", _check_ai), ("services", _check_services), ("apps", _check_apps)]
    if live:
        steps.append(("runtime", _check_runtime))
    steps += [("system", _check_system), ("history", _check_health_history)]
    for name, fn in steps:
        if progress:
            progress(name)
        _guard(rep, name, fn)
    if repair:
        for label, fn in rep.fixes:
            try:
                rep.fix_results.append((label, True, str(fn())))
            except Exception as e:
                rep.fix_results.append((label, False, f"{type(e).__name__}: {e}"))
    rep.elapsed = time.time() - rep.started
    return rep


def save_report(rep: Report) -> str:
    os.makedirs(REPORT_DIR, exist_ok=True)
    path = os.path.join(REPORT_DIR, f"diag_{datetime.datetime.now():%Y%m%d_%H%M%S}.txt")
    with open(path, "w", encoding="utf-8") as f:
        f.write(rep.text())
    old = sorted(f for f in os.listdir(REPORT_DIR) if f.startswith("diag_"))
    for name in old[:-_KEEP_REPORTS]:
        try:
            os.remove(os.path.join(REPORT_DIR, name))
        except OSError:
            pass
    return path


def spoken_summary(rep: Report) -> str:
    fails, warns = rep.worst(FAIL), rep.worst(WARN)
    msg = (f"Diagnostics complete. {rep.count(OK)} checks passed, "
           f"{len(warns)} warning{'s' if len(warns) != 1 else ''}, "
           f"{len(fails)} failure{'s' if len(fails) != 1 else ''}.")
    # Names only — details carry paths/URLs that sound awful read aloud; they're in the report.
    spoken = lambda items: ", ".join(re.sub(r"\s*\(.*?\)", "", n) for n, _ in items)  # noqa: E731
    if fails:
        msg += f" Problems: {spoken(fails[:3])}."
    elif warns:
        msg += f" Worth a look: {spoken(warns[:3])}."
    else:
        msg += " All systems nominal."
    if rep.fix_results:
        good = sum(1 for _, ok, _ in rep.fix_results if ok)
        msg += f" I applied {good} of {len(rep.fix_results)} repairs."
    elif rep.fixes and not rep.repair:
        msg += f" {len(rep.fixes)} of these I can fix — say repair jarvis."
    return msg


# ── Voice handler ─────────────────────────────────────────────────────────────
_running = threading.Lock()


def handle_diagnostics(repair: bool = False) -> None:
    from tts import speak
    if not _running.acquire(blocking=False):
        speak("Diagnostics are already running.")
        return
    try:
        speak("Running full system repair. About twenty seconds." if repair else
              "Running full system diagnostics. About twenty seconds.")
        rep = run_diagnostics(live=True, repair=repair)
        path = save_report(rep)
        log.info(f"Diagnostics: {rep.count(OK)} OK, {rep.count(WARN)} warn, "
                 f"{rep.count(FAIL)} fail → {path}")
        speak(spoken_summary(rep))
        try:
            os.startfile(path)
        except OSError:
            pass
    finally:
        _running.release()
