"""Media control, volume, audio recognition and Spotify. Discord voice is in discord_voice.py."""
import os
import re
import difflib
import sys
import wave
import ctypes
import logging
import tempfile
import shutil
import subprocess
import threading
import random
import time


from config import (
    SPOTIFY_CLIENT_ID, SPOTIFY_CLIENT_SECRET, SPOTIFY_REDIRECT_URI,
    SPOTIFY_PLAYLISTS, SPOTIFY_TOKEN_CACHE,
    WM_APPCOMMAND, APPCOMMAND_MEDIA_PLAY_PAUSE, APPCOMMAND_MEDIA_NEXTTRACK,
    APPCOMMAND_MEDIA_PREVTRACK, APPCOMMAND_MEDIA_STOP,
    APP_MAP,
)
from logging_config import _NO_WINDOW
from tts import speak, _q, _QUIPS_MEDIA, _QUIPS_VOLUME, _QUIPS_DONE
import state

log = logging.getLogger("JARVIS")


# ── Spotify window control ────────────────────────────────────────────────────
def _control_spotify(action: str) -> bool:
    try:
        output = subprocess.check_output(
            ["tasklist", "/fi", "imagename eq Spotify.exe", "/fo", "csv", "/nh"],
            text=True, creationflags=_NO_WINDOW,
        )
        pids = [int(line.split(",")[1].strip('"'))
                for line in output.strip().split("\n") if line and "Spotify.exe" in line]
    except Exception:
        return False
    if not pids:
        return False

    user32 = ctypes.windll.user32
    spotify_hwnd = None

    def _enum(hwnd, lParam):
        nonlocal spotify_hwnd
        pid = ctypes.c_ulong()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        if pid.value in pids and user32.GetWindowTextLengthW(hwnd) > 0:
            spotify_hwnd = hwnd
            return False
        return True

    WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    user32.EnumWindows(WNDENUMPROC(_enum), 0)

    if not spotify_hwnd:
        return False
    cmd = {
        "playpause": APPCOMMAND_MEDIA_PLAY_PAUSE,
        "next":      APPCOMMAND_MEDIA_NEXTTRACK,
        "prev":      APPCOMMAND_MEDIA_PREVTRACK,
        "stop":      APPCOMMAND_MEDIA_STOP,
    }.get(action, APPCOMMAND_MEDIA_PLAY_PAUSE)
    user32.SendMessageW(spotify_hwnd, WM_APPCOMMAND, 0, cmd << 16)
    return True


def pause_music() -> bool:
    """Pause the Spotify desktop app if (and only if) it is playing. True if paused.
    Music only: WM_APPCOMMAND goes to Spotify's own window, so a video in the browser,
    VLC or a game is never touched — unlike the global media key."""
    if _get_spotify_now_playing() is None:          # paused, closed, or an ad/podcast title
        return False
    if not _control_spotify("playpause"):
        return False
    log.info("Spotify paused (prayer time)")
    return True


def resume_music() -> bool:
    """Start the Spotify desktop app again if it is open and paused (pair of pause_music).
    True if it was resumed; playing already or closed → False, nothing touched."""
    if _get_spotify_now_playing() is not None:      # already playing again
        return False
    if not _control_spotify("playpause"):           # Spotify closed
        return False
    log.info("Spotify resumed (after prayer)")
    return True


def _get_spotify_now_playing() -> str | None:
    user32 = ctypes.windll.user32
    try:
        output = subprocess.check_output(
            ["tasklist", "/fi", "imagename eq Spotify.exe", "/fo", "csv", "/nh"],
            text=True, creationflags=_NO_WINDOW,
        )
        pids = {int(line.split(",")[1].strip('"'))
                for line in output.strip().split("\n") if line and "Spotify.exe" in line}
    except Exception:
        return None
    if not pids:
        return None

    result = []

    def _enum_proc(hwnd, lParam):
        pid = ctypes.c_ulong()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        if pid.value in pids:
            length = user32.GetWindowTextLengthW(hwnd)
            if length > 4:
                buf = ctypes.create_unicode_buffer(length + 1)
                user32.GetWindowTextW(hwnd, buf, length + 1)
                title = buf.value.strip()
                if " - " in title and title not in ("Spotify", "Spotify Free", "Spotify Premium"):
                    result.append(title)
        return True

    WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    user32.EnumWindows(WNDENUMPROC(_enum_proc), 0)
    return result[0] if result else None


def _get_music_from_browser() -> tuple | None:
    user32 = ctypes.windll.user32
    candidates = []

    def _enum(hwnd, lParam):
        if not user32.IsWindowVisible(hwnd):
            return True
        length = user32.GetWindowTextLengthW(hwnd)
        if length < 3:
            return True
        buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buf, length + 1)
        title = buf.value.strip()
        if title:
            candidates.append(title)
        return True

    WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    user32.EnumWindows(WNDENUMPROC(_enum), 0)

    for title in candidates:
        if title.endswith("- YouTube") or "- YouTube" in title:
            name = re.sub(r"\s*[-\u2013]\s*YouTube\s*$", "", title).strip()
            if name and name.lower() not in ("youtube", "youtube music", "home"):
                return ("YouTube", name)
        if title.endswith("- YouTube Music") or "- YouTube Music" in title:
            name = re.sub(r"\s*[-\u2013]\s*YouTube Music\s*$", "", title).strip()
            if name and name.lower() not in ("youtube music", "home", "library"):
                return ("YouTube Music", name)
        if "Spotify" in title and (" - " in title or " | " in title):
            name = re.sub(r"\s*[|]\s*Spotify.*$", "", title)
            name = re.sub(r"\s*[-\u2013]\s*Spotify.*$", "", name).strip()
            if name and name.lower() not in ("spotify", "home", "search"):
                return ("Spotify Web", name)
        if title.endswith("| Netflix") or "| Netflix" in title:
            name = re.sub(r"\s*[|]\s*Netflix\s*$", "", title).strip()
            if name and name.lower() != "netflix":
                return ("Netflix", name)
        if title.endswith("- Twitch") or "- Twitch" in title:
            name = re.sub(r"\s*[-\u2013]\s*Twitch\s*$", "", title).strip()
            if name and name.lower() not in ("twitch", "home", "browse"):
                return ("Twitch", name)
    return None


# ── System audio capture ──────────────────────────────────────────────────────
def _record_system_audio(duration: int = 6):
    try:
        import pyaudiowpatch as pyaudio
    except ImportError:
        log.warning("pyaudiowpatch not installed — run: pip install pyaudiowpatch")
        return None

    p = pyaudio.PyAudio()
    try:
        try:
            wasapi_info = p.get_host_api_info_by_type(pyaudio.paWASAPI)
        except OSError:
            log.warning("WASAPI not available on this system.")
            return None

        default_out = p.get_device_info_by_index(wasapi_info["defaultOutputDevice"])
        loopback = None

        try:
            for dev in p.get_loopback_device_info_generator():
                if default_out["name"] in dev["name"]:
                    loopback = dev
                    break
            if not loopback:
                for dev in p.get_loopback_device_info_generator():
                    loopback = dev
                    break
        except AttributeError:
            for i in range(p.get_device_count()):
                dev = p.get_device_info_by_index(i)
                if dev.get("isLoopbackDevice"):
                    if not loopback or default_out["name"] in dev["name"]:
                        loopback = dev

        if not loopback:
            log.warning("No WASAPI loopback device found.")
            return None

        ch_in  = int(loopback.get("maxInputChannels")  or 0)
        ch_out = int(loopback.get("maxOutputChannels") or 2)
        channels = max(1, min(ch_in if ch_in > 0 else ch_out, 2))
        rate  = int(loopback["defaultSampleRate"])
        chunk = 1024
        log.info(f"Loopback: '{loopback['name']}' | {channels}ch | {rate}Hz")

        stream = p.open(
            format=pyaudio.paInt16, channels=channels, rate=rate,
            input=True, input_device_index=int(loopback["index"]),
            frames_per_buffer=chunk,
        )
        frames = [stream.read(chunk, exception_on_overflow=False)
                  for _ in range(int(rate / chunk * duration))]
        stream.stop_stream()
        stream.close()
        sample_width = p.get_sample_size(pyaudio.paInt16)
        return frames, channels, rate, sample_width

    except Exception as e:
        log.error(f"System audio capture failed: {e}")
        return None
    finally:
        p.terminate()


def _recognize_with_shazam(wav_path: str) -> dict | None:
    try:
        from shazamio import Shazam
        import asyncio

        async def _run():
            return await Shazam().recognize(wav_path)

        out = asyncio.run(_run())
        if not out or not out.get("track"):
            log.info("Shazam: no match in response")
            return None

        track  = out["track"]
        title  = track.get("title", "")
        artist = track.get("subtitle", "")
        album  = ""
        for section in track.get("sections", []):
            for meta in section.get("metadata", []):
                if meta.get("title") == "Album":
                    album = meta.get("text", "")
                    break
            if album:
                break

        spotify_url = ""
        spotify_uri = ""
        for provider in track.get("hub", {}).get("providers", []):
            if provider.get("type") == "SPOTIFY":
                for action in provider.get("actions", []):
                    raw_uri = action.get("uri", "")
                    if raw_uri.startswith("spotify:track:"):
                        spotify_uri = raw_uri.strip()
                        track_id    = spotify_uri.split(":")[2]
                        spotify_url = f"https://open.spotify.com/track/{track_id}"
                        break
                break

        shazam_url = track.get("url", "") or track.get("share", {}).get("href", "")
        log.info(f"Shazam result — title: {title!r}, artist: {artist!r}, "
                 f"spotify_uri: {spotify_uri!r}")
        return {"title": title, "artist": artist, "album": album,
                "spotify": spotify_url, "spotify_uri": spotify_uri, "shazam_url": shazam_url}

    except ImportError:
        log.error("shazamio not installed. Run: pip install shazamio")
        return None
    except Exception as e:
        log.error(f"Shazam recognition error: {e}")
        return None


def _recognize_audio(duration: int = 6) -> dict | None:
    frames = channels = rate = sample_width = None
    source = None

    result = _record_system_audio(duration)
    if result:
        frames, channels, rate, sample_width = result
        source = "system audio"

    if frames is None:
        log.info("Falling back to microphone for audio capture.")
        try:
            import pyaudio
            RATE, CHUNK, CHANNELS = 44100, 1024, 1
            p = pyaudio.PyAudio()
            stream = p.open(format=pyaudio.paInt16, channels=CHANNELS, rate=RATE,
                            input=True, frames_per_buffer=CHUNK)
            frames = [stream.read(CHUNK, exception_on_overflow=False)
                      for _ in range(int(RATE / CHUNK * duration))]
            stream.stop_stream()
            stream.close()
            sample_width = p.get_sample_size(pyaudio.paInt16)
            p.terminate()
            channels, rate = CHANNELS, RATE
            source = "microphone"
        except ImportError:
            log.warning("Neither pyaudiowpatch nor pyaudio available.")
            return None
        except Exception as e:
            log.error(f"Mic capture failed: {e}")
            return None

    with tempfile.NamedTemporaryFile(suffix=".wav", delete=False) as f:
        tmp_path = f.name
    try:
        with wave.open(tmp_path, "wb") as wf:
            wf.setnchannels(channels)
            wf.setsampwidth(sample_width)
            wf.setframerate(rate)
            wf.writeframes(b"".join(frames))
    except Exception as e:
        log.error(f"WAV write error: {e}")
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        return None

    log.info(f"Sending {source} audio to Shazam ({duration}s, {rate}Hz, {channels}ch)...")
    result = _recognize_with_shazam(tmp_path)
    try:
        os.unlink(tmp_path)
    except OSError:
        pass
    return result


# ── Spotify client / playlist ─────────────────────────────────────────────────
# One login covers playlist saving and playback. Adding scopes means an existing
# token must be re-approved once — _spotify_needs_reauth() detects that so JARVIS
# can say so before the browser pops up.
_SPOTIFY_SCOPE = ("playlist-modify-public playlist-modify-private playlist-read-private "
                  "user-modify-playback-state user-read-playback-state "
                  "user-library-modify user-library-read")


def _spotify_needs_reauth(sp) -> bool:
    try:
        cached = sp.auth_manager.cache_handler.get_cached_token()
    except Exception:
        return True
    if not cached:
        return True
    return not set(_SPOTIFY_SCOPE.split()) <= set((cached.get("scope") or "").split())


def _get_spotify_client():
    if not SPOTIFY_CLIENT_ID or not SPOTIFY_CLIENT_SECRET:
        return None
    try:
        import spotipy
        from spotipy.oauth2 import SpotifyOAuth
        from spotipy.cache_handler import CacheFileHandler

        auth = SpotifyOAuth(
            client_id=SPOTIFY_CLIENT_ID,
            client_secret=SPOTIFY_CLIENT_SECRET,
            redirect_uri=SPOTIFY_REDIRECT_URI,
            scope=_SPOTIFY_SCOPE,
            cache_handler=CacheFileHandler(cache_path=SPOTIFY_TOKEN_CACHE),
            open_browser=True,
        )
        return spotipy.Spotify(auth_manager=auth)
    except ImportError:
        log.error("spotipy not installed. Run: pip install spotipy")
        return None
    except Exception as e:
        log.error(f"Spotify auth error: {e}")
        return None


def _spotify_add_track(title: str, artist: str, spotify_uri: str,
                        playlist_trigger: str) -> tuple[bool, str]:
    if not SPOTIFY_CLIENT_ID or not SPOTIFY_CLIENT_SECRET:
        return False, "credentials_missing"
    trigger = playlist_trigger.lower().strip()
    if trigger not in SPOTIFY_PLAYLISTS:
        available = _playlist_names() if SPOTIFY_PLAYLISTS else "none configured"
        return False, f"unknown_trigger:{available}"
    playlist_id = SPOTIFY_PLAYLISTS[trigger]
    sp = _get_spotify_client()
    if sp is None:
        return False, "auth_failed"
    try:
        track_uri = None
        if spotify_uri and spotify_uri.startswith("spotify:track:"):
            track_uri = spotify_uri
        if not track_uri:
            query   = f"track:{title} artist:{artist}"
            results = sp.search(q=query, type="track", limit=1)
            items   = results.get("tracks", {}).get("items", [])
            if not items:
                return False, "track_not_found"
            track_uri = items[0]["uri"]
        sp.playlist_add_items(playlist_id, [track_uri])
        log.info(f"Spotify: added '{title} \u2013 {artist}' to playlist '{trigger}' ({playlist_id})")
        return True, trigger
    except Exception as e:
        log.error(f"Spotify add track error: {e}")
        return False, str(e)


# ── Demucs vocal isolation ────────────────────────────────────────────────────
def _isolate_background_music(wav_path: str) -> str | None:
    out_dir = tempfile.mkdtemp(prefix="jarvis_demucs_")
    try:
        cmd = [
            sys.executable, "-m", "demucs",
            "--two-stems", "vocals",
            "-n", "htdemucs",
            "--out", out_dir,
            wav_path,
        ]
        log.info(f"Demucs cmd: {' '.join(cmd)}")
        proc = subprocess.run(
            cmd,
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, timeout=300, creationflags=_NO_WINDOW,
        )
        for line in (proc.stdout or "").splitlines():
            if line.strip():
                log.info(f"[demucs] {line}")
        if proc.returncode != 0:
            log.error(f"Demucs exited with code {proc.returncode}")
            return None

        track_name     = os.path.splitext(os.path.basename(wav_path))[0]
        no_vocals_path = os.path.join(out_dir, "htdemucs", track_name, "no_vocals.wav")
        if not os.path.exists(no_vocals_path):
            for root, _, files in os.walk(out_dir):
                for f in files:
                    log.info(f"[demucs] created: {os.path.join(root, f)}")
            log.error(f"no_vocals.wav not found at expected path: {no_vocals_path}")
            return None

        with tempfile.NamedTemporaryFile(suffix="_no_vocals.wav", delete=False) as f:
            bg_path = f.name
        shutil.copy2(no_vocals_path, bg_path)
        log.info(f"Background isolated \u2192 {bg_path}")
        return bg_path

    except subprocess.TimeoutExpired:
        log.error("Demucs timed out (>5 min). Try a shorter capture duration.")
        return None
    except Exception as e:
        log.error(f"Demucs error: {e}", exc_info=True)
        return None
    finally:
        shutil.rmtree(out_dir, ignore_errors=True)


# ── Handlers ──────────────────────────────────────────────────────────────────
def _spotify_running() -> bool:
    try:
        out = subprocess.check_output(["tasklist", "/fi", "imagename eq Spotify.exe", "/fo", "csv", "/nh"],
                                      text=True, creationflags=_NO_WINDOW)
        return "Spotify.exe" in out
    except Exception:
        return False


def _set_shuffle(sp, on: bool, device: str | None = None, background: bool = True,
                 tries: int = 8) -> None:
    """Spotify answers 403 "Restriction violated" to a shuffle sent right after
    start_playback — the new context isn't loaded yet. Retry until it takes."""
    def _go():
        for attempt in range(tries):
            try:
                sp.shuffle(on, device_id=device)
                if attempt:
                    log.info(f"Spotify: shuffle {'on' if on else 'off'} (after {attempt} retries).")
                return
            except Exception as e:
                retryable = getattr(e, "http_status", None) in (403, 404, 502, 503)
                if not retryable or attempt == tries - 1:
                    if tries > 1:               # tries=1 is a best-effort pre-set; quiet
                        log.warning(f"Spotify: shuffle failed: {e}")
                    return
                time.sleep(0.5 + attempt * 0.25)
    if background:
        threading.Thread(target=_go, daemon=True, name="spotify-shuffle").start()
    else:
        _go()


# ── Smart Shuffle ─────────────────────────────────────────────────────────────
# The Web API can't turn it on (shuffle is only true/false), but playback state reports
# `smart_shuffle`. The desktop app's shuffle button cycles shuffle → Smart Shuffle → off and
# its name says what the next press does ("Enable Smart Shuffle for H&C 3.0"). Spotify
# ignores UIA Invoke while in the background (tested), so focus is borrowed for a second.
# Turning it off needs no window: setting plain shuffle through the API ends Smart Shuffle.

def _spotify_window():
    """(uiautomation window, hwnd) of the Spotify desktop app, or (None, None)."""
    import psutil
    import uiautomation as auto
    pids = {p.pid for p in psutil.process_iter(["name"])
            if (p.info.get("name") or "").lower() == "spotify.exe"}
    if not pids:
        return None, None
    for w in auto.GetRootControl().GetChildren():
        if w.ProcessId in pids and w.ClassName.startswith("Chrome_WidgetWin") and w.Name:
            return w, w.NativeWindowHandle
    return None, None


def _shuffle_button(win):
    import uiautomation as auto
    for c, _ in auto.WalkControl(win, maxDepth=25):
        if c.ControlTypeName == "ButtonControl" and "shuffle" in (c.Name or "").lower():
            return c
    return None


def _smart_state(sp) -> bool | None:
    try:
        return (sp.current_playback() or {}).get("smart_shuffle")
    except Exception:
        return None


def _smart_shuffle_on(sp) -> str:
    """Turn on Smart Shuffle for what's playing. "on", "unavailable" (album/artist/song —
    Spotify only offers it for playlists and Liked Songs), "game" (won't steal focus from
    a game), "no_window" or "failed"."""
    if _smart_state(sp):
        return "on"
    if state.game_active:
        return "game"
    import uiautomation as auto
    import win32con
    import win32gui
    import winfocus
    prev = win32gui.GetForegroundWindow()
    win, hwnd = _spotify_window()
    opened = False
    if win is None:                                   # closed to the tray: show it
        try:
            os.startfile("spotify:")
        except OSError:
            return "no_window"
        for _ in range(16):
            time.sleep(0.5)
            win, hwnd = _spotify_window()
            if win is not None:
                break
        if win is None:
            return "no_window"
        opened = True
    was_min = bool(win32gui.IsIconic(hwnd))
    result = "failed"
    try:
        with winfocus.borrowed(hwnd, give_back=False) as ok:
            if not ok:
                return "failed"
            for _ in range(3):
                b = _shuffle_button(win)
                name = (b.Name or "").lower() if b else ""
                if name.startswith("disable smart shuffle"):
                    result = "on"
                    break
                if name.startswith("disable shuffle"):     # the next press would turn shuffle off
                    result = "unavailable"
                    break
                if not (name.startswith("enable smart shuffle") or name.startswith("enable shuffle")):
                    break
                inv = b.GetPattern(auto.PatternId.InvokePattern)
                if not inv:
                    break
                inv.Invoke()
                time.sleep(0.6)
    finally:
        try:
            if opened or was_min:                          # put it back where it was
                win32gui.ShowWindow(hwnd, win32con.SW_SHOWMINNOACTIVE)
            if prev and prev != hwnd and win32gui.IsWindow(prev):
                winfocus.focus(prev)                       # back to what you were doing
        except Exception:
            pass
    if result == "on":
        for _ in range(4):                                 # confirm with Spotify itself
            st = _smart_state(sp)
            if st or st is None:
                break
            time.sleep(0.5)
        else:
            result = "failed"
    log.info(f"Spotify: Smart Shuffle → {result}")
    return result


_SMART_SAID = {
    "game": "Smart Shuffle needs a second of Spotify's window, so it's plain shuffle while you're in a game.",
    "unavailable": "Spotify only does Smart Shuffle on playlists and Liked Songs, so it's plain shuffle.",
    "no_window": "I couldn't open the Spotify app for Smart Shuffle, so it's plain shuffle.",
    "failed": "Smart Shuffle didn't switch on, so it's plain shuffle.",
}


def _liked_context(sp) -> tuple[str, dict | None]:
    """Liked Songs context + a random start, so shuffle doesn't always open on the newest like."""
    uri = f"spotify:user:{sp.me()['id']}:collection"
    try:
        total = sp.current_user_saved_tracks(limit=1).get("total") or 0
        if total > 1:
            return uri, {"position": random.randrange(total)}
    except Exception:
        pass
    return uri, None


def _play_liked_shuffled() -> bool:
    """Nothing to resume: start Liked Songs on shuffle (Web API). False if unavailable."""
    if not SPOTIFY_CLIENT_ID or not SPOTIFY_CLIENT_SECRET:
        return False
    sp = _get_spotify_client()
    if sp is None:
        return False
    try:
        device = _spotify_device(sp)
        if not device:
            return False
        uri, offset = _liked_context(sp)
        _set_shuffle(sp, True, device, background=False, tries=1)   # before: first song random too
        sp.start_playback(device_id=device, context_uri=uri, offset=offset)
        _set_shuffle(sp, True, device)                      # and after, once the context is loaded
        return True
    except Exception as e:
        log.warning(f"Spotify: couldn't start liked songs: {e}")
        return False


def handle_media(action: str) -> None:
    """play / pause only ever do that one thing — the Spotify window title says
    whether it's playing ("Artist - Song") or paused ("Spotify Premium"), so the
    toggle key is only sent when it moves the right way. play_music also starts
    something (Liked Songs, shuffled) when there's nothing to resume."""
    if action in ("play", "pause", "play_music"):
        playing = _get_spotify_now_playing() is not None
        if action == "pause":
            if not playing:
                speak("Nothing's playing.")
                return
            action = "playpause"
        elif playing:
            speak("Already playing.")
            return
        elif action == "play_music":
            # Spotify closed, or open with nothing loaded → start liked songs.
            # Open and paused on a track → just resume it.
            fresh = not _spotify_running()
            if not fresh and SPOTIFY_CLIENT_ID and SPOTIFY_CLIENT_SECRET:
                sp = _get_spotify_client()
                try:
                    fresh = sp is not None and not (sp.current_playback() or {}).get("item")
                except Exception:
                    pass
            if fresh:
                speak("Playing your liked songs.")
                if _play_liked_shuffled():
                    return
            action = "playpause"
        else:
            action = "playpause"
    speak(_q(_QUIPS_MEDIA.get(action, _QUIPS_DONE)))
    try:
        sent = _control_spotify(action)
        if sent:
            log.info(f"Spotify media command: {action}")
        else:
            spotify_path = APP_MAP.get("spotify")
            if spotify_path:
                def _launch_and_play(act=action, path=spotify_path):
                    log.info("Spotify not running — launching it.")
                    os.startfile(path)
                    for _ in range(10):
                        time.sleep(1)
                        if _control_spotify(act):
                            log.info(f"Launched Spotify and sent command: {act}")
                            return
                    log.warning("Launched Spotify but couldn't send media command after 10s.")
                threading.Thread(target=_launch_and_play, daemon=True).start()
            else:
                log.warning("Spotify not found on this system.")
    except Exception as e:
        log.error(f"Media command error: {e}")
        speak("Media command failed.")


_VOL_STEP = 0.10


def _endpoint_volume():
    """Default playback device's IAudioEndpointVolume (pycaw / Windows Core Audio).
    COM must be initialised per thread — handlers run on worker threads."""
    import comtypes
    from pycaw.pycaw import AudioUtilities
    comtypes.CoInitialize()
    return AudioUtilities.GetSpeakers().EndpointVolume


def _volume_nircmd(d: str, level: int | None) -> None:
    if d == "set":
        args = ["setsysvolume", str(int(level / 100 * 65535))]
    else:
        args = {"up": ["changesysvolume", "6553"], "down": ["changesysvolume", "-6553"],
                "mute": ["mutesysvolume", "2"], "unmute": ["mutesysvolume", "0"]}[d]
    subprocess.run(["nircmd.exe", *args], creationflags=_NO_WINDOW, check=False)


def handle_volume(d: str, level: int | None) -> None:
    try:
        ev = _endpoint_volume()
    except Exception as e:
        log.warning(f"pycaw unavailable ({e}) — falling back to nircmd.")
        ev = None
    try:
        if ev is None:
            _volume_nircmd(d, level)
            speak(f"Volume at {level}%." if d == "set" else _q(_QUIPS_VOLUME.get(d, _QUIPS_DONE)))
            return
        if d == "set" and level is not None:
            level = max(0, min(100, level))
            ev.SetMute(0, None)
            ev.SetMasterVolumeLevelScalar(level / 100, None)
            speak(f"Volume at {level}%.")
        elif d in ("mute", "unmute"):
            # "unmute" must never mute; bare "mute" toggles (say it again to undo).
            muted = False if d == "unmute" else not ev.GetMute()
            ev.SetMute(int(muted), None)
            speak("Muted." if muted else "Unmuted.")
        else:
            cur = ev.GetMasterVolumeLevelScalar()
            new = min(1.0, cur + _VOL_STEP) if d == "up" else max(0.0, cur - _VOL_STEP)
            if d == "up":
                ev.SetMute(0, None)
            ev.SetMasterVolumeLevelScalar(new, None)
            speak(_q(_QUIPS_VOLUME.get(d, _QUIPS_DONE)))
        log.info(f"Volume {d} → {round(ev.GetMasterVolumeLevelScalar() * 100)}%.")
    except FileNotFoundError:
        speak("Volume control isn't installed.")
        log.error("pycaw failed and nircmd.exe not found.")
    except Exception as e:
        speak("Volume change failed.")
        log.error(f"Volume error: {e}")


# ── Per-app volume (Windows audio sessions) ──────────────────────────────────
_APP_AUDIO_ALIASES = {
    "music": ["spotify"], "browser": ["brave", "chrome", "msedge", "firefox", "opera"],
    "youtube": ["brave", "chrome", "msedge", "firefox", "opera"],
    "netflix": ["brave", "chrome", "msedge", "firefox"], "twitch": ["brave", "chrome", "msedge", "firefox"],
    "edge": ["msedge"], "vs code": ["code"], "iracing": ["iracingsim"], "assetto corsa": ["acs", "acc"],
    "rocket league": ["rocketleague"], "league of legends": ["league of legends", "leagueclient"],
    "riot client": ["riotclient"], "steam": ["steam", "steamwebhelper"], "vlc": ["vlc"],
    "wallpaper engine": ["wallpaper"], "crew chief": ["crewchief"],
}
_GAME_PROCS = ["iracingsim", "acs", "acc", "rocketleague", "league of legends", "valorant",
               "cs2", "fortnite", "eldenring", "r5apex"]


def _app_sessions(app: str) -> list:
    import comtypes
    from pycaw.pycaw import AudioUtilities
    comtypes.CoInitialize()
    keys = (_GAME_PROCS if app in ("game", "the game")
            else _APP_AUDIO_ALIASES.get(app, [app.replace(" ", "")]))
    out = []
    for s in AudioUtilities.GetAllSessions():
        try:
            if s.Process is None:
                continue
            pname = s.Process.name().lower().removesuffix(".exe")
        except Exception:
            continue
        if any(pname.startswith(k) for k in keys):
            out.append(s)
    return out


def handle_app_volume(app: str, action: str, level: int | None = None) -> None:
    try:
        sessions = _app_sessions(app)
    except Exception as e:
        log.error(f"App volume error: {e}")
        speak("I couldn't reach the Windows mixer.")
        return
    label = "The game" if app in ("game", "the game") else app.title() if len(app) > 3 else app.upper()
    if not sessions:
        speak(f"{label} isn't playing any audio right now.")
        return
    vols = [s.SimpleAudioVolume for s in sessions]
    if action in ("mute", "unmute"):
        for v in vols:
            v.SetMute(1 if action == "mute" else 0, None)
        speak(f"{label} {'muted' if action == 'mute' else 'unmuted'}.")
    else:
        cur = max(v.GetMasterVolume() for v in vols)
        new = (level / 100 if action == "set" else
               min(1.0, cur + 0.2) if action == "up" else max(0.0, cur - 0.2))
        for v in vols:
            v.SetMasterVolume(float(new), None)
            if new > 0:
                v.SetMute(0, None)
        speak(f"{label} at {round(new * 100)} percent.")
    log.info(f"App volume: {app} {action} {level} ({len(sessions)} sessions)")


def handle_now_playing() -> None:
    track = _get_spotify_now_playing()
    if track:
        speak(f"{track}.")
        log.info(f"Now playing (Spotify): {track}")
    else:
        browser = _get_music_from_browser()
        if browser:
            source, name = browser
            speak(f"{name}.")
            log.info(f"Now playing ({source}): {name}")
        else:
            speak("Nothing detected.")


def handle_identify_music() -> None:
    from handlers.apps import open_in_brave
    speak("Sampling.")
    log.info("Music recognition: capturing system audio...")
    result = _recognize_audio(duration=6)
    if result and result.get("title"):
        with state.state_lock:
            state._last_identified_song = result
        title  = result["title"]
        artist = result["artist"]
        album  = result.get("album", "")
        speak(f"That's {title} by {artist}"
              f"{', from ' + album if album else ''}.")
        query = f"{title} {artist}".replace(" ", "+")
        yt_music_url = f"https://music.youtube.com/search?q={query}"
        if result.get("spotify"):
            open_in_brave(result["spotify"])
            open_in_brave(yt_music_url, new_tab=True)
        elif result.get("shazam_url"):
            open_in_brave(result["shazam_url"])
            open_in_brave(yt_music_url, new_tab=True)
        else:
            open_in_brave(yt_music_url)
        log.info(f"Identified: {title} \u2013 {artist}")
    else:
        browser = _get_music_from_browser()
        if browser:
            source, name = browser
            speak(f"{name} on {source}.")
        else:
            speak("Couldn't identify that.")


def handle_anime_ost() -> None:
    from handlers.apps import open_in_brave
    import importlib.util

    missing = []
    if importlib.util.find_spec("pyaudiowpatch") is None:
        missing.append("pyaudiowpatch  \u2192  pip install pyaudiowpatch")
    if importlib.util.find_spec("demucs") is None:
        missing.append("demucs  \u2192  pip install demucs torch torchaudio")
    elif importlib.util.find_spec("torch") is None:
        missing.append("torch  \u2192  pip install torch torchaudio")
    if importlib.util.find_spec("shazamio") is None:
        missing.append("shazamio  \u2192  pip install shazamio")
    if missing:
        speak("Missing packages: " + ", ".join(m.split()[0] for m in missing) + ".")
        log.warning(f"Anime OST: missing deps: {missing}")
        return

    speak("Capturing.")
    log.info("Anime OST: capturing system audio...")
    captured = _record_system_audio(duration=10)
    if not captured:
        speak("Audio capture failed.")
        return
    frames, channels, rate, sample_width = captured

    import numpy as np
    audio_np = np.frombuffer(b"".join(frames), dtype=np.int16)
    energy = float(np.abs(audio_np).mean())
    log.info(f"Audio energy: {energy:.1f}")
    if energy < 50:
        speak("No audio detected.")
        return

    with tempfile.NamedTemporaryFile(suffix="_raw.wav", delete=False) as f:
        raw_path = f.name
    with wave.open(raw_path, "wb") as wf:
        wf.setnchannels(channels)
        wf.setsampwidth(sample_width)
        wf.setframerate(rate)
        wf.writeframes(b"".join(frames))
    log.info(f"Raw audio saved: {raw_path}")

    speak("Isolating.")
    log.info("Anime OST: running Demucs separation...")
    bg_path = _isolate_background_music(raw_path)
    try:
        os.unlink(raw_path)
    except OSError:
        pass

    if not bg_path:
        speak("Separation failed.")
        return

    log.info("Anime OST: sending isolated background to Shazam...")
    ost = _recognize_with_shazam(bg_path)
    try:
        os.unlink(bg_path)
    except OSError:
        pass

    if ost and ost.get("title"):
        with state.state_lock:
            state._last_identified_song = ost
        title  = ost["title"]
        artist = ost["artist"]
        album  = ost.get("album", "")
        speak(f"That's {title} by {artist}"
              f"{', from ' + album if album else ''}.")
        query = f"{title} {artist}".replace(" ", "+")
        yt_music_url = f"https://music.youtube.com/search?q={query}"
        if ost.get("spotify"):
            open_in_brave(ost["spotify"])
            open_in_brave(yt_music_url, new_tab=True)
        elif ost.get("shazam_url"):
            open_in_brave(ost["shazam_url"])
            open_in_brave(yt_music_url, new_tab=True)
        else:
            open_in_brave(yt_music_url)
        log.info(f"Anime OST identified: {title} \u2013 {artist}")
    else:
        speak("No match.")
        log.info("Anime OST: no match from Shazam.")


# ── Spotify playback (Premium) ────────────────────────────────────────────────
def _spotify_device(sp) -> str | None:
    """Active device, else this PC's Spotify app (launched if needed)."""
    devs = sp.devices().get("devices", [])
    if not devs and APP_MAP.get("spotify"):
        log.info("Spotify: no devices — launching the desktop app.")
        os.startfile(APP_MAP["spotify"])
        for _ in range(15):
            time.sleep(1)
            devs = sp.devices().get("devices", [])
            if devs:
                break
    if not devs:
        return None
    pick = (next((d for d in devs if d.get("is_active")), None)
            or next((d for d in devs if d.get("type") == "Computer"), None)
            or devs[0])
    return pick["id"]


_STOP = {"the", "a", "an", "by", "of", "and", "to", "my", "on", "in", "feat", "ft"}


def _query_words(text: str) -> set:
    return {w for w in re.findall(r"[a-z0-9']+", text.lower()) if w not in _STOP}


def _relevant(item: dict, words: set) -> bool:
    """At least half the query's words appear in the result's name / artists / owner."""
    if not words:
        return True
    hay = " ".join([item.get("name") or ""]
                   + [a.get("name", "") for a in item.get("artists") or []]
                   + [(item.get("owner") or {}).get("display_name") or ""]).lower()
    found = _query_words(hay)
    # Fuzzy per word: speech-to-text hears "the weeknd" as "the weekend".
    hits = sum(1 for w in words
               if w in found or any(f.startswith(w) or
                                    difflib.SequenceMatcher(None, w, f).ratio() >= 0.8
                                    for f in found))
    return hits * 2 >= len(words)


_own_cache: dict = {"at": 0.0, "items": []}


def _own_playlists(sp) -> list:
    """[(name, uri)]: SPOTIFY_PLAYLISTS names + every playlist in your library (cached 10 min)."""
    if time.time() - _own_cache["at"] > 600:
        items = []
        try:
            page = sp.current_user_playlists(limit=50)
            while page:
                items += [(pl["name"], pl["uri"]) for pl in page.get("items", []) if pl and pl.get("name")]
                page = sp.next(page) if page.get("next") and len(items) < 300 else None
        except Exception as e:
            log.warning(f"Spotify: couldn't list your playlists: {e}")
        _own_cache.update(at=time.time(), items=items)
    return [(k, f"spotify:playlist:{v}") for k, v in SPOTIFY_PLAYLISTS.items()] + _own_cache["items"]


def _sounds(text: str) -> str:
    """Rough sound-alike spelling: "high" → "hi", "hype" → "hip", "phonk" → "fonk"."""
    out = []
    for w in text.split():
        w = re.sub(r"igh", "i", w)
        w = w.replace("gh", "").replace("ph", "f").replace("ck", "k").replace("qu", "kw")
        w = w[:1] + w[1:].replace("y", "i")
        if len(w) > 3 and w.endswith("e"):
            w = w[:-1]
        out.append(re.sub(r"(.)\1+", r"\1", w))
    return " ".join(out)


def _sound_score(heard: str, name: str) -> float:
    """How alike a heard playlist name is to a real one, 0..1. Speech-to-text keeps the
    first sound and the length roughly ("high" for "hype"), so those earn a bonus."""
    a = " ".join(_query_words(heard)) or heard.lower()
    b = " ".join(_query_words(re.sub(r"[^\w\s']", " ", name))) or name.lower()
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    score = max(difflib.SequenceMatcher(None, a, b).ratio(),
                difflib.SequenceMatcher(None, _sounds(a), _sounds(b)).ratio())
    if a in b.split() or b in a.split():
        score = max(score, 0.85)
    if a[0] == b[0]:
        score += 0.1
    if abs(len(a) - len(b)) <= 1:
        score += 0.05
    return min(score, 0.99)


_NUM_WORDS = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "seven": 7,
              "eight": 8, "nine": 9, "ten": 10}


def _playlist_key(text: str) -> tuple[str, int | None]:
    """(name, version) for matching versioned playlists, heard or real:
    "H&C 3.0" / "hnc three" / "h and c three point oh" / "h n c version 3" → ("hnc", 3);
    "H&C" / "hnc" → ("hnc", None)."""
    t = text.lower().replace("&", " & ")
    t = re.sub(r"\b(\d+)\.0+\b", r"\1", t)                         # 3.0 → 3
    t = re.sub(r"\s+(?:point|dot)\s+(?:oh|o|zero|0)\b", "", t)      # three point oh → three
    words = [w for w in re.findall(r"[a-z0-9&']+", t)
             if w not in ("the", "my", "playlist", "version", "v")]
    words = [str(_NUM_WORDS[w]) if w in _NUM_WORDS else w for w in words]
    out: list = []
    i = 0
    while i < len(words):                    # letter & letter → one word: h & c, h and c, h n c
        if (i + 2 < len(words) and len(words[i]) == 1 and words[i].isalpha()
                and words[i + 1] in ("&", "and", "n") and len(words[i + 2]) == 1
                and words[i + 2].isalpha()):
            out.append(words[i] + "n" + words[i + 2])
            i += 3
        else:
            out.append(words[i])
            i += 1
    version = None
    if len(out) > 1 and out[-1].isdigit():
        version = int(out.pop())
    return " ".join(out), version


def _match_versioned(own: list, query: str) -> tuple[str, str] | None:
    """"my hnc playlist" with H&C, H&C 2.0 and H&C 3.0 → the newest (3.0);
    "hnc 2" → 2.0; "hnc 1" → the unnumbered original. (name, uri) or None."""
    base, want = _playlist_key(query)
    if not base:
        return None
    family = []
    for name, uri in own:
        b, v = _playlist_key(name)
        if b == base:
            family.append((v or 1, name, uri))
    if not family:
        return None
    if want is None:
        _, name, uri = max(family)
        return name, uri
    hit = next(((n, u) for v, n, u in family if v == want), None)
    return hit


def _match_own_playlist(sp, query: str, cutoff: float) -> dict | None:
    """Closest of your playlists to what was heard, if it scores at least cutoff and
    clearly beats the runner-up. Versioned names (H&C 3.0) are matched by name + number first."""
    own = _own_playlists(sp)
    hit = _match_versioned(own, query)
    if hit:
        log.info(f"Spotify: heard playlist {query!r}, playing your {hit[0]!r}.")
        return {"uri": hit[1], "name": f"your {hit[0]} playlist", "by": ""}
    best: dict = {}
    for name, uri in own:
        s = _sound_score(query, name)
        if s > best.get(uri, (0, ""))[0]:
            best[uri] = (s, name)
    ranked = sorted(((s, n, u) for u, (s, n) in best.items()), reverse=True)
    if not ranked or ranked[0][0] < cutoff:
        return None
    if len(ranked) > 1 and ranked[0][0] < 0.95 and ranked[0][0] - ranked[1][0] < 0.08:
        return None                                       # two equally close: don't guess
    s, name, uri = ranked[0]
    if s < 1.0:
        log.info(f"Spotify: heard playlist {query!r}, playing your {name!r} ({s:.2f}).")
    return {"uri": uri, "name": f"your {name} playlist", "by": ""}


def _spotify_find(sp, kind: str, query: str) -> dict | None:
    """Best match as {'uri', 'name', 'by', 'album_uri'} — or None."""
    if kind in ("my_playlist", "mine"):
        # "my high playlist" → your hype playlist. Never a stranger's public playlist.
        key = _normalize_playlist_name(query)
        if key in SPOTIFY_PLAYLISTS:
            return {"uri": f"spotify:playlist:{SPOTIFY_PLAYLISTS[key]}",
                    "name": f"your {key} playlist", "by": ""}
        hit = _match_own_playlist(sp, key or query, 0.45 if kind == "my_playlist" else 0.7)
        if hit or kind == "my_playlist":
            return hit
        return None
    if kind == "playlist":
        key = _normalize_playlist_name(query)
        if key in SPOTIFY_PLAYLISTS:
            return {"uri": f"spotify:playlist:{SPOTIFY_PLAYLISTS[key]}",
                    "name": f"your {key} playlist", "by": ""}
        hit = _match_own_playlist(sp, key or query, 0.75)
        if hit:
            return hit
        q = query.lower()
        try:
            for pl in sp.current_user_playlists(limit=50).get("items", []):
                if pl and q in (pl.get("name") or "").lower():
                    return {"uri": pl["uri"], "name": f"your {pl['name']} playlist", "by": ""}
        except Exception as e:
            log.warning(f"Spotify: couldn't list your playlists: {e}")
    q = query
    if kind == "track":
        by = re.fullmatch(r"(.+?)\s+by\s+(.+)", query)
        if by:
            q = f"track:{by.group(1)} artist:{by.group(2)}"
        else:
            # "play drake" — an exact artist name beats a song that happens to share it.
            arts = sp.search(q=query, type="artist", limit=1).get("artists", {}).get("items", [])
            if arts and arts[0] and arts[0]["name"].lower() == query.lower():
                return {"uri": arts[0]["uri"], "name": arts[0]["name"], "by": ""}
    elif kind == "album":
        by = re.fullmatch(r"(.+?)\s+by\s+(.+)", query)
        if by:
            q = f"album:{by.group(1)} artist:{by.group(2)}"
    # limit>1: Spotify returns null entries for some (editorial) playlists, and the
    # top hit isn't always relevant — Spotify never says "no results" to nonsense.
    items = sp.search(q=q, type=kind, limit=5).get(f"{kind}s", {}).get("items", [])
    words = _query_words(query)
    relevant = [i for i in items if i and _relevant(i, words)]
    if not relevant:
        return None
    # Originals over covers / namesakes: most popular relevant hit (playlists have
    # no popularity, so they keep Spotify's order).
    it = max(relevant, key=lambda i: i.get("popularity") or 0)
    by = ", ".join(a["name"] for a in it.get("artists", [])[:2]) if kind in ("track", "album") else ""
    if kind == "playlist":
        by = ""
    return {"uri": it["uri"], "name": it["name"], "by": by,
            "album_uri": (it.get("album") or {}).get("uri")}


def handle_spotify_play(kind: str, query: str, mode: str = "play") -> None:
    if not SPOTIFY_CLIENT_ID or not SPOTIFY_CLIENT_SECRET:
        # No API credentials: still useful — open the search in the app.
        os.startfile(f"spotify:search:{query}")
        speak(f"I've searched Spotify for {query}.")
        return
    sp = _get_spotify_client()
    if sp is None:
        speak("I couldn't connect to Spotify.")
        return
    if _spotify_needs_reauth(sp):
        speak("I need your OK in Spotify to control playback. Opening the approval page — "
              "this is a one-time thing.")
    try:
        import spotipy
        if kind == "liked":
            # Liked Songs has no playlist id; the user's "collection" context plays it.
            uri, liked_offset = _liked_context(sp)
            hit = {"uri": uri, "name": "your liked songs", "by": "",
                   "offset": liked_offset if mode in ("shuffle", "smart") else None}
        else:
            hit = _spotify_find(sp, kind, query)
            if not hit and kind == "mine":
                # "play my heart will go on": not a playlist of yours — a song (or artist).
                kind = "artist" if mode in ("shuffle", "smart") else "track"
                hit = _spotify_find(sp, kind, query)
        if not hit and kind == "my_playlist":
            names = _playlist_names()
            speak(f"You don't have a playlist called {query}." + (f" Yours are {names}." if names else ""))
            return
        if not hit:
            speak(f"I couldn't find {query} on Spotify.")
            return
        device = _spotify_device(sp)
        if not device:
            speak("Spotify isn't open on any device.")
            return
        spoken = hit["name"] + (f" by {hit['by']}" if hit["by"] else "")
        if mode == "queue":
            sp.add_to_queue(hit["uri"], device_id=device)
            speak(f"Queued {spoken}.")
        else:
            if kind == "track":
                # Play inside its album so music keeps going after the song.
                if hit.get("album_uri"):
                    sp.start_playback(device_id=device, context_uri=hit["album_uri"],
                                      offset={"uri": hit["uri"]})
                else:
                    sp.start_playback(device_id=device, uris=[hit["uri"]])
            else:
                if mode in ("shuffle", "smart"):
                    _set_shuffle(sp, True, device, background=False, tries=1)
                sp.start_playback(device_id=device, context_uri=hit["uri"],
                                  offset=hit.get("offset"))
            if mode == "smart":
                # Shuffle must have taken (and the app loaded the new playlist) first,
                # or a later shuffle call would switch Smart Shuffle straight back off.
                _set_shuffle(sp, True, device, background=False)
                time.sleep(1.0)
                res = _smart_shuffle_on(sp) if kind != "track" else "unavailable"
                speak(f"Smart shuffling {spoken}." if res == "on"
                      else f"Shuffling {spoken}. " + _SMART_SAID[res])
            else:
                _set_shuffle(sp, mode == "shuffle", device)
                speak(f"{'Shuffling' if mode == 'shuffle' else 'Playing'} {spoken}.")
        log.info(f"Spotify {mode}: {kind} {query!r} → {hit['uri']}")
    except spotipy.SpotifyException as e:
        reason = (getattr(e, "reason", "") or "") + " " + str(e)
        log.warning(f"Spotify playback error: {e}")
        if "PREMIUM_REQUIRED" in reason:
            speak("Spotify says playback control needs Premium on this account.")
        elif e.http_status == 404:
            speak("Spotify couldn't find an active player. Open Spotify and try again.")
        elif e.http_status in (401, 403):
            speak("Spotify refused that. Say set up spotify to sign in again.")
        else:
            speak("Spotify had a problem with that.")
    except Exception as e:
        log.error(f"Spotify playback error: {e}")
        speak("Spotify playback failed.")


_CTL_SAID = {
    "repeat_track": "Repeating this song.", "repeat_context": "Repeating the playlist.",
    "repeat_off": "Repeat off.", "shuffle_on": "Shuffle on.", "shuffle_off": "Shuffle off.",
}


def handle_spotify_control(action: str) -> None:
    """like / unlike / repeat_* / shuffle_* on what's playing now."""
    if not SPOTIFY_CLIENT_ID or not SPOTIFY_CLIENT_SECRET:
        speak("Spotify isn't set up.")
        return
    sp = _get_spotify_client()
    if sp is None:
        speak("I couldn't connect to Spotify.")
        return
    if _spotify_needs_reauth(sp):
        speak("I need your OK in Spotify first. Opening the approval page — one time only.")
    try:
        import spotipy
        if action in ("like", "unlike"):
            cur = sp.current_playback() or {}
            item = cur.get("item")
            if not item or item.get("type") != "track":
                speak("Nothing's playing on Spotify.")
                return
            name = f"{item['name']} by {item['artists'][0]['name']}"
            if action == "like":
                if sp.current_user_saved_tracks_contains([item["id"]])[0]:
                    speak(f"{name} is already in your liked songs.")
                    return
                sp.current_user_saved_tracks_add([item["id"]])
                speak(f"Liked {name}.")
            else:
                sp.current_user_saved_tracks_delete([item["id"]])
                speak(f"Removed {name} from your liked songs.")
        elif action.startswith("repeat_"):
            sp.repeat({"repeat_track": "track", "repeat_context": "context",
                       "repeat_off": "off"}[action])
            speak(_CTL_SAID[action])
        elif action.startswith("shuffle_"):
            _set_shuffle(sp, action == "shuffle_on", background=False)
            speak(_CTL_SAID[action])
        elif action == "smart_on":
            if not (sp.current_playback() or {}).get("item"):
                speak("Nothing's playing on Spotify.")
                return
            _set_shuffle(sp, True, background=False)
            res = _smart_shuffle_on(sp)
            speak("Smart Shuffle on." if res == "on" else _SMART_SAID[res])
        elif action == "smart_off":
            # Plain shuffle through the API ends Smart Shuffle — no window needed.
            _set_shuffle(sp, True, background=False)
            speak("Smart Shuffle off. Still on plain shuffle.")
        elif action == "save":
            _save_song(sp)
        log.info(f"Spotify control: {action}")
    except spotipy.SpotifyException as e:
        log.warning(f"Spotify control error: {e}")
        speak("Nothing's playing on Spotify." if e.http_status == 404 else
              "Spotify refused that.")
    except Exception as e:
        log.error(f"Spotify control error: {e}")
        speak("Spotify didn't respond.")


def _playlist_track_ids(sp, playlist_id: str) -> set:
    ids, page = set(), sp.playlist_items(playlist_id, fields="items(track(id)),next",
                                         additional_types=("track",), limit=100)
    while page:
        ids.update((it.get("track") or {}).get("id") for it in page.get("items", []))
        page = sp.next(page) if page.get("next") else None
    ids.discard(None)
    return ids


def _find_in_playlists(sp, track_id: str) -> str | None:
    """Name of the first of your playlists (SPOTIFY_PLAYLISTS) that has this track."""
    seen = set()
    for name, pid in SPOTIFY_PLAYLISTS.items():
        if pid in seen:
            continue
        seen.add(pid)
        try:
            if track_id in _playlist_track_ids(sp, pid):
                return name
        except Exception as e:
            log.warning(f"Spotify: couldn't read the {name} playlist: {e}")
    return None


def _save_song(sp) -> None:
    """"save this song": what's playing (else the last song identified) goes into Liked
    Songs — unless it's already there or in one of your playlists."""
    cur = sp.current_playback() or {}
    item = cur.get("item")
    if not item or item.get("type") != "track":
        with state.state_lock:
            song = state._last_identified_song
        if not song:
            speak("Nothing's playing on Spotify.")
            return
        uri = song.get("spotify_uri") or ""
        if uri.startswith("spotify:track:"):
            item = sp.track(uri.split(":")[-1])
        else:
            found = sp.search(q=f"track:{song.get('title', '')} artist:{song.get('artist', '')}",
                              type="track", limit=1).get("tracks", {}).get("items", [])
            item = found[0] if found else None
        if not item:
            speak(f"I couldn't find {song.get('title', 'that song')} on Spotify.")
            return
    name = f"{item['name']} by {item['artists'][0]['name']}"
    if sp.current_user_saved_tracks_contains([item["id"]])[0]:
        speak(f"{name} is already in your liked songs.")
        return
    where = _find_in_playlists(sp, item["id"])
    if where:
        speak(f"{name} is already in your {where} playlist.")
        return
    sp.current_user_saved_tracks_add([item["id"]])
    log.info(f"Spotify: saved new song '{name}' to Liked Songs.")
    speak(f"That's a new one — added {name} to your liked songs.")


def handle_spotify_auth() -> None:
    if not SPOTIFY_CLIENT_ID or not SPOTIFY_CLIENT_SECRET:
        speak("Spotify not configured.")
        log.warning("Spotify auth requested but credentials not set.")
        return
    speak("Opening Spotify auth.")
    log.info("Spotify: starting OAuth flow...")
    sp = _get_spotify_client()
    if sp:
        try:
            user = sp.current_user()
            speak(f"Connected as {user.get('display_name', 'your account')}.")
            log.info(f"Spotify auth success: {user.get('display_name')}")
        except Exception as e:
            speak("Connected.")
            log.error(f"Spotify verify error: {e}")
    else:
        speak("Auth failed.")


_DIGIT_WORDS = {"1": "one", "2": "two", "3": "three", "4": "four", "5": "five",
                "6": "six", "7": "seven", "8": "eight", "9": "nine", "10": "ten"}


def _normalize_playlist_name(name: str | None) -> str | None:
    """"playlist one" / "the 2 playlist" / "playlist 3" → "one"/"two"/"three".
    Bare "playlist" → None so JARVIS asks which one."""
    if not name:
        return None
    words = [w for w in name.lower().split() if w not in ("the", "my", "playlist")]
    words = [_DIGIT_WORDS.get(w, w) for w in words]
    return " ".join(words) or None


def _playlist_names() -> str:
    """One spoken name per playlist — aliases of the same ID are skipped."""
    seen, names = set(), []
    for name, pid in SPOTIFY_PLAYLISTS.items():
        if pid not in seen:
            seen.add(pid)
            names.append(name)
    return ", ".join(names)


def handle_add_to_playlist(playlist_trigger: str | None) -> None:
    playlist_trigger = _normalize_playlist_name(playlist_trigger)
    if not SPOTIFY_CLIENT_ID or not SPOTIFY_CLIENT_SECRET:
        speak("Spotify not configured.")
        return
    if not SPOTIFY_PLAYLISTS:
        speak("No playlists configured.")
        return
    with state.state_lock:
        song = state._last_identified_song
    if not song:
        speak("No recent song identified.")
        return
    if not playlist_trigger:
        speak(f"Which playlist? {_playlist_names()}.")
        return
    title  = song.get("title", "")
    artist = song.get("artist", "")
    speak(f"Adding {title} to {playlist_trigger}.")
    ok, detail = _spotify_add_track(title, artist, song.get("spotify_uri", ""), playlist_trigger)
    if ok:
        speak(_q(["Done.", "Added.", "All set."]))
        log.info(f"Playlist add: '{title}' \u2192 '{detail}'")
    elif detail == "credentials_missing":
        speak("Credentials missing.")
    elif detail == "auth_failed":
        speak("Spotify auth failed.")
    elif detail == "track_not_found":
        speak(f"{title} not found on Spotify.")
    elif detail.startswith("unknown_trigger:"):
        available = detail.split(":", 1)[1]
        speak(f"No playlist called {playlist_trigger}. Options: {available}.")
    else:
        speak("Add failed.")
        log.error(f"Playlist add failed: {detail}")
