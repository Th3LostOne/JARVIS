"""TTS engine, cache, speak(), interrupt events, personality quips."""
import os
import re
import sys
import time
import queue
import hashlib
import asyncio
import tempfile
import random
import threading
import subprocess

from logging_config import log, _NO_WINDOW
from paths import data
from config import (
    TTS_VOICE, TTS_BACKUP_VOICE, TTS_EDGE_RATE, TTS_RATE, TTS_VOLUME,
    CONVO_TIMEOUT, BARGE_DIP_LEVEL,
)
import state
import hud_bridge
import ducking
import offline_voice

# ── Edge TTS + pygame ─────────────────────────────────────────────────────────
_USE_EDGE_TTS     = False
_tts_engine_ready = threading.Event()
_EDGE_COOLDOWN    = 60     # seconds to skip edge-tts after it fails 3× (e.g. offline)
_edge_down_until  = 0.0
edge_tts          = None
pygame            = None


def _init_pygame_mixer() -> bool:
    global pygame
    try:
        import pygame as _pg
        if pygame is None:
            pygame = _pg
        if _pg.mixer.get_init():
            return True
        # 48 kHz = what Windows mixes at (no extra resample). A 4096-sample buffer
        # (~85 ms) can't run dry when the PC is busy — JARVIS runs below-normal
        # priority, and a tiny buffer made speech crackle/stutter under load.
        _pg.mixer.pre_init(frequency=48000, size=-16, channels=2, buffer=4096)
        _pg.mixer.init()
        log.info("  \u2713 pygame mixer initialised")
        return True
    except Exception as e:
        log.warning(f"  \u2717 pygame mixer init failed: {e}")
        return False


def _init_tts_engine() -> None:
    global _USE_EDGE_TTS, edge_tts
    try:
        import edge_tts as _et
        edge_tts = _et
        # Audio service may not be up yet at boot; _speak_edge re-inits the mixer on demand.
        _init_pygame_mixer()
        _USE_EDGE_TTS = True
        log.info(f"  \u2713 edge-tts ready ({TTS_VOICE})")
    except ImportError as e:
        log.warning(f"  \u2717 edge-tts unavailable ({e}) \u2014 falling back to pyttsx3")
    finally:
        _tts_engine_ready.set()


threading.Thread(target=_init_tts_engine, daemon=True, name="tts-engine-init").start()

# ── Queues / interrupt events ─────────────────────────────────────────────────
_tts_queue    = queue.Queue()
_interrupt_event = threading.Event()
_ai_cancelled    = threading.Event()
_now_speaking: tuple | None = None   # (text, playback start) — for "carry on"
_dipped = False

# ── On-disk TTS cache ─────────────────────────────────────────────────────────
_TTS_CACHE_DIR = data(".tts_cache")
os.makedirs(_TTS_CACHE_DIR, exist_ok=True)
_audio_cache: dict = {}
_TTS_CACHE_MAX = 300


def _tts_cache_key(text: str) -> str:
    return hashlib.md5(f"{TTS_VOICE}|{TTS_EDGE_RATE}|{text}".encode()).hexdigest()


def _get_cached_tts(text: str) -> str | None:
    key = _tts_cache_key(text)
    if key in _audio_cache:
        p = _audio_cache[key]
        if os.path.exists(p) and os.path.getsize(p) > 0:
            return p
        del _audio_cache[key]
    path = os.path.join(_TTS_CACHE_DIR, key + ".mp3")
    if os.path.exists(path) and os.path.getsize(path) > 0:
        _audio_cache[key] = path
        return path
    return None


async def _cache_tts_async(text: str) -> str:
    key  = _tts_cache_key(text)
    path = os.path.join(_TTS_CACHE_DIR, key + ".mp3")
    if os.path.exists(path) and os.path.getsize(path) > 0:
        _audio_cache[key] = path
        return path
    tmp = path + ".tmp"
    try:
        await edge_tts.Communicate(text, voice=TTS_VOICE, rate=TTS_EDGE_RATE).save(tmp)
        os.replace(tmp, path)
    except Exception:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise
    if len(_audio_cache) >= _TTS_CACHE_MAX:
        _audio_cache.pop(next(iter(_audio_cache)))
    _audio_cache[key] = path
    return path


# ── TTS backends ──────────────────────────────────────────────────────────────
def _speak_fallback(text: str) -> None:
    """The online voice can't be reached: the offline one if it's installed, else Windows' own."""
    name = offline_voice.best()
    if not (name and _speak_offline(text, name)):
        _speak_pyttsx3(text)


def _pieces(text: str) -> list:
    """Sentences, short ones joined: the first is spoken while the rest is being made."""
    out: list = []
    for s in re.split(r"(?<=[.!?;])\s+", text.strip()):
        if out and len(out[-1]) < 40:
            out[-1] += " " + s
        else:
            out.append(s)
    return [p for p in out if p]


def _speak_offline(text: str, name: str) -> bool:
    """Speak with a voice on this PC. False if nothing could be said (the caller falls back)."""
    global _now_speaking, _dipped
    if not _init_pygame_mixer():
        return False
    made: queue.Queue = queue.Queue(maxsize=2)
    quit_ = threading.Event()
    _interrupt_event.clear()

    def make():
        try:
            for p in _pieces(text):
                if quit_.is_set():
                    break
                made.put(offline_voice.make(p, name))
        except Exception as e:
            log.warning(f"Offline voice failed: {type(e).__name__}: {e}")
        made.put(None)

    threading.Thread(target=make, daemon=True, name="tts-offline").start()
    started = stopped = False
    while (path := made.get()) is not None:
        try:
            stopped = stopped or _interrupt_event.is_set()
            if quit_.is_set() or stopped:
                quit_.set()
                continue                         # drain what's left, so its files are deleted
            pygame.mixer.music.load(path)
            pygame.mixer.music.set_volume(TTS_VOLUME * (BARGE_DIP_LEVEL if _dipped and started else 1))
            pygame.mixer.music.play()
            if not started:
                _now_speaking, _dipped, started = (text, time.time()), False, True
            _wait_for_playback()
        except Exception as e:
            log.warning(f"Offline voice playback failed: {e}")
            quit_.set()
        finally:
            try:
                pygame.mixer.music.unload()
                os.unlink(path)
            except Exception:
                pass
    return started or stopped


def _wait_for_playback() -> None:
    while pygame.mixer.music.get_busy():
        if _interrupt_event.is_set():
            pygame.mixer.music.stop()
            break
        time.sleep(0.05)


def _speak_pyttsx3(text: str) -> None:
    code = (
        f"import pyttsx3\n"
        f"try:\n"
        f"    e=pyttsx3.init(); e.setProperty('rate',{TTS_RATE}); e.setProperty('volume',{TTS_VOLUME})\n"
        f"    v=e.getProperty('voices')\n"
        f"    if v: e.setProperty('voice',v[0].id)\n"
        f"    e.say({repr(text)}); e.runAndWait()\n"
        f"except Exception: pass\n"
    )
    subprocess.run([sys.executable, "-c", code], shell=False, creationflags=_NO_WINDOW)


# ── Prefetch: make the next sentence's audio while this one plays ─────────────
# A streamed AI answer arrives as several speak() calls. Each edge-tts request takes
# ~0.3–0.8 s, which was a pause between every sentence. speak() starts the request
# for text that has to wait its turn; _speak_edge picks the file up.
_prefetched: dict = {}                     # text → (done Event, [path])
_prefetch_lock = threading.Lock()


def _prefetch(text: str) -> None:
    if not _USE_EDGE_TTS or time.time() < _edge_down_until or offline_voice.choice() != "online" or _get_cached_tts(text):
        return
    with _prefetch_lock:
        if text in _prefetched or len(_prefetched) >= 8:
            return
        done, box = threading.Event(), []
        _prefetched[text] = (done, box)

    def run():
        path = None
        try:
            with tempfile.NamedTemporaryFile(suffix=".mp3", delete=False) as f:
                path = f.name
            asyncio.run(edge_tts.Communicate(text, voice=TTS_VOICE, rate=TTS_EDGE_RATE).save(path))
            if os.path.getsize(path) > 0:
                box.append(path)
                path = None
        except Exception as e:
            log.debug(f"TTS prefetch failed (spoken the normal way): {e}")
        finally:
            if path:
                try:
                    os.unlink(path)
                except OSError:
                    pass
            done.set()
    threading.Thread(target=run, daemon=True, name="tts-prefetch").start()


def _take_prefetched(text: str) -> str | None:
    with _prefetch_lock:
        item = _prefetched.pop(text, None)
    if not item:
        return None
    done, box = item
    done.wait(timeout=15)
    return box[0] if box else None


def _drop_prefetched() -> None:
    with _prefetch_lock:
        items = list(_prefetched.values())
        _prefetched.clear()

    def clean():
        for done, box in items:
            done.wait(timeout=15)
            for p in box:
                try:
                    os.unlink(p)
                except OSError:
                    pass
    if items:
        threading.Thread(target=clean, daemon=True, name="tts-prefetch-clean").start()


def _speak_edge(text: str) -> None:
    for attempt in range(3):
        audio_path = None
        is_temp    = False
        try:
            if not pygame.mixer.get_init():
                log.warning("pygame mixer not initialised — retrying...")
                if not _init_pygame_mixer():
                    time.sleep(2 ** attempt)
                    continue

            cached = _get_cached_tts(text)
            pre = _take_prefetched(text) if attempt == 0 and not cached else None
            if cached:
                audio_path = cached
            elif pre:
                audio_path, is_temp = pre, True
            else:
                with tempfile.NamedTemporaryFile(suffix=".mp3", delete=False) as f:
                    audio_path = f.name
                is_temp = True
                # The free Edge service now and then returns no audio for a voice
                # (Andrew especially). Retry at once; last try uses a steady backup
                # voice — a similar neural voice beats the robotic pyttsx3 fallback.
                voice = TTS_VOICE if attempt < 2 else TTS_BACKUP_VOICE
                try:
                    asyncio.run(edge_tts.Communicate(text, voice=voice, rate=TTS_EDGE_RATE).save(audio_path))
                except Exception as e:
                    if type(e).__name__ == "NoAudioReceived":
                        log.info(f"Edge TTS: no audio from {voice} (try {attempt + 1}/3) — retrying.")
                        try:
                            os.unlink(audio_path)
                        except OSError:
                            pass
                        if attempt < 2:
                            continue
                        log.warning("Edge TTS returned no audio 3× — using the offline voice for this message.")
                        _speak_fallback(text)
                        return
                    raise

            pygame.mixer.music.load(audio_path)
            _interrupt_event.clear()
            pygame.mixer.music.set_volume(TTS_VOLUME)   # load() resets it to full
            pygame.mixer.music.play()
            global _now_speaking, _dipped
            _now_speaking, _dipped = (text, time.time()), False
            _wait_for_playback()
            pygame.mixer.music.unload()
            if is_temp:                     # uncached one-off audio: done with it
                try:
                    os.unlink(audio_path)
                except OSError:
                    pass
            return

        except Exception as e:
            log.warning(f"Edge TTS attempt {attempt + 1}/3 failed: {e}")
            if is_temp and audio_path:
                try:
                    os.unlink(audio_path)
                except OSError:
                    pass
            try:
                pygame.mixer.quit()
            except Exception:
                pass
            if attempt < 2:
                time.sleep(2 ** attempt)
            else:
                global _edge_down_until
                _edge_down_until = time.time() + _EDGE_COOLDOWN
                log.error("Edge TTS failed 3\u00d7 — using the offline voice for this message.")
                _speak_fallback(text)


# ── TTS worker thread ─────────────────────────────────────────────────────────
def _tts_worker() -> None:
    _tts_engine_ready.wait(timeout=30)
    while True:
        text = _tts_queue.get()
        if text is None:
            break
        voice = None
        if isinstance(text, tuple) and text[0] == "voice":       # ("voice", name, text): one line in that voice
            _, voice, text = text
        if isinstance(text, tuple):              # ("audio", path, volume): a sound file, e.g. the athan
            _play_queued_file(*text[1:])
            _tts_queue.task_done()
            continue
        try:
            state.jarvis_speaking = True
            hud_bridge.publish(speaking=True, reply=text)
            ducking.duck()
            voice = voice or offline_voice.choice()
            if voice != "online" and offline_voice.ready(voice) and _speak_offline(text, voice):
                pass
            elif _USE_EDGE_TTS and time.time() >= _edge_down_until:
                _speak_edge(text)
            else:
                _speak_fallback(text)
        except Exception as ex:
            log.error(f"TTS worker error: {ex}")
        finally:
            global _now_speaking
            _now_speaking = None
            state.jarvis_speaking   = False
            hud_bridge.publish(speaking=False)
            if _tts_queue.qsize() == 0:
                ducking.unduck_soon(still_speaking=lambda: state.jarvis_speaking
                                    or _tts_queue.qsize() > 0)
            state.jarvis_spoke_time = time.time()
            with state.convo_lock:
                if state.convo_active:
                    state.convo_expires = time.time() + CONVO_TIMEOUT
        _tts_queue.task_done()


def _play_queued_file(path: str, volume: float) -> None:
    """Play a sound file in the speech queue: after what's being said, ducking other apps,
    and stopped by "stop" like speech is."""
    if not _init_pygame_mixer():
        return
    try:
        state.jarvis_speaking = True
        ducking.duck()
        pygame.mixer.music.load(path)
        _interrupt_event.clear()
        pygame.mixer.music.set_volume(max(0.0, min(1.0, volume)))
        pygame.mixer.music.play()
        _wait_for_playback()
        pygame.mixer.music.unload()
    except Exception as e:
        log.warning(f"Couldn't play {os.path.basename(path)}: {e}")
    finally:
        state.jarvis_speaking = False
        state.jarvis_spoke_time = time.time()
        if _tts_queue.qsize() == 0:
            ducking.unduck_soon(still_speaking=lambda: state.jarvis_speaking or _tts_queue.qsize() > 0)


def play_audio(path: str, volume: float = 0.6) -> None:
    """Queue a sound file to play after any speech (see _play_queued_file)."""
    if state.superseded():
        return
    log.info(f"\U0001f3b5 playing {os.path.basename(path)}")
    _tts_queue.put(("audio", path, volume))


def speak_as(voice: str, text: str) -> None:
    """Queue one line in a particular voice ("online", "george", "alan"), to compare them."""
    if state.superseded():
        return
    with state.state_lock:
        state.recent_spoken.append(text)         # so the mic doesn't take it for you
    log.info(f"\U0001f50a ({voice}) {text}")
    _tts_queue.put(("voice", voice, text))


threading.Thread(target=_tts_worker, daemon=True, name="tts-worker").start()


def speak(text: str) -> None:
    if state.superseded():
        log.info(f"\U0001f507 (superseded, not spoken) {text}")
        return
    with state.state_lock:
        state._last_spoken = text
        state.spoken_n += 1
        state.recent_spoken.append(text)
    log.info(f"\U0001f50a {text}")
    if state.jarvis_speaking or _tts_queue.unfinished_tasks:
        _prefetch(text)                     # it waits its turn: have the audio ready
    _tts_queue.put(text)


def show_or_say(text: str, card: dict) -> bool:
    """Screen-first answer: a Command Center card when it's on screen (or quiet
    mode is on), else spoken. True if shown. "repeat that" / "read it out" still
    have the text."""
    if state.superseded():
        return False
    with state.state_lock:
        state._last_spoken = text
        state.spoken_n += 1
    shown = False
    if state.quiet_mode and not state.game_active and not hud_bridge.hud_visible():
        if hud_bridge.open_hud():                 # launches it, or un-minimises it
            for _ in range(30):
                if hud_bridge.hud_visible():
                    break
                time.sleep(0.15)
            shown = hud_bridge.show_card(card, force=hud_bridge.hud_running())
    if not shown:
        shown = hud_bridge.show_card(card)
    if shown:
        log.info(f"\U0001f5a5 (card) {text}")
        return True
    speak(text)
    return False


# ── "Carry on" ────────────────────────────────────────────────────────────────
_CHARS_PER_S = 15.0        # edge-tts speaking rate, roughly


def _unspoken_part(text: str, elapsed: float) -> str:
    """The rest of `text` from the sentence that was playing `elapsed` s in."""
    sents = re.split(r"(?<=[.!?;])\s+", text.strip())
    done = elapsed * _CHARS_PER_S
    pos = 0
    for i, sent in enumerate(sents):
        if pos + len(sent) > done:
            return " ".join(sents[i:])
        pos += len(sent) + 1
    return ""


def dip() -> None:
    """Drop JARVIS's voice while the user talks over it (voice_listener)."""
    global _dipped
    if not (_USE_EDGE_TTS and state.jarvis_speaking) or _dipped:
        return
    try:
        pygame.mixer.music.set_volume(TTS_VOLUME * BARGE_DIP_LEVEL)
        _dipped = True
        log.info("\U0001f509 Dipped — hearing you over the voice.")
    except Exception:
        pass


def undip() -> None:
    global _dipped
    if not _dipped:
        return
    _dipped = False
    try:
        pygame.mixer.music.set_volume(TTS_VOLUME)
    except Exception:
        pass


def _stop_tts() -> None:
    cur = _now_speaking
    queued = []
    _interrupt_event.set()
    _ai_cancelled.set()
    if _USE_EDGE_TTS:
        try:
            pygame.mixer.music.stop()
        except Exception:
            pass
    while not _tts_queue.empty():
        try:
            item = _tts_queue.get_nowait()
            _tts_queue.task_done()
            if isinstance(item, str) and item:      # a queued sound file isn't resumed
                queued.append(item)
        except queue.Empty:
            break
    _drop_prefetched()
    rest = " ".join(([_unspoken_part(cur[0], time.time() - cur[1])] if cur else []) + queued).strip()
    if len(rest) >= 25:               # worth offering "carry on" for
        state.resume_speech = (rest, time.time())


# ── Response pools ────────────────────────────────────────────────────────────
_QUIPS_LAUNCH = [
    "On it.", "Got it.", "Sure.", "Done.",
]
_QUIPS_DONE = [
    "Done.", "All set.", "Finished.",
]
_QUIPS_SEARCH = [
    "Searching.", "On it.", "Looking it up.",
]
_QUIPS_MEDIA = {
    "playpause": ["Done."],
    "next":      ["Next.", "Skipping.", "Done."],
    "prev":      ["Going back.", "Previous.", "Done."],
    "stop":      ["Stopping.", "Done.", "Music off."],
}
_QUIPS_VOLUME = {
    "up":   ["Louder.", "Volume up.", "Done."],
    "down": ["Quieter.", "Volume down.", "Done."],
    "mute": ["Muted.", "Done.", "Quiet."],
}


def _q(pool: list) -> str:
    return random.choice(pool)


# ── Pre-warm TTS cache ────────────────────────────────────────────────────────
def _precache_quips() -> None:
    if not _USE_EDGE_TTS:
        return
    phrases = list(dict.fromkeys(
        _QUIPS_LAUNCH + _QUIPS_DONE + _QUIPS_SEARCH
        + [q for pool in _QUIPS_MEDIA.values()  for q in pool]
        + [q for pool in _QUIPS_VOLUME.values() for q in pool]
        + [
            "Online.",
            "Yeah?", "Ready.", "What's up?", "Go ahead.",
            "My bad.", "No worries.",
            "On it.", "One moment.", "Sure.", "Let me check.",
            "Checking the feeds.", "Pulling the latest headlines.",
            "Checking global activity.",
            "Stopwatch started.", "Stopwatch stopped.", "Stopwatch reset.",
            "Not running.", "No active timers.",
            "Nothing detected.",
            "Checking the F1 feeds.", "Checking the grid.",
        ]
    ))

    async def _warm():
        for phrase in phrases:
            try:
                await _cache_tts_async(phrase)
            except Exception as e:
                log.debug(f"Pre-cache skipped '{phrase[:30]}': {e}")
        log.info(f"  \u2713 TTS cache warm — {len(_audio_cache)} phrases ready.")

    threading.Thread(
        target=lambda: asyncio.run(_warm()), daemon=True, name="tts-precache"
    ).start()
