"""Speech-to-text on this PC (faster-whisper, CPU int8) — nothing you say leaves the machine.

transcribe(audio) takes a speech_recognition AudioData and returns lowercase text shaped
like the old Google output (no sentence punctuation), or raises sr.UnknownValueError for
silence/noise — so voice_listener's error handling is unchanged.

Google is only used if faster-whisper can't load (not installed, model download failed),
so a broken install degrades to "works online" rather than "deaf".
"""
import logging
import os
import re
import threading

import speech_recognition as sr

from config import STT_MODEL, STT_THREADS, WAKE_MODEL, WAKE_THREADS
from logging_config import log

os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")

_model = None
_failed = False
_lock = threading.Lock()
_ready = threading.Event()

# Biases Whisper toward the wake word and words it would otherwise spell oddly.
def _playlist_hint() -> str:
    try:
        from config import SPOTIFY_PLAYLISTS
        names = list(dict.fromkeys(SPOTIFY_PLAYLISTS))[:6]
    except Exception:
        return ""
    return f" Shuffle my {names[0]} playlist. Playlists: {', '.join(names)}." if names else ""


_PROMPT = ("Jarvis, open Spotify. Jarvis, what's the weather? Join gaming on Discord. "
           "League of Legends, Steam, WhatsApp, Brave, VS Code, Claude Code. "
           "When is Fajr, Dhuhr, Asr, Maghrib, Isha? "
           "Set a reminder to leave for the second bus that is in 30 minutes." + _playlist_hint())

context_hint = ""       # names on screen right now (bus destinations), set by handlers/transit.py

# Whisper invents these on breath/noise-only clips.
_HALLUCINATIONS = {
    "you", "thank you", "thanks", "thank you for watching", "thanks for watching",
    "bye", "okay", "so", "uh", "um", "hmm", "oh", "the end", "subtitles by the amara.org community",
}


def load() -> bool:
    """Load the model once (first run downloads it, ~480 MB for small.en). Thread-safe."""
    global _model, _failed
    with _lock:
        if _model is not None or _failed:
            return _model is not None
        try:
            from faster_whisper import WhisperModel
            for name in ("faster_whisper", "httpx", "huggingface_hub"):
                logging.getLogger(name).setLevel(logging.WARNING)   # a line per phrase otherwise
            kw = dict(device="cpu", compute_type="int8", cpu_threads=STT_THREADS)
            try:        # offline from the local copy; only the very first run downloads
                _model = WhisperModel(STT_MODEL, local_files_only=True, **kw)
            except Exception:
                _model = WhisperModel(STT_MODEL, **kw)
            log.info(f"  ✓ Local speech recognition ready ({STT_MODEL})")
        except Exception as e:
            _failed = True
            log.warning(f"  ✗ Local speech model unavailable ({type(e).__name__}: {e}) "
                        "— falling back to Google speech recognition.")
        finally:
            _ready.set()
    return _model is not None


_wake_model = None
_wake_failed = False
_wake_lock = threading.Lock()


def _load_wake() -> bool:
    global _wake_model, _wake_failed
    with _wake_lock:
        if _wake_model is not None or _wake_failed or not WAKE_MODEL:
            return _wake_model is not None
        try:
            from faster_whisper import WhisperModel
            kw = dict(device="cpu", compute_type="int8", cpu_threads=WAKE_THREADS)
            try:
                _wake_model = WhisperModel(WAKE_MODEL, local_files_only=True, **kw)
            except Exception:
                _wake_model = WhisperModel(WAKE_MODEL, **kw)
            log.info(f"  ✓ Wake-word pre-check ready ({WAKE_MODEL})")
        except Exception as e:
            _wake_failed = True
            log.warning(f"  ✗ Wake pre-check unavailable ({type(e).__name__}: {e}) — every phrase uses {STT_MODEL}.")
    return _wake_model is not None


def maybe_wake(audio: sr.AudioData, is_wake) -> bool:
    """Cheap first pass while idle: False only if the small wake model is sure there's no
    wake word, so the full model is skipped. `is_wake(text)` decides; True on any doubt."""
    if not WAKE_MODEL or (_wake_model is None and not _load_wake()):
        return True
    import numpy as np
    pcm = np.frombuffer(audio.get_raw_data(convert_rate=16000, convert_width=2), np.int16)
    try:
        segments, _ = _wake_model.transcribe(
            pcm.astype(np.float32) / 32768.0, language="en", beam_size=1, vad_filter=True,
            initial_prompt=_PROMPT, condition_on_previous_text=False, without_timestamps=True)
        text = _clean(" ".join(s.text for s in segments))
    except Exception as e:
        log.debug(f"Wake pre-check failed: {e}")
        return True
    if not text:
        return False
    return is_wake(text)


def load_async() -> None:
    def _both():
        load()
        _load_wake()
    threading.Thread(target=_both, daemon=True, name="stt-load").start()


def wait_ready(timeout: float) -> None:
    _ready.wait(timeout=timeout)


def engine() -> str:
    return "local" if _model is not None else ("google" if _failed else "loading")


def _clean(text: str) -> str:
    t = text.lower().strip()
    t = re.sub(r"\b([ap])\.\s?m\b\.?", r"\1m", t)            # "7 p.m." → "7 pm"
    t = re.sub(r"\.(?!\w)|[,!?;\"“”]", " ", t)          # keep 3.5 and example.com
    t = re.sub(r"(?<!\d):|:(?!\d)", " ", t)                # keep 12:30
    return re.sub(r"\s+", " ", t).strip()


def transcribe(recognizer: sr.Recognizer, audio: sr.AudioData, raw: bool = False) -> str:
    """raw=True (dictation): keep Whisper's punctuation and capitals, no command prompt."""
    if not _ready.is_set():
        _ready.wait(timeout=60)
    if _model is None:
        text = recognizer.recognize_google(audio)
        return text if raw else text.lower()

    import numpy as np
    pcm = np.frombuffer(audio.get_raw_data(convert_rate=16000, convert_width=2), np.int16)
    samples = pcm.astype(np.float32) / 32768.0
    segments, _ = _model.transcribe(
        samples, language="en", beam_size=1, vad_filter=True,
        initial_prompt=None if raw else _PROMPT + context_hint, condition_on_previous_text=False, without_timestamps=True,
    )
    parts = [s.text for s in segments
             if not (s.no_speech_prob > 0.6 and s.avg_logprob < -1.0)]
    if raw:
        text = " ".join(p.strip() for p in parts).strip()
        if not text or _clean(text) in _HALLUCINATIONS:
            raise sr.UnknownValueError()
        return text
    text = _clean(" ".join(parts))
    if not text or text in _HALLUCINATIONS:
        raise sr.UnknownValueError()
    return text
