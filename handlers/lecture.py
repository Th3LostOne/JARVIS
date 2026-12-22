"""Lecture recorder: "record this lecture" … "stop recording" → transcript + study notes.

Audio: what the PC is playing (WASAPI loopback — an online lecture, a video, a call) by
default, or the microphone ("record from my mic", for a class in the room). It's written
as 16 kHz mono WAV in %LOCALAPPDATA%\\JARVIS (≈115 MB/hour), then transcribed with the
same local faster-whisper model that hears your commands, summarised by Ollama, and saved
as Markdown in LECTURE_DIR (Documents\\JARVIS Lectures). The WAV is deleted once the
transcript is saved. Nothing leaves the PC.
"""
import datetime
import os
import re
import threading
import time
import wave

import numpy as np

import state
from config import LECTURE_DIR, LECTURE_MAX_HOURS
from logging_config import log
from paths import data
from tts import speak

_RATE = 16000
_lock = threading.Lock()
_rec: dict | None = None             # {"stop": Event, "path", "source", "started", "thread"}
last_notes: str | None = None
transcribing = False


def active() -> bool:
    return _rec is not None


def _to_16k_mono(block: np.ndarray, rate: int, channels: int) -> np.ndarray:
    x = block.astype(np.float32)
    if channels > 1:
        x = x.reshape(-1, channels).mean(axis=1)
    if rate != _RATE and len(x):
        n = int(round(len(x) * _RATE / rate))
        x = np.interp(np.linspace(0, len(x) - 1, n), np.arange(len(x)), x)
    return np.clip(x, -32768, 32767).astype(np.int16)


def _open_stream(pa, source: str):
    """(stream, rate, channels) for the default speakers' loopback or the default mic."""
    import pyaudiowpatch as pyaudio
    if source == "mic":
        dev = pa.get_default_input_device_info()
        rate, ch = int(dev["defaultSampleRate"]), max(1, min(2, int(dev["maxInputChannels"])))
        return pa.open(format=pyaudio.paInt16, channels=ch, rate=rate, input=True,
                       input_device_index=dev["index"], frames_per_buffer=4096), rate, ch
    wasapi = pa.get_host_api_info_by_type(pyaudio.paWASAPI)
    speakers = pa.get_device_info_by_index(wasapi["defaultOutputDevice"])
    if not speakers.get("isLoopbackDevice"):
        speakers = next(d for d in pa.get_loopback_device_info_generator()
                        if speakers["name"] in d["name"])
    rate, ch = int(speakers["defaultSampleRate"]), int(speakers["maxInputChannels"])
    return pa.open(format=pyaudio.paInt16, channels=ch, rate=rate, input=True,
                   input_device_index=speakers["index"], frames_per_buffer=4096), rate, ch


def _record(rec: dict) -> None:
    import pyaudiowpatch as pyaudio
    pa = pyaudio.PyAudio()
    stream = None
    try:
        stream, rate, ch = _open_stream(pa, rec["source"])
        with wave.open(rec["path"], "wb") as w:
            w.setnchannels(1)
            w.setsampwidth(2)
            w.setframerate(_RATE)
            limit = time.time() + LECTURE_MAX_HOURS * 3600
            while not rec["stop"].is_set():
                if time.time() > limit:
                    log.info("Lecture recording hit the time limit — stopping.")
                    threading.Thread(target=handle_lecture, args=("stop",), daemon=True).start()
                    break
                # Loopback only delivers frames while something is playing: poll, don't block.
                avail = stream.get_read_available()
                if avail <= 0:
                    time.sleep(0.05)
                    continue
                raw = stream.read(avail, exception_on_overflow=False)
                w.writeframes(_to_16k_mono(np.frombuffer(raw, np.int16), rate, ch).tobytes())
    except Exception as e:
        log.error(f"Lecture recording failed: {e}", exc_info=True)
        rec["error"] = str(e)
    finally:
        try:
            if stream:
                stream.stop_stream()
                stream.close()
        finally:
            pa.terminate()


def _stamp(sec: float) -> str:
    h, rem = divmod(int(sec), 3600)
    m, s = divmod(rem, 60)
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


def transcribe_file(path: str) -> list:
    """[(start seconds, text)] with the local Whisper model (loads it if JARVIS hasn't)."""
    import stt
    if not stt.load():
        raise RuntimeError("local speech model unavailable")
    segments, _ = stt._model.transcribe(
        path, language="en", beam_size=1, vad_filter=True, condition_on_previous_text=True)
    return [(s.start, s.text.strip()) for s in segments if s.text.strip()]


def _paragraphs(segs: list, every_s: float = 60) -> list:
    """Group segments into ~1-minute paragraphs, each with its start time."""
    out, cur, start = [], [], None
    for t, text in segs:
        if start is None:
            start = t
        cur.append(text)
        if t - start >= every_s and re.search(r"[.?!]$", text):
            out.append((start, " ".join(cur)))
            cur, start = [], None
    if cur:
        out.append((start or 0, " ".join(cur)))
    return out


def write_notes(started: datetime.datetime, minutes: int, segs: list, summary: str | None, source: str) -> str:
    os.makedirs(LECTURE_DIR, exist_ok=True)
    path = os.path.join(LECTURE_DIR, f"{started:%Y-%m-%d %H%M} lecture.md")
    with open(path, "w", encoding="utf-8") as f:
        f.write(f"# Lecture — {started:%A %d %B %Y, %H:%M} ({minutes} min, "
                f"{'microphone' if source == 'mic' else 'PC audio'})\n\n")
        f.write("## Summary\n\n" + (summary or "_Ollama wasn't available — no summary._") + "\n\n")
        f.write("## Transcript\n\n")
        for t, text in _paragraphs(segs):
            f.write(f"**[{_stamp(t)}]** {text}\n\n")
    return path


def latest_notes() -> str | None:
    """The newest lecture notes file, or None."""
    if last_notes and os.path.exists(last_notes):
        return last_notes
    try:
        files = sorted(f for f in os.listdir(LECTURE_DIR) if f.endswith(".md"))
    except OSError:
        return None
    return os.path.join(LECTURE_DIR, files[-1]) if files else None


def _finish(rec: dict) -> None:
    global last_notes, transcribing
    transcribing = True
    try:
        rec["thread"].join(timeout=10)
        minutes = max(1, round((time.time() - rec["started"].timestamp()) / 60))
        size = os.path.getsize(rec["path"]) if os.path.exists(rec["path"]) else 0
        if size < _RATE * 2 * 5:                      # under 5 s of actual audio
            speak("The recording was silent. Nothing was playing" +
                  (", or the mic is muted." if rec["source"] == "mic" else "."))
            return
        t0 = time.time()
        segs = transcribe_file(rec["path"])
        log.info(f"Lecture transcribed: {len(segs)} segments in {time.time() - t0:.0f}s")
        if not segs:
            speak("I couldn't make out any speech in that recording.")
            return
        text = " ".join(s for _, s in segs)
        from handlers.files import summarize_text      # lazy: handlers don't import each other at load
        summary = summarize_text(text, "lecture", spoken=False)
        if summary and summary.startswith("AI is offline"):
            summary = None
        last_notes = write_notes(rec["started"], minutes, segs, summary, rec["source"])
        os.remove(rec["path"])
        log.info(f"Lecture notes: {last_notes}")
        msg = "Your lecture notes are ready. Say open my lecture notes."
        if not state.say_or_hold(msg):
            speak(msg)
    except Exception as e:
        log.error(f"Lecture transcription failed: {e}", exc_info=True)
        speak("I couldn't transcribe the lecture. The audio is kept in the JARVIS data folder.")
    finally:
        transcribing = False


def handle_lecture(action: str, source: str = "pc") -> None:
    global _rec
    if action == "start":
        with _lock:
            if _rec:
                speak("I'm already recording.")
                return
            started = datetime.datetime.now()
            rec = {"stop": threading.Event(), "source": source, "started": started,
                   "path": data(f"lecture_{started:%Y%m%d_%H%M%S}.wav")}
            rec["thread"] = threading.Thread(target=_record, args=(rec,), daemon=True, name="lecture-record")
            _rec = rec
        rec["thread"].start()
        time.sleep(0.8)
        if rec.get("error"):
            with _lock:
                _rec = None
            speak("I couldn't open the " + ("microphone." if source == "mic" else "PC audio."))
            return
        speak("Recording " + ("from the microphone." if source == "mic" else "what's playing on the PC.") +
              " Say stop recording when it's over.")
        return
    if action == "stop":
        with _lock:
            rec, _rec = _rec, None
        if not rec:
            speak("I'm not recording a lecture.")
            return
        rec["stop"].set()
        mins = max(1, round((time.time() - rec["started"].timestamp()) / 60))
        speak(f"Stopped after {mins} minute{'s' * (mins != 1)}. I'll transcribe it and tell you when the notes are ready.")
        threading.Thread(target=_finish, args=(rec,), daemon=True, name="lecture-transcribe").start()
        return
    if action == "status":
        if _rec:
            mins = round((time.time() - _rec["started"].timestamp()) / 60)
            speak(f"Recording for {mins} minute{'s' * (mins != 1)}.")
        elif transcribing:
            speak("I'm still transcribing the last lecture.")
        else:
            speak("I'm not recording.")
        return
    if action == "open":
        path = latest_notes()
        if not path:
            speak("You don't have any lecture notes yet.")
            return
        speak("Opening your lecture notes.")
        os.startfile(path)
