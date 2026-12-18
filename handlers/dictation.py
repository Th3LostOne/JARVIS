"""Dictation mode: "start dictation" — everything you say is typed into the focused
window until "stop dictation". voice_listener sends each phrase here instead of to
process_command(); "Jarvis, <command>" still runs commands while dictating.

Whisper's own punctuation and capitals are kept (stt.transcribe(raw=True)); spoken
"new line", "comma", "period"… still work.
"""
import re
import time

import state
import hud_bridge
from logging_config import log
from tts import speak

_STOP_RE = re.compile(r"(?:jarvis\s+)?(?:stop|end|finish|exit|turn\s+off|cancel|quit)\s+(?:the\s+)?dictat(?:ion|ing)"
                      r"|(?:jarvis\s+)?dictation\s+off|(?:jarvis\s+)?(?:i'?m\s+)?done\s+dictating")
_last_char = "\n"
started_at = 0.0


def is_stop(text: str) -> bool:
    return bool(_STOP_RE.fullmatch(text.lower().strip(" .,!?")))


def format_phrase(raw: str, last_char: str) -> str:
    """One phrase → the text to type: spoken punctuation, spacing and capitals."""
    from handlers.system import _spoken_punctuation      # lazy: handlers don't import each other at load
    out = _spoken_punctuation(raw.strip())
    out = re.sub(r"\s*([.,?!:])(?:\s*[.,?!:])+", r"\1", out)          # "period." → "."
    out = re.sub(r"[ \t]*\n[ \t]*", "\n", out)
    if not out:
        return ""
    sentence_start = last_char in "\n.?!"
    if sentence_start and out[0].isalpha():
        out = out[0].upper() + out[1:]
    elif not sentence_start and out[0].isupper() and not re.match(r"I\b|[A-Z]{2}", out):
        out = out[0].lower() + out[1:]        # Whisper capitalises every phrase
    if last_char not in "\n " and out[0] not in ".,?!:\n":
        out = " " + out
    return out


def type_phrase(raw: str) -> None:
    global _last_char
    from handlers.system import _send_unicode
    out = format_phrase(raw, _last_char)
    if out:
        _send_unicode(out)
        _last_char = out[-1]
        log.info(f"✍ Dictated {len(out)} chars.")


def handle_dictation(on: bool) -> None:
    global _last_char, started_at
    if on:
        if state.dictation:
            speak("I'm already taking dictation.")
            return
        _last_char = "\n"
        started_at = time.time()
        speak("Dictation on. Say stop dictation when you're done.")
        state.dictation = True                  # after speaking, so the prompt itself isn't typed
        hud_bridge.publish(mode="DICTATION")
        log.info("Dictation started.")
        return
    if not state.dictation:
        speak("I wasn't taking dictation.")
        return
    state.dictation = False
    hud_bridge.publish(mode=None)
    mins = round((time.time() - started_at) / 60)
    log.info(f"Dictation stopped after {mins} min.")
    speak("Dictation off.")
