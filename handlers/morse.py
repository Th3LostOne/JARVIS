"""Morse code by voice: "open the morse code translator", "translate hello to morse",
"what's sos in morse code", "decode dot dot dot space dash dash dash".

Answers go in the pop-out window (morse_app.py) — spoken morse is no use — and the
morse is beeped out once JARVIS has finished talking.
"""
import logging
import os
import subprocess
import sys

import morse_code as mc
import morse_app
from config import BASE_DIR
from tts import speak, _tts_queue

log = logging.getLogger("JARVIS")

_APP = os.path.join(BASE_DIR, "morse_app.py")


def _launch() -> bool:
    if morse_app.running():
        return True
    exe = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    if not os.path.exists(exe):
        exe = sys.executable
    try:
        subprocess.Popen([exe, _APP],
                         creationflags=subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP)
        return True
    except Exception as e:
        log.error(f"Morse window failed to start: {e}")
        return False


def _show(text: str, play: bool) -> bool:
    try:
        morse_app.write_request(text, play)
    except OSError as e:
        log.error(f"Morse request failed: {e}")
        return False
    return _launch()


def handle_morse(action: str, text: str | None = None) -> None:
    text = (text or "").strip()
    if action == "open" or not text:
        if _show("", False):
            speak("Morse code translator.")
        else:
            speak("I couldn't open the Morse window.")
        return
    if action == "decode":
        morse = mc.from_speech(text) if mc.spoken_symbols(text) else mc.normalise(text)
        plain = mc.decode(morse)
        if not plain or set(plain) <= {"?", " "}:
            speak("I couldn't read that as Morse. Say a gap word like space between letters.")
            return
        _show(morse, False)
        speak(f"That spells {plain}.")
        return
    code = mc.encode(text)
    if not code:
        speak("I can't write that in Morse.")
        return
    log.info(f"Morse: {text!r} → {code}")
    speak(f"Here's {text} in Morse.")
    _tts_queue.join()                 # beep after the sentence, not over it
    if not _show(text, True):
        speak("I couldn't open the Morse window.")
