"""Choosing JARVIS's voice: online (Ryan) or one that runs on this PC (George, Alan)."""
import logging
import threading

import offline_voice
from tts import speak, speak_as

log = logging.getLogger("JARVIS")
_SAMPLE = "Good morning. It's minus three outside, and the 86 leaves in ten minutes."


def handle_voice(action: str) -> None:
    if action == "compare":
        have = [n for n in offline_voice.VOICES if offline_voice.ready(n)]
        if not have:
            speak("The offline voices aren't installed yet. Say use the George voice, and I'll download it.")
            return
        speak_as("online", f"This is Ryan, the online voice. {_SAMPLE}")
        for n in have:
            speak_as(n, f"This is {n.title()}, running on your PC. {_SAMPLE}")
        speak("To switch, say use the George voice, use the Alan voice, or use the online voice.")
        return
    if action == "online":
        offline_voice.choose("online")
        speak("Back to the online voice.")
        return
    if not offline_voice.package_ok():
        speak("The offline voice needs a package. Run the installer, then try again.")
        return
    if offline_voice.installed(action):
        offline_voice.choose(action)
        speak(f"This is {action.title()}. I'm speaking from your PC now.")
        return
    speak(f"I'll download that voice, about {offline_voice.VOICES[action]['mb']} megabytes. I'll switch when it's here.")

    def run():
        try:
            offline_voice.install(action)
            offline_voice.choose(action)
            speak(f"This is {action.title()}. I'm speaking from your PC now.")
        except Exception as e:
            log.warning(f"Voice download failed: {type(e).__name__}: {e}")
            speak("I couldn't download that voice.")
    threading.Thread(target=run, daemon=True, name="voice-download").start()
