"""Command Center (HUD) — opened only on request: voice ("show commands") or tray."""
import logging
import random

import hud_bridge
from tts import speak

log = logging.getLogger("JARVIS")


def handle_hud(action: str) -> None:
    if action == "close":
        if hud_bridge.close_hud():
            speak(random.choice(["Closing the command center.", "Command center closed."]))
        else:
            speak("The command center isn't open.")
        log.info("HUD close requested.")
        return
    if hud_bridge.open_hud():
        speak(random.choice(["Here's what I can do.", "Command center up.",
                             "Bringing up the command center."]))
        log.info("HUD opened.")
    else:
        speak("I couldn't open the command center.")
