"""Command Center (HUD) — opened only on request: voice ("show commands") or tray."""
import logging

import hud_bridge
from tts import speak

log = logging.getLogger("JARVIS")


def handle_hud(action: str) -> None:
    if action == "close":
        if hud_bridge.close_hud():
            pass
        else:
            speak("The command center isn't open.")
        log.info("HUD close requested.")
        return
    if hud_bridge.open_hud():
        log.info("HUD opened.")
    else:
        speak("I couldn't open the command center.")


# ── Cards on the Command Center ───────────────────────────────────────────────
_READ_BACK_S = 120     # "read it out" still works this long after a card went away


def handle_card(action: str) -> bool:
    """read / pin / hide the info card. False when there's no card to act on
    (the dispatcher then falls back, e.g. "read it out loud" → selected text)."""
    import time
    card = hud_bridge.card_on_screen()
    if action == "read":
        if card is None:
            last = hud_bridge.last_card()
            if last and time.time() - last.get("id", 0) < _READ_BACK_S:
                card = last
        if not card or not card.get("text"):
            return False
        speak(card["text"])
        return True
    if action == "pin":
        if hud_bridge.pin_card():
            log.info("Card pinned.")
            return True
        speak("There's nothing on the screen to keep up.")
        return False
    if hud_bridge.hide_card():
        log.info("Card dismissed.")
        return True
    speak("There's nothing on the screen.")
    return False


def handle_quiet_mode(on: bool) -> None:
    import state
    state.quiet_mode = on
    log.info(f"Quiet mode {'on' if on else 'off'}.")
    speak("Quiet mode on. I'll put answers on the screen." if on
          else "Quiet mode off. I'll talk again.")


def handle_resume_speech() -> None:
    """'Carry on' — the rest of an answer that was cut off."""
    import time
    import state
    rs = state.resume_speech
    if not rs or time.time() - rs[1] > 300:
        speak("I wasn't in the middle of anything.")
        return
    state.resume_speech = None
    speak(rs[0])
