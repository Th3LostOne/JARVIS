"""Reminders on your phone through ntfy (https://ntfy.sh): time to leave, prayers, deadlines.

Off until you say "send reminders to my phone". There's no account: whoever knows the topic
name can read what's sent to it, so JARVIS makes a long random one, keeps it in its data
folder and never writes it to the log. NTFY_SERVER / NTFY_TOPIC / NTFY_TOKEN in
local_secrets.py point it at your own server or a protected topic instead.
"""
import json
import logging
import secrets
import threading
import time

import requests

from config import NTFY_SERVER, NTFY_TOPIC, NTFY_TOKEN, PHONE_PUSH
from paths import data, write_atomic
from tts import speak

log = logging.getLogger("JARVIS")
FILE = data("phone.json")
_RETRY = (0, 10, 60)                     # a reminder later than that is no use
_EASY = "abcdefghjkmnpqrstuvwxyz23456789"        # nothing that looks like something else when typed


def _load() -> dict:
    try:
        with open(FILE, encoding="utf-8") as f:
            st = json.load(f)
        return st if isinstance(st, dict) else {}
    except (OSError, ValueError):
        return {}


def topic() -> str:
    return NTFY_TOPIC or _load().get("topic", "")


def enabled() -> bool:
    return bool(_load().get("enabled") and topic())


def _new_topic() -> str:
    return "jarvis-" + "-".join("".join(secrets.choice(_EASY) for _ in range(4)) for _ in range(4))


def _send(title: str, text: str, urgent: bool) -> bool:
    """One delivery. The topic goes in the body, so it can't end up in a logged URL."""
    head = {"Authorization": f"Bearer {NTFY_TOKEN}"} if NTFY_TOKEN else {}
    try:
        r = requests.post(NTFY_SERVER, headers=head, timeout=10, json={
            "topic": topic(), "title": title, "message": text, "priority": 5 if urgent else 3})
        if r.ok:
            return True
        log.warning(f"Phone reminder refused: HTTP {r.status_code}")
    except requests.RequestException as e:
        log.warning(f"Phone reminder not sent: {type(e).__name__}")
    return False


def _deliver(title: str, text: str, urgent: bool) -> None:
    for wait in _RETRY:
        time.sleep(wait)
        if _send(title, text, urgent):
            log.info(f"\U0001f4f1 sent to phone: {title}")
            return


def push(kind: str, title: str, text: str, urgent: bool = False) -> None:
    """Send a reminder to the phone if that's on and `kind` is wanted (PHONE_PUSH). Returns at once."""
    if kind in PHONE_PUSH and enabled():
        threading.Thread(target=_deliver, args=(title, text, urgent), daemon=True, name="phone-push").start()


def handle_phone(action: str) -> None:
    st = _load()
    if action == "off":
        write_atomic(FILE, json.dumps({**st, "enabled": False}))
        speak("Okay, nothing goes to your phone any more.")
        return
    if action == "test":
        if not enabled():
            speak("Phone reminders are off. Say send reminders to my phone.")
        elif _send("JARVIS", "This is a test. Your phone is connected.", False):
            speak("Sent. It should be on your phone now.")
        else:
            speak("I couldn't send it. Check the internet connection.")
        return
    if not topic():
        st["topic"] = _new_topic()
    write_atomic(FILE, json.dumps({**st, "enabled": True}))
    log.info("Phone reminders on.")
    _show_setup(topic())


def _show_setup(name: str) -> None:
    """The topic name on the Command Center (it has to be typed on the phone once)."""
    import hud_bridge
    from handlers.transit import _open_hud_visible    # lazy
    copied = False
    try:
        import pyperclip
        pyperclip.copy(name)
        copied = True
    except Exception as e:
        log.debug(f"Topic not copied: {e}")
    host = NTFY_SERVER.split("://")[-1].rstrip("/")
    card = {"title": "PHONE REMINDERS", "subtitle": "NTFY", "caption": name, "text": "Phone reminders are on.",
            "body": "1. Install the free ntfy app on your phone.\n"
                    f"2. Tap +, and subscribe to the topic above{'' if host == 'ntfy.sh' else f' on {host}'}.\n"
                    "3. Say “test my phone”.\n\n"
                    "Keep the name to yourself: anyone who has it can read these reminders. "
                    "They're only sent while this PC is on."}
    import state
    shown = (not state.game_active and _open_hud_visible()
             and hud_bridge.show_card(card, seconds=300, force=True))
    speak("Phone reminders are on. Install the ntfy app, and subscribe to the name "
          + ("on screen. " if shown else "I've copied to your clipboard. " if copied else "in my phone settings file. ")
          + "Then say test my phone.")
