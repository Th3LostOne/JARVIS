"""WhatsApp Desktop — "message mom on whatsapp saying I'm on my way", then "send it".

There's no personal WhatsApp API, so this drives the desktop app: the
whatsapp://send link opens the chat with the text already in the box. Nothing is
sent until you confirm ("send it") — a misheard message never goes out on its own.
Sending = focus the WhatsApp Desktop window and press Enter, and only if that window is
really in front.

Numbers come from WHATSAPP_CONTACTS in local_secrets.py, or from memory
("remember mom's number is 613 555 1234").
"""
import ctypes
import logging
import os
import re
import time
import urllib.parse

import state
from config import WHATSAPP_CONTACTS
from tts import speak

log = logging.getLogger("JARVIS")

_PENDING_TTL = 90          # seconds a drafted message waits for "send it"
_VK_RETURN, _VK_MENU, _KEYUP = 0x0D, 0x12, 0x0002


# ── Contacts ──────────────────────────────────────────────────────────────────
def _digits(number: str) -> str | None:
    d = re.sub(r"\D", "", number or "")
    if len(d) == 10:                    # North American number without country code
        d = "1" + d
    return d if 8 <= len(d) <= 15 else None


def _lookup(name: str) -> tuple | None:
    """(display name, digits) from WHATSAPP_CONTACTS, else from personal memory."""
    key = re.sub(r"^(?:my|the)\s+", "", name.lower().strip())
    if key in WHATSAPP_CONTACTS:
        d = _digits(WHATSAPP_CONTACTS[key])
        return (key, d) if d else None
    import difflib
    close = difflib.get_close_matches(key, list(WHATSAPP_CONTACTS), n=1, cutoff=0.8)
    if close:
        d = _digits(WHATSAPP_CONTACTS[close[0]])
        return (close[0], d) if d else None
    try:
        from handlers.memory import recall
        for k in (f"{key}'s number", f"{key}'s phone number", f"{key} number",
                  f"{key}'s phone", f"{key}'s whatsapp"):
            hit = recall(k)
            if hit and _digits(hit[1]):
                return (key, _digits(hit[1]))
    except Exception as e:
        log.debug(f"WhatsApp memory lookup failed: {e}")
    return None


# ── Window focus ──────────────────────────────────────────────────────────────
def _whatsapp_window() -> int | None:
    """The desktop app's main window — matched by process, since a browser tab
    with WhatsApp Web has the same window title."""
    import psutil
    import win32gui
    import win32process
    found = []

    def _cb(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd) or not win32gui.GetWindowText(hwnd):
            return
        try:
            pid = win32process.GetWindowThreadProcessId(hwnd)[1]
            if psutil.Process(pid).name().lower() == "whatsapp.root.exe":
                found.append(hwnd)
        except Exception:
            pass
    win32gui.EnumWindows(_cb, None)
    return found[0] if found else None


def _focus(hwnd: int) -> bool:
    import win32con
    import win32gui
    user32 = ctypes.windll.user32
    if win32gui.IsIconic(hwnd):
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    # A tap of Alt lifts Windows' foreground lock for background processes.
    user32.keybd_event(_VK_MENU, 0, 0, 0)
    user32.keybd_event(_VK_MENU, 0, _KEYUP, 0)
    try:
        win32gui.SetForegroundWindow(hwnd)
    except Exception:
        pass
    time.sleep(0.3)
    return win32gui.GetForegroundWindow() == hwnd


# ── Handlers ──────────────────────────────────────────────────────────────────
def handle_whatsapp_message(name: str, text: str | None) -> None:
    contact = _lookup(name)
    if not contact:
        speak(f"I don't have a WhatsApp number for {name}. Tell me: remember {name}'s number is, "
              "then the number. Or add it to WHATSAPP_CONTACTS in local secrets.")
        return
    who, number = contact
    params = {"phone": number}
    if text:
        params["text"] = text
    try:
        os.startfile("whatsapp://send?" + urllib.parse.urlencode(params, quote_via=urllib.parse.quote))
    except OSError as e:
        log.warning(f"WhatsApp link failed: {e}")
        speak("I couldn't open WhatsApp.")
        return
    if not text:
        speak(f"Here's your chat with {who}.")
        return
    state.pending_message = {"app": "whatsapp", "to": who, "text": text, "at": time.time()}
    speak(f"Message to {who}: {text}. Say send it, or cancel.")
    log.info(f"WhatsApp draft to {who} ({len(text)} chars) — awaiting confirmation.")


def handle_send_pending(confirm: bool = True) -> None:
    pending = state.pending_message
    state.pending_message = None
    if not pending or time.time() - pending["at"] > _PENDING_TTL:
        speak("There's no message waiting to send." if confirm else "Nothing to cancel.")
        return
    if not confirm:
        speak("Okay, not sent. The draft is still in WhatsApp.")
        return
    try:
        hwnd = _whatsapp_window()
        if not hwnd or not _focus(hwnd):
            speak("I couldn't bring WhatsApp to the front, so I didn't send it. "
                  "Your message is in the box — just press enter.")
            return
        user32 = ctypes.windll.user32
        user32.keybd_event(_VK_RETURN, 0, 0, 0)
        user32.keybd_event(_VK_RETURN, 0, _KEYUP, 0)
        speak(f"Sent to {pending['to']}.")
        log.info(f"WhatsApp: sent to {pending['to']}.")
    except Exception as e:
        log.warning(f"WhatsApp send failed: {type(e).__name__}: {e}")
        speak("Something went wrong sending that. The draft is still in WhatsApp.")
