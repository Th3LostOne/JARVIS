"""Discord messages — "message alex on discord saying on in 5", then "send it".

Discord has no API for sending as your own account (bots post as the bot, and
scripting a user account is against Discord's rules), so this drives the desktop
app like a person would: Ctrl+K quick switcher → the person or channel → paste
the text into the box. Nothing is sent until you confirm ("send it"), and only if
Discord is in front *and* still on the same chat the draft was typed into.

Targets: a person ("alex" → @alex, DMs/friends) or a text channel
("the general channel", "#general" → #general).
"""
import ctypes
import logging
import re
import time

import state
import winfocus
from tts import speak

log = logging.getLogger("JARVIS")

_PENDING_TTL = 90
_KEYUP = 0x0002
_VK_CONTROL, _VK_MENU, _VK_RETURN = 0x11, 0x12, 0x0D
_VK_K, _VK_V, _VK_A, _VK_DELETE = 0x4B, 0x56, 0x41, 0x2E
_DISCORD_EXES = {"discord.exe", "discordptb.exe", "discordcanary.exe"}


# ── Window + keyboard ─────────────────────────────────────────────────────────
def _discord_window() -> int | None:
    """Discord's main window, matched by process (a browser tab can say 'Discord' too)."""
    import psutil
    import win32gui
    import win32process
    found = []

    def _cb(hwnd, _):
        title = win32gui.GetWindowText(hwnd)
        if not win32gui.IsWindowVisible(hwnd) or "discord" not in title.lower():
            return
        try:
            pid = win32process.GetWindowThreadProcessId(hwnd)[1]
            if psutil.Process(pid).name().lower() in _DISCORD_EXES:
                found.append(hwnd)
        except Exception:
            pass
    win32gui.EnumWindows(_cb, None)
    return found[0] if found else None


def _tap(*vks: int) -> None:
    """Press keys together (modifiers first), then release in reverse."""
    user32 = ctypes.windll.user32
    for vk in vks:
        user32.keybd_event(vk, 0, 0, 0)
    for vk in reversed(vks):
        user32.keybd_event(vk, 0, _KEYUP, 0)
    time.sleep(0.05)


def _paste(text: str) -> None:
    """Paste text (handles emoji/accents that key events can't), then restore the clipboard."""
    import pyperclip
    try:
        old = pyperclip.paste()
    except Exception:
        old = None
    pyperclip.copy(text)
    time.sleep(0.05)
    _tap(_VK_CONTROL, _VK_V)
    time.sleep(0.15)
    if old is not None:
        try:
            pyperclip.copy(old)
        except Exception:
            pass


def _title(hwnd: int) -> str:
    import win32gui
    return win32gui.GetWindowText(hwnd)


# ── Targets ───────────────────────────────────────────────────────────────────
def switcher_query(target: str) -> tuple:
    """("alex") → ("@alex", "alex");  ("the general channel") → ("#general", "general")."""
    t = re.sub(r"^(?:my|the)\s+", "", target.lower().strip())
    m = re.fullmatch(r"#?\s*(.+?)\s+(?:text\s+)?channel|#\s*(.+)", t)
    if m:
        name = (m.group(1) or m.group(2)).strip().replace(" ", "-")   # channels use dashes
        return "#" + name, name
    return "@" + t, t


def chat_from_title(title: str) -> str:
    """The open chat's name from Discord's window title, as shown there:
    "@alex - Discord" / "Discord | @alex" → "alex";
    "#general | My Server - Discord" / "Discord | #general | My Server" → "general"."""
    t = re.sub(r"^\s*(?:\(\d+\)|[•●])\s*", "", title or "")          # unread badge
    t = re.sub(r"\s+-\s+Discord\s*$", "", t)
    t = re.sub(r"^\s*Discord\s*\|\s*", "", t)
    if not t or t.strip().lower() == "discord":
        return ""
    return t.split(" | ")[0].strip().lstrip("@#").strip()


def _same_chat(label: str, title: str) -> bool:
    """Exact (case/punctuation-blind) match of the open chat to the one asked for —
    "alex" must not accept "alexander"."""
    norm = lambda s: re.sub(r"[^a-z0-9]", "", s.lower())
    return bool(norm(label)) and norm(label) == norm(chat_from_title(title))


def _open_chat(hwnd: int, query: str) -> None:
    _tap(_VK_CONTROL, _VK_K)               # quick switcher
    time.sleep(0.4)
    _paste(query)
    time.sleep(0.8)                        # let the results list fill in
    _tap(_VK_RETURN)
    time.sleep(1.0)                        # chat loads, message box gets focus


# ── Handlers ──────────────────────────────────────────────────────────────────
def handle_discord_message(target: str, text: str | None) -> None:
    query, label = switcher_query(target)
    hwnd = _discord_window()
    if not hwnd:
        speak("Discord isn't open.")
        return
    problem = None
    try:
        # Discord only takes typing in the foreground: borrow focus for the draft,
        # then hand you back to your game/window (unless you only asked to open the chat).
        with winfocus.borrowed(hwnd, give_back=bool(text)) as ok:
            if not ok:
                problem = "I couldn't bring Discord up."
            else:
                before = _title(hwnd)
                _open_chat(hwnd, query)
                after = _title(hwnd)
                # Discord titles the window after the open chat ("@alex - Discord",
                # "#general | Server - Discord"); if that didn't change to something with
                # the name in it, the switcher didn't find them — never type into a random chat.
                if not _same_chat(label, after):
                    log.info(f"Discord: switcher for {query!r} landed on {after!r} (was {before!r}).")
                    _tap(0x1B)                           # Esc: close the switcher if still open
                    problem = f"I couldn't find {label} on Discord."
                elif text:
                    _paste(text)
    except Exception as e:
        log.warning(f"Discord draft failed: {type(e).__name__}: {e}")
        problem = "Something went wrong opening that chat."
    if problem:
        speak(problem)
        return
    if not text:
        speak(f"Here's your chat with {label}.")
        return
    shown = chat_from_title(after) or label
    state.pending_message = {"app": "discord", "to": shown, "label": label, "text": text,
                             "title": after, "at": time.time()}
    speak(f"Discord message to {shown}: {text}. Say send it, or cancel.")
    log.info(f"Discord draft to {label} ({len(text)} chars) — awaiting confirmation.")


def handle_discord_send_pending(confirm: bool = True) -> None:
    pending = state.pending_message
    state.pending_message = None
    if not pending or time.time() - pending["at"] > _PENDING_TTL:
        speak("There's no message waiting to send." if confirm else "Nothing to cancel.")
        return
    try:
        hwnd = _discord_window()
        if not hwnd:
            speak("Discord isn't open anymore, so I didn't send it.")
            return
        # The title check needs no focus — refuse before borrowing it.
        if _title(hwnd) != pending["title"]:
            speak(f"Discord isn't on your chat with {pending['to']} anymore, so I didn't send it.")
            return
        acted = False
        with winfocus.borrowed(hwnd) as ok:
            if ok and _title(hwnd) == pending["title"]:
                if confirm:
                    _tap(_VK_RETURN)
                else:
                    _tap(_VK_CONTROL, _VK_A)
                    _tap(_VK_DELETE)
                acted = True
                time.sleep(0.2)
        if not acted:
            speak("I couldn't get to your Discord chat, so I didn't send it. "
                  "Your message is in the box — just press enter.")
            return
        speak(f"Sent to {pending['to']}." if confirm else "Okay, deleted it.")
        if confirm:
            log.info(f"Discord: sent to {pending['to']}.")
            from handlers import inbox            # lazy: handlers don't import each other at load
            inbox.await_reply("discord", pending["to"], pending.get("label", ""))
    except Exception as e:
        log.warning(f"Discord send failed: {type(e).__name__}: {e}")
        speak("Something went wrong sending that. The draft is still in Discord.")
