"""WhatsApp Desktop — "message mom on whatsapp saying I'm on my way", then "send it".

There's no personal WhatsApp API, so this drives the desktop app, two ways:
  • Saved number (WHATSAPP_CONTACTS in local_secrets.py, or "remember mom's number
    is …"): the whatsapp://send link opens the chat with the text already in the box.
    Works for people who aren't in your contacts too.
  • Anyone else: search WhatsApp's own chat list for the name (like typing it in the
    search box yourself), open the top hit, and check the chat header really is that
    person before typing anything. Uses UI Automation — WhatsApp Desktop is a WebView2
    page, so its search box, chat header and message box are readable.
WhatsApp only takes typing while it's the foreground window, so it's brought up for about
 a second and then you're handed back to the window/game you were in (winfocus.py).
 Nothing is sent until you confirm ("send it"), and only if WhatsApp is in front, still on
the chat the draft was typed into, with its message box found.
"""
import difflib
import logging
import os
import re
import time
import urllib.parse

import state
import winfocus
from config import WHATSAPP_CONTACTS, APP_SHELL_ALIAS
from tts import speak

log = logging.getLogger("JARVIS")

_PENDING_TTL = 90          # seconds a drafted message waits for "send it"
_SEARCH_BOX = "Search or start a new chat"


# ── Contacts ──────────────────────────────────────────────────────────────────
def _digits(number: str) -> str | None:
    d = re.sub(r"\D", "", number or "")
    if len(d) == 10:                    # North American number without country code
        d = "1" + d
    return d if 8 <= len(d) <= 15 else None


def _clean_name(name: str) -> str:
    return re.sub(r"^(?:my|the)\s+", "", name.lower().strip())


def _lookup(name: str) -> tuple | None:
    """(display name, digits) from WHATSAPP_CONTACTS, else from personal memory."""
    key = _clean_name(name)
    if key in WHATSAPP_CONTACTS:
        d = _digits(WHATSAPP_CONTACTS[key])
        return (key, d) if d else None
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


def name_matches(spoken: str, chat_name: str) -> bool:
    """Is the opened chat the person that was asked for? 'alex' ↔ 'Alex Smith 🙂',
    'mom' ↔ 'Mom', 'john' ✗ 'Johnny's Pizza'. Every spoken word must match a word
    of the chat name (exactly, or as a close STT-style mishearing)."""
    want = re.findall(r"[a-z0-9]+", _clean_name(spoken))
    have = re.findall(r"[a-z0-9]+", chat_name.lower())
    if not want or not have:
        return False
    return all(any(w == h or (len(w) > 3 and abs(len(w) - len(h)) <= 1        # sara ↔ sarah,
                              and difflib.SequenceMatcher(None, w, h).ratio() >= 0.8)  # not john ↔ johnny
                   for h in have) for w in want)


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


def _show_whatsapp() -> int | None:
    """WhatsApp's window (not focused), opening it from the tray / launching it if needed."""
    hwnd = _whatsapp_window()
    if not hwnd:
        try:
            os.startfile(APP_SHELL_ALIAS["whatsapp"])
        except (OSError, KeyError) as e:
            log.warning(f"WhatsApp launch failed: {e}")
            return None
        for _ in range(20):
            time.sleep(0.5)
            hwnd = _whatsapp_window()
            if hwnd:
                time.sleep(1.5)          # let the chat list load
                break
    return hwnd


# ── Reading / driving the WhatsApp page (UI Automation) ───────────────────────
def _page(hwnd: int):
    import uiautomation as auto
    doc = auto.ControlFromHandle(hwnd).DocumentControl(searchDepth=14, AutomationId="RootWebArea")
    return doc if doc.Exists(3) else None


def _open_chat(doc) -> object | None:
    """The open chat's panel (#main), or None."""
    main = doc.GroupControl(searchDepth=30, AutomationId="main")
    return main if main.Exists(1) else None


def _chat_name(main) -> str:
    """Name in the open chat's header — the first text in #main."""
    import uiautomation as auto
    for c, _ in auto.WalkControl(main, maxDepth=10):
        if c.ControlTypeName == "TextControl" and (c.Name or "").strip():
            return c.Name.strip()
    return ""


def _message_box(main):
    box = main.EditControl(searchDepth=25)
    return box if box.Exists(1) else None


def _paste(text: str) -> None:
    """Paste text (emoji/accents survive), then restore the clipboard."""
    import pyperclip
    import uiautomation as auto
    try:
        old = pyperclip.paste()
    except Exception:
        old = None
    pyperclip.copy(text)
    time.sleep(0.05)
    auto.SendKeys("{Ctrl}v", waitTime=0.15)
    if old is not None:
        try:
            pyperclip.copy(old)
        except Exception:
            pass


def _search_and_open(doc, name: str) -> str | None:
    """Type the name into WhatsApp's search, open the top hit, return the chat's name."""
    import uiautomation as auto
    box = doc.EditControl(searchDepth=30, Name=_SEARCH_BOX)
    if not box.Exists(2):
        return None
    box.SetFocus()
    time.sleep(0.2)
    auto.SendKeys("{Ctrl}a{Delete}", waitTime=0.1)
    _paste(name)
    # Wait for a result whose name really matches, then open *that* one — Enter
    # opens whatever's on top, which right after a restore is still the old list.
    hit = None
    for _ in range(12):
        time.sleep(0.35)
        hit = _matching_result(doc, name)
        if hit:
            break
    if not hit:
        auto.SendKeys("{Esc}", waitTime=0.05)
        return None
    _activate(hit)
    for _ in range(8):
        time.sleep(0.3)
        main = _open_chat(doc)
        if main and name_matches(name, _chat_name(main)):
            break
    main = _open_chat(doc)
    return _chat_name(main) if main else None


def _matching_result(doc, name: str):
    """The search-results text naming this person (exact name preferred)."""
    import uiautomation as auto
    side = doc.GroupControl(searchDepth=30, AutomationId="pane-side")
    if not side.Exists(0.5):
        return None
    best = None
    for c, _ in auto.WalkControl(side, maxDepth=14):
        n = (c.Name or "").strip()
        if c.ControlTypeName != "TextControl" or not n or len(n.split()) > 6:
            continue
        if n.lower() == name.lower():
            return c
        if best is None and name_matches(name, n):
            best = c
    return best


def _activate(ctrl) -> None:
    """Open a chat row: its accessible default action (no mouse), else a click."""
    p = ctrl
    for _ in range(8):
        try:
            la = p.GetLegacyIAccessiblePattern()
            if la.DefaultAction:
                la.DoDefaultAction()
                return
        except Exception:
            pass
        p = p.GetParentControl()
        if p is None:
            break
    ctrl.Click(simulateMove=False)


def _draft_by_search(name: str, text: str | None) -> None:
    """Search WhatsApp for the name and type the draft. Returns focus to whatever you
    were using afterwards (unless you only asked to open the chat)."""
    import uiautomation as auto
    spoken = _clean_name(name)
    problem = None
    with auto.UIAutomationInitializerInThread():
        hwnd = _show_whatsapp()
        if not hwnd:
            speak("I couldn't open WhatsApp.")
            return
        with winfocus.borrowed(hwnd, give_back=bool(text)) as ok:
            doc = _page(hwnd) if ok else None
            chat = _search_and_open(doc, spoken) if doc else None
            if not ok:
                problem = "I couldn't bring WhatsApp up."
            elif doc is None:
                problem = "WhatsApp isn't ready yet. Try again in a second."
            elif not chat or not name_matches(spoken, chat):
                log.info(f"WhatsApp: search for {spoken!r} opened {chat!r} — not a match.")
                problem = f"I couldn't find {spoken} in WhatsApp."
            elif text:
                main = _open_chat(doc)
                box = _message_box(main) if main else None
                if box is None:
                    problem = "I opened the chat but couldn't find the message box."
                else:
                    box.SetFocus()
                    time.sleep(0.2)
                    _paste(text)
    if problem:
        speak(problem)
        return
    if not text:
        speak(f"Here's your chat with {chat}.")
        return
    state.pending_message = {"app": "whatsapp", "to": chat, "text": text,
                             "chat": chat, "at": time.time()}
    speak(f"Message to {chat}: {text}. Say send it, or cancel.")
    log.info(f"WhatsApp draft (search) ({len(text)} chars) — awaiting confirmation.")


def _current_chat(hwnd: int) -> str:
    """Header name of the chat WhatsApp has open, or ""."""
    try:
        import uiautomation as auto
        with auto.UIAutomationInitializerInThread():
            doc = _page(hwnd)
            main = _open_chat(doc) if doc else None
            return _chat_name(main) if main else ""
    except Exception as e:
        log.info(f"WhatsApp: couldn't read the open chat ({type(e).__name__}).")
        return ""


# ── Handlers ──────────────────────────────────────────────────────────────────
def handle_whatsapp_message(name: str, text: str | None) -> None:
    contact = _lookup(name)
    if not contact:
        try:
            _draft_by_search(name, text)
        except Exception as e:
            log.warning(f"WhatsApp search draft failed: {type(e).__name__}: {e}")
            speak("Something went wrong opening that chat in WhatsApp.")
        return
    who, number = contact
    params = {"phone": number}
    if text:
        params["text"] = text
    import win32gui
    prev = win32gui.GetForegroundWindow()
    try:
        os.startfile("whatsapp://send?" + urllib.parse.urlencode(params, quote_via=urllib.parse.quote))
    except OSError as e:
        log.warning(f"WhatsApp link failed: {e}")
        speak("I couldn't open WhatsApp.")
        return
    if not text:
        speak(f"Here's your chat with {who}.")
        return
    time.sleep(2.5)                      # chat opens with the text in the box
    hwnd = _whatsapp_window()
    chat = _current_chat(hwnd) if hwnd else ""
    if not chat:
        speak(f"WhatsApp didn't open your chat with {who}, so there's nothing to send.")
        log.info(f"WhatsApp: link for {who} didn't open a readable chat.")
        return
    if prev and hwnd and prev != hwnd and win32gui.IsWindow(prev):
        import win32con
        win32gui.ShowWindow(hwnd, win32con.SW_SHOWMINNOACTIVE)
        winfocus.focus(prev)             # back to what you were doing
    state.pending_message = {"app": "whatsapp", "to": who, "text": text,
                             "chat": chat, "at": time.time()}
    speak(f"Message to {who}: {text}. Say send it, or cancel.")
    log.info(f"WhatsApp draft to {who} ({len(text)} chars) — awaiting confirmation.")


def handle_send_pending(confirm: bool = True) -> None:
    pending = state.pending_message
    state.pending_message = None
    if not pending or time.time() - pending["at"] > _PENDING_TTL:
        speak("There's no message waiting to send." if confirm else "Nothing to cancel.")
        return
    try:
        import uiautomation as auto
        outcome = None
        with auto.UIAutomationInitializerInThread():
            hwnd = _whatsapp_window()
            if not hwnd:
                speak("WhatsApp isn't open anymore, so I didn't send it.")
                return
            with winfocus.borrowed(hwnd) as ok:
                if not ok:
                    outcome = ("I couldn't bring WhatsApp up, so I didn't do anything. "
                               "Your message is still in the box.")
                else:
                    box = None
                    doc = _page(hwnd)
                    main = _open_chat(doc) if doc else None
                    if not pending.get("chat") or not main or _chat_name(main) != pending["chat"]:
                        # Only act if WhatsApp is still on the chat the draft was typed into.
                        outcome = (f"WhatsApp isn't on your chat with {pending['to']} anymore, "
                                   "so I didn't send it.")
                    else:
                        box = _message_box(main) if main else None
                        if box:
                            box.SetFocus()
                            time.sleep(0.15)
                        if not confirm:
                            if box:
                                auto.SendKeys("{Ctrl}a{Delete}", waitTime=0.1)
                                outcome = "Okay, deleted it."
                            else:
                                outcome = "Okay, not sent. The draft is still in WhatsApp."
                        elif not box:
                            outcome = ("I couldn't find the message box, so I didn't send it. "
                                       "Your message is still in WhatsApp.")
                        else:
                            auto.SendKeys("{Enter}", waitTime=0.1)
                            time.sleep(0.3)
                            outcome = f"Sent to {pending['to']}."
                            log.info("WhatsApp: message sent.")
                            from handlers import inbox    # lazy: handlers don't import each other at load
                            inbox.await_reply("whatsapp", pending.get("chat") or pending["to"], pending["to"])
        speak(outcome)
    except Exception as e:
        log.warning(f"WhatsApp send failed: {type(e).__name__}: {e}")
        speak("Something went wrong sending that. The draft is still in WhatsApp.")
