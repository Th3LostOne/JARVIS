"""New messages: "any new messages", "what's new on whatsapp", "who messaged me".

Discord and WhatsApp have no API for reading your own messages that's allowed
(a Discord user token is against its ToS), but both send Windows notifications.
Windows keeps those in its notification database, which we open read-only:
  %LOCALAPPDATA%\\Microsoft\\Windows\\Notifications\\wpndatabase.db
Phone Link's mirrored phone notifications (com.whatsapp / com.discord) count too.

A background thread (message-watch) copies new Discord/WhatsApp toasts into memory
every POLL seconds, so a message still counts after its pop-up is cleared from the
notification centre. Memory only: never written to disk, gone when JARVIS exits,
and message text is never logged. Other apps' notifications are never read.

Reply alerts: after you send someone a message through JARVIS ("send it"), the same
thread watches for their answer for REPLY_WATCH_S and says "Alex replied on Discord: …"
(held during a game, a card in quiet mode). One alert per message sent.

Only works while the apps' notifications are on (Discord also skips its pop-up while
you're looking at Discord). WhatsApp withdraws a chat's notifications once you read
it — that's treated as read here too.
"""
import logging
import os
import re
import sqlite3
import threading
import time
import xml.etree.ElementTree as ET

from tts import speak, show_or_say

log = logging.getLogger("JARVIS")

DB_PATH = os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Windows\Notifications\wpndatabase.db")
POLL = 20
KEEP_S = 24 * 3600
SAY_MAX = 5                      # messages read out; the card shows more
_FILETIME_EPOCH = 11644473600    # seconds from 1601-01-01 to 1970-01-01

_LABEL = {"whatsapp": "WhatsApp", "discord": "Discord"}
_buffer: dict = {}               # notification id → message dict
_reported: set = set()           # ids already read out
_awaiting: dict = {}             # (app, normalised name) → {"name", "since"}: replies wanted
REPLY_WATCH_S = 3 * 3600
_lock = threading.Lock()


def _app_of(primary_id: str) -> str | None:
    p = (primary_id or "").lower()
    if "whatsapp" in p:
        return "whatsapp"
    if "discord" in p:
        return "discord"
    return None


def parse_toast(xml: bytes | str) -> tuple[str, str] | None:
    """(title, body) from toast XML: the first <text> is the sender / chat, the rest the message."""
    try:
        root = ET.fromstring(xml)
    except ET.ParseError:
        return None
    texts = [(el.text or "").strip() for el in root.iter("text")
             if el.get("placement") != "attribution" and (el.text or "").strip()]
    if not texts:
        return None
    return texts[0], " ".join(texts[1:])


def is_server_message(app: str, title: str) -> bool:
    """Discord titles server messages "name (#channel, Server)"; DMs are just the name."""
    return app == "discord" and bool(re.search(r"\(#", title))


def _norm(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", (name or "").lower())


def await_reply(app: str, *names: str) -> None:
    """Announce the next message from this person / chat (any of `names`, as JARVIS knows them)."""
    now = time.time()
    with _lock:
        for n in {_norm(n) for n in names if _norm(n)}:
            _awaiting[(app, n)] = {"name": names[0], "since": now}


def reply_alerts(fresh: list, now: float | None = None) -> list:
    """Messages in `fresh` that answer a watched chat → [(message, spoken line)]; stops those watches."""
    now = now or time.time()
    out = []
    with _lock:
        for key in [k for k, w in _awaiting.items() if now - w["since"] > REPLY_WATCH_S]:
            _awaiting.pop(key)
        for m in sorted(fresh, key=lambda m: m["time"]):
            w = _awaiting.get((m["app"], _norm(m["title"])))
            if m["server"] or not w or m["time"] < w["since"] - 5:
                continue
            for key in [k for k, v in _awaiting.items() if v is w]:
                _awaiting.pop(key)
            body = _clip(m["body"], 200)
            out.append((m, f"{m['title']} replied on {_LABEL[m['app']]}"
                           + (f": {body}" if body else ".")))
    return out


def _connect():
    return sqlite3.connect(f"file:{DB_PATH}?mode=ro", uri=True, timeout=2)


def _read_db() -> tuple[dict, dict]:
    """({id: message} for current Discord/WhatsApp toasts, {app: badge count})."""
    msgs, badges = {}, {}
    con = _connect()
    try:
        handlers = {rid: _app_of(pid) for rid, pid in
                    con.execute("SELECT RecordId, PrimaryId FROM NotificationHandler")}
        ours = [rid for rid, app in handlers.items() if app]
        if not ours:
            return msgs, badges
        marks = ",".join("?" * len(ours))
        rows = con.execute(f"SELECT Id, HandlerId, Type, Payload, ArrivalTime FROM Notification "
                           f"WHERE HandlerId IN ({marks}) AND Type IN ('toast', 'badge')", ours)
        for nid, hid, kind, payload, arrival in rows:
            app = handlers[hid]
            if kind == "badge":
                m = re.search(rb'value="(\d+)"', payload or b"")
                if m:
                    badges[app] = badges.get(app, 0) + int(m.group(1))
                continue
            parsed = parse_toast(payload or b"")
            if not parsed:
                continue
            title, body = parsed
            when = (arrival or 0) / 1e7 - _FILETIME_EPOCH if arrival else time.time()
            msgs[nid] = {"id": nid, "app": app, "title": title, "body": body, "time": when,
                         "server": is_server_message(app, title)}
    finally:
        con.close()
    return msgs, badges


def _refresh() -> dict:
    """Merge the database into the buffer; returns the badge counts."""
    current, badges = _read_db()
    now = time.time()
    fresh = []
    with _lock:
        for nid, m in current.items():
            if nid not in _buffer:
                _buffer[nid] = m
                fresh.append(m)
        for nid in list(_buffer):
            m = _buffer[nid]
            gone = nid not in current
            if now - m["time"] > KEEP_S or (gone and m["app"] == "whatsapp" and not badges.get("whatsapp")):
                # WhatsApp withdraws notifications for chats you've opened: read already.
                _buffer.pop(nid)
                _reported.discard(nid)
    if fresh and _awaiting:
        _announce(reply_alerts(fresh, now))
    return badges


def _announce(alerts: list) -> None:
    import state
    for m, line in alerts:
        with _lock:
            _reported.add(m["id"])          # "any new messages" won't read it out again
        log.info(f"Reply alert ({m['app']}).")     # no names or text in the log
        if not state.say_or_hold(line):
            show_or_say(line, {"title": "Reply", "subtitle": f"{m['title']} · {_LABEL[m['app']]}",
                               "text": line, "big": _clip(m["body"], 80) or "…"})


def _loop() -> None:
    while True:                     # daemon thread: ends with JARVIS
        try:
            _refresh()
        except Exception as e:
            log.debug(f"message-watch: {e}")
        time.sleep(POLL)


def start_message_watch() -> None:
    threading.Thread(target=_loop, daemon=True, name="message-watch").start()


def _ago(ts: float) -> str:
    mins = int(max(0, time.time() - ts) // 60)
    if mins < 1:
        return "just now"
    if mins < 60:
        return f"{mins} min ago"
    return f"{mins // 60} h ago"


def _clip(text: str, n: int = 140) -> str:
    return text if len(text) <= n else text[:n - 1].rstrip() + "…"


def summarise(new: list, servers: int, app: str | None, badges: dict) -> tuple[str, dict]:
    """Spoken text + HUD card for these messages (oldest first)."""
    where = f" on {_LABEL[app]}" if app else ""
    if not new:
        text = f"No new messages{where}."
        wa = badges.get("whatsapp", 0) if app in (None, "whatsapp") else 0
        if wa:
            text += (f" WhatsApp shows {wa} unread chat{'s' * (wa != 1)}, but "
                     + ("its notification was" if wa == 1 else "their notifications were")
                     + " cleared, so I can't see what it says.")
        if servers:
            text += f" There {'is' if servers == 1 else 'are'} {servers} Discord server message{'s' * (servers != 1)}."
        return text, {"title": "Messages", "big": "0", "caption": f"new{where}", "text": text}
    counts = {}
    for m in new:
        counts[m["app"]] = counts.get(m["app"], 0) + 1
    n = len(new)
    head = f"{n} new message{'s' * (n != 1)}"
    if app is None and len(counts) > 1:
        head += " — " + ", ".join(f"{c} on {_LABEL[a]}" for a, c in counts.items())
    elif app is None:
        head += f" on {_LABEL[next(iter(counts))]}"
    else:
        head += where
    parts = [head + "."]
    for m in new[-SAY_MAX:]:
        src = f" on {_LABEL[m['app']]}" if app is None and len(counts) > 1 else ""
        parts.append(f"{m['title']}{src}: {_clip(m['body'], 200) or 'sent something'}.")
    if n > SAY_MAX:
        parts.insert(1, f"The latest {SAY_MAX}:")
    if servers:
        parts.append(f"Plus {servers} Discord server message{'s' * (servers != 1)}.")
    text = " ".join(parts)
    rows = [[{"t": _LABEL[m["app"]], "color": "green" if m["app"] == "whatsapp" else "dim"},
             _clip(m["title"], 32), _clip(m["body"]), {"t": _ago(m["time"]), "color": "dim"}]
            for m in reversed(new[-20:])]
    card = {"title": "New messages", "subtitle": head, "rows": rows,
            "cols": [[0.14, "w"], [0.2, "w"], [0.52, "w"], [0.14, "e"]], "text": text}
    return text, card


def handle_new_messages(app: str | None = None) -> None:
    try:
        badges = _refresh()
    except Exception as e:
        log.warning(f"New messages: couldn't read Windows notifications: {e}")
        speak("I couldn't read your notifications.")
        return
    with _lock:
        pending = sorted((m for m in _buffer.values()
                          if m["id"] not in _reported and (app is None or m["app"] == app)),
                         key=lambda m: m["time"])
    new = [m for m in pending if not m["server"]]
    servers = sum(1 for m in pending if m["server"])
    text, card = summarise(new, servers, app, badges)
    log.info(f"New messages: {len(new)} new, {servers} server ({app or 'all apps'}).")  # no contents
    show_or_say(text, card)
    with _lock:
        _reported.update(m["id"] for m in pending)


def database_readable() -> tuple[bool, str]:
    """For diagnostics."""
    try:
        con = _connect()
        con.execute("SELECT count(*) FROM Notification").fetchone()
        con.close()
        return True, "readable"
    except Exception as e:
        return False, f"{type(e).__name__}: {e}"
