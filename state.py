"""Shared mutable state — one module, imported everywhere that needs it."""
import threading
import time
import logging

from config import CONVO_TIMEOUT, CONVO_HISTORY_MAX

log = logging.getLogger("JARVIS")

# ── Protected by state_lock ───────────────────────────────────────────────────
_last_spoken: str | None          = None
_last_identified_song: dict | None = None
state_lock = threading.Lock()

# ── Conversational mode — protected by convo_lock ────────────────────────────
convo_active  = False
convo_expires = 0.0
convo_history: list = []
convo_lock = threading.Lock()

# ── TTS worker feedback ───────────────────────────────────────────────────────
jarvis_speaking   = False
jarvis_spoke_time = 0.0

# ── AI thinking flag ──────────────────────────────────────────────────────────
# True from the moment an AI query is dispatched until the reply is spoken
# (or cancelled).  Used by voice_listener to keep the interrupt window open.
ai_processing = False

# ── Events ───────────────────────────────────────────────────────────────────
shutdown_flag = threading.Event()   # set → abort the pending power action
power_pending: str | None = None    # label of a counting-down shutdown/restart/sleep

# ── A drafted message waiting for "send it" (handlers/whatsapp.py) ──────────
pending_message: dict | None = None

# ── Startup mode — first utterance needs no wake word ────────────────────────
startup_mode = True

# ── Party mode — disables the post-command follow-up listening window, so
# ambient conversation (e.g. a Discord call) never gets mistaken for a
# follow-up command. Every command then requires the wake word again.
party_mode = False

# ── Game watch (game_watch.py) — name of the running game, or None. While set,
# non-urgent announcements go to held_messages and are read out when it closes.
game_active: str | None = None
held_messages: list = []

# ── An action waiting for "yes" / "do it" (e.g. app updates) ─────────────────
# {"kind": "app_updates", "data": ..., "at": time.time()}
pending_action: dict | None = None

# ── Subnetting quiz in progress (handlers/study.py) ──────────────────────────
quiz: dict | None = None


def say_or_hold(text: str) -> bool:
    """Queue `text` for after the game if one is running. True if held."""
    if game_active:
        held_messages.append(text)
        log.info(f"Held until {game_active} closes: {text}")
        return True
    return False


def _expire_startup_mode():
    global startup_mode
    if startup_mode:
        startup_mode = False
        log.info("Startup mode expired: 20-second window elapsed with no speech.")


def start_startup_window(seconds: float = 20) -> None:
    """Begin the no-wake-word window once JARVIS is actually listening ("Online."),
    not at import — on a slow boot the import-time timer ran out before the mic was up."""
    t = threading.Timer(seconds, _expire_startup_mode)
    t.daemon = True
    t.start()


# ── Conversational mode helpers ───────────────────────────────────────────────
def convo_record(user_text: str, assistant_text: str | None) -> None:
    global convo_active, convo_expires, convo_history
    if party_mode:
        return
    with convo_lock:
        convo_active = True
        convo_expires = time.time() + CONVO_TIMEOUT
        convo_history.append({"role": "user", "content": user_text})
        if assistant_text:
            convo_history.append({"role": "assistant", "content": assistant_text})
        if len(convo_history) > CONVO_HISTORY_MAX:
            convo_history = convo_history[-CONVO_HISTORY_MAX:]
    log.info(f"Convo window open — {CONVO_TIMEOUT}s, {len(convo_history)} msgs in history.")


def convo_end() -> None:
    global convo_active, convo_expires, convo_history
    with convo_lock:
        was_active    = convo_active
        convo_active  = False
        convo_expires = 0.0
        convo_history = []
    if was_active:
        log.info("Conversational mode ended.")


def convo_get_history() -> list:
    with convo_lock:
        return list(convo_history)


def set_party_mode(enabled: bool) -> None:
    global party_mode
    party_mode = enabled
    if enabled:
        convo_end()
    log.info(f"Party mode {'enabled' if enabled else 'disabled'}.")
