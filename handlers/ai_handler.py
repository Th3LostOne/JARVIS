"""Ollama AI backend."""
import datetime
import json
import logging
import os
import re
import subprocess
import threading
import time

import requests

from logging_config import _NO_WINDOW
from config import (
    OLLAMA_URL, OLLAMA_CHAT_URL, OLLAMA_MODEL, OLLAMA_HOST, OLLAMA_KEEP_ALIVE,
    OLLAMA_ROUTE_TEMPERATURE, TMDB_API_KEY, AI_MISS_LOG, AI_MISS_LOG_MAX,
    WOLFRAM_APP_ID, TEMP_UNIT,
)
from paths import data as _data_path
from tts import speak, _ai_cancelled

log = logging.getLogger("JARVIS")

# ── Missed-phrase log ─────────────────────────────────────────────────────────
# One JSON line per phrase the parser sent to the AI:
#   routed   — the AI ran it as `cmd` (a parser rule could catch it directly)
#   refused  — the AI picked `cmd` but JARVIS wouldn't run it (blocked / filtered / unknown)
#   answered — the AI answered it as conversation (a real question, or a missed command)
# Only what was heard and the command picked; the AI's answers are never stored.
MISS_LOG = _data_path("ai_misses.jsonl")
_miss_lock = threading.Lock()


def log_miss(heard: str, kind: str, cmd: str | None = None) -> None:
    if not AI_MISS_LOG or not heard.strip():
        return
    entry = {"t": datetime.datetime.now().isoformat(timespec="seconds"), "kind": kind,
             "heard": heard.strip(), "model": OLLAMA_MODEL}
    if cmd:
        entry["cmd"] = cmd
    try:
        with _miss_lock:
            with open(MISS_LOG, "a", encoding="utf-8") as f:
                f.write(json.dumps(entry, ensure_ascii=False) + "\n")
            if os.path.getsize(MISS_LOG) > AI_MISS_LOG_MAX * 400:     # trim now and then
                with open(MISS_LOG, encoding="utf-8") as f:
                    lines = f.readlines()[-AI_MISS_LOG_MAX:]
                tmp = MISS_LOG + ".tmp"
                with open(tmp, "w", encoding="utf-8") as f:
                    f.writelines(lines)
                os.replace(tmp, MISS_LOG)
    except OSError as e:
        log.debug(f"Missed-phrase log write failed: {e}")

_SYSTEM_PROMPT_BASE = (
    "You are JARVIS, a helpful voice assistant. Reply in 1-2 sentences maximum. "
    "No markdown, no bullet points, no lists. Voice interface — be brief and direct. "
    "You are a real assistant on the user's Windows PC, not a fictional character: "
    "never role-play, never mention Tony Stark, Iron Man, Marvel, the Avengers or any "
    "movie lore, and never call the user Mr. Stark or Tony."
)

# llama3 hears "JARVIS" and drifts into Marvel role-play despite the prompt, so
# replies are scrubbed too — unless the user actually asked about that stuff.
_LORE_RE = re.compile(
    r"\b(?:(?:tony|howard|mr\.?|mister)\s+stark|stark\s+(?:industries|tower|expo)|iron\s*-?\s*man|marvel\s+(?:studios|comics|cinematic|universe|movies?)|mcu|avengers?|arc\s+reactor|pepper\s+potts"
    r"|ultron|rhodey|happy\s+hogan|thanos|infinity\s+stones?)\b",
    re.IGNORECASE,
)
_LORE_ADDRESS_RE = re.compile(r",?\s*\b(?:mr\.?|mister|master)\s+stark\b,?|,\s*tony\b", re.IGNORECASE)


def _strip_lore(reply: str, prompt: str) -> str:
    if _LORE_RE.search(prompt):
        return reply                        # the user asked about it — leave the answer alone
    reply = _LORE_ADDRESS_RE.sub("", reply)
    sentences = re.split(r"(?<=[.!?])\s+", reply)
    kept = [s for s in sentences if not _LORE_RE.search(s)]
    out = " ".join(kept).strip()
    if out != reply.strip():
        log.info("Removed Marvel role-play from the AI reply.")
    return out


# ── Command routing ───────────────────────────────────────────────────────────
# Phrases the parser didn't recognise reach the AI. It also sees every known
# command, so "crank the music" comes back as "CMD: volume up" and gets run as
# that command — same single request, no extra round-trip.
# Never reachable this way: anything that powers off, reboots or deletes.
ROUTE_BLOCKED = {"shutdown", "restart", "sleep", "restart_jarvis", "restart_app", "recycle_bin",
                 "clear_notes", "send_pending", "ai", "confirm", "mode_edit", "redo",
                 "layout", "clip_history", "schedule", "dictation",
                 "open_secrets",             # puts your keys on screen: only when you ask for it
                 "phone", "voice",           # sends reminders off this PC / changes JARVIS's voice
                 # closes or deletes things — only when you say it yourself
                 "close_app", "close_sequence", "forget_fact", "cancel_reminder", "tab_close_current",
                 "tab_close_others", "tab_close_named",
                 # end your evening or lock you out — "i'm feeling tired" became goodnight
                 "goodnight", "lock", "monitors_off"}


def _command_list() -> str:
    """The catalog for the AI. Descriptions are cut to their first part: in full, the prompt no longer
    fits the 4,096-token context, and the short list routed at least as well in tools/ai_bench.py."""
    import command_catalog
    lines = []
    for *_, phrase, desc, intent in command_catalog.iter_commands():
        if intent == "movie" and not TMDB_API_KEY:
            continue                        # it answers those itself
        if intent and intent not in ROUTE_BLOCKED:
            short = re.split(r" — | \(|;", desc)[0]
            lines.append(f"- {phrase} ({short})")
    return "\n".join(lines)


_ROUTER_PROMPT = (
    "\n\nYou also control the user's PC. These are the commands you can run "
    "([brackets] are slots to fill in):\n" + _command_list() + "\n\n"
    "If the user wants you to DO something one of these commands does — even if they "
    "word it differently — reply with ONLY one line: CMD: <the command, worded exactly "
    "as listed, with [slots] replaced by what the user said>. Examples: "
    "'crank it up' -> CMD: volume up; 'fire up discord' -> CMD: open discord; "
    "'is it gonna be cold tomorrow' -> CMD: weather tomorrow. "
    "You CANNOT see live information: prices, weather, the calendar, assignments, files, "
    "exchange rates, sports results or how the PC is doing. Never make it up — use the "
    "command that looks it up. Examples: 'is bitcoin up today' -> CMD: price of bitcoin; "
    "'what homework is due' -> CMD: what's due this week; 'do i need a jacket' -> "
    "CMD: what's the weather; 'how many dollars is 20 euro' -> CMD: convert 20 euros to us dollars; "
    "'why is my pc slow' -> CMD: system status. "
    "If you are not sure which command they mean, do NOT guess one — answer normally. "
    "If it is a question or chat rather than a command, just answer it normally "
    "and never write CMD."
)

_CMD_RE = re.compile(r"^\s*CMD:\s*(.+?)\s*$", re.IGNORECASE | re.MULTILINE)


def command_from_reply(reply: str) -> str | None:
    """The command phrase if the AI chose to run a command, else None."""
    m = _CMD_RE.search(reply or "")
    if not m:
        return None
    cmd = m.group(1).strip().strip("'\"`.").lower()
    return None if "[" in cmd else cmd     # an unfilled slot is useless


_ROUTE_STOP = {"the", "a", "an", "to", "of", "on", "in", "for", "my", "me", "it", "is", "and",
               "please", "can", "you", "could", "would", "will", "what", "whats", "what's", "this",
               "that", "i", "do", "be", "jarvis", "some", "your", "with", "at", "from"}


# What llama3 grabbed when it was unsure (the first catalog entries, "stop"). These only
# run when what was said shares a word with them.
_ROUTE_SUSPECT = {"hud", "card", "quiet_mode", "party_mode", "resume_speech", "abort",
                  "repeat_last"}


# Commands about one named thing: the routed phrase must name what was said, not just share the verb.
_ROUTE_NAMED = {"find_file", "pin", "claude_code"}
_ROUTE_GENERIC = {"open", "show", "launch", "folder", "file", "files"}
_ROUTE_VERBS = {"open", "find", "show", "get", "pull", "up", "bring", "file", "document", "doc", "main"}


def route_plausible(heard: str, cmd: str, intent: str | None = None) -> bool:
    """llama3 fell back to the first catalog entry ("show commands") or a random one when
    unsure — "please" became quiet mode, "path to jarvis" opened the HUD. A routed command
    runs if it shares a real word (or word stem) with what was said; without one, only when
    the request was a real sentence (3+ content words: "i need my web browser" → open brave)
    and the command isn't one of those fallbacks."""
    def words(s):
        return {w for w in re.findall(r"[a-z0-9']+", s.lower()) if w not in _ROUTE_STOP and len(w) > 1}
    h, c = words(heard), words(cmd)
    if intent in _ROUTE_NAMED:
        # "open the local secrets file" → "open my resume": sharing "open" isn't enough
        h, c = h - _ROUTE_VERBS, c - _ROUTE_VERBS
        return bool(h & c) or any(len(a) >= 4 and len(b) >= 4 and a[:4] == b[:4] for a in h for b in c)
    if intent and intent.startswith("bus") and re.search(r"\b\d{1,3}\b", heard):
        return True             # "show me the 86" → bus times: the number is the route
    # Sharing only "open" or "show" says nothing about *what*: that let "open local secrets" start
    # Claude Code and "open folder" open Downloads.
    h, c = h - _ROUTE_GENERIC, c - _ROUTE_GENERIC
    if h & c or any(len(a) >= 4 and len(b) >= 4 and (a.startswith(b[:4]) or b.startswith(a[:4]))
                    for a in h for b in c):
        return True
    if re.search(r"\w-\s*$", heard.strip()):
        return False        # "let's get all c-": cut off mid-word — a guess at half a sentence
    return len(h) >= 3 and intent is not None and intent not in _ROUTE_SUSPECT


def _system_prompt(route: bool = False) -> str:
    # The model has no clock — without this it guesses the date from its training cutoff.
    # Date goes last: everything before it is identical between calls, so Ollama
    # reuses its cached prompt and the long command list costs nothing after the first.
    now = datetime.datetime.now()
    return (f"{_SYSTEM_PROMPT_BASE}{_ROUTER_PROMPT if route else ''} Current date and time: "
            f"{now.strftime('%A, %B')} {now.day}, {now.year}, {now.strftime('%I:%M %p')}.")


# ── Wolfram|Alpha (optional, free key) ────────────────────────────────────────
# Only for self-contained factual questions; anything with a pronoun may lean on
# conversation context that Wolfram can't see, so Ollama keeps those.
_FACTUAL_RE = re.compile(
    r"^(?:what(?:'s|\s+is|\s+are|\s+was)|when|where|which|who\s+(?:is|was|invented|wrote|discovered)"
    r"|how\s+(?:many|much|far|old|tall|long|big|fast|hot|cold|high|deep|heavy|large))\b"
)
_CONTEXT_WORDS_RE = re.compile(r"\b(?:he|she|it|they|him|her|them|that|this|those|these|you|your|i|my|me)\b")


# Commands that only look something up: when the AI routes a factual question to one of
# these ("how many calories in a banana" → "search for calories in a banana") and Wolfram
# has the answer, the answer is spoken instead of opening a search.
LOOKUP_INTENTS = {"web_search", "wikipedia", "define"}

# "… at 1:34 P.M. Eastern Standard Time, Sunday, December 20, 2026" — Wolfram stamps live
# values (moon distance, prices) with the moment; nobody needs that read out.
_WOLF_STAMP_RE = re.compile(r"\s+(?:at|as of)\s+\d{1,2}:\d{2}\s*[AP]\.?M\.?(?:\s+[A-Z][A-Za-z]*)*\s+Time"
                            r"(?:,\s*[A-Z][a-z]+day)?(?:,\s*[A-Z][a-z]+\s+\d{1,2}(?:,\s*\d{4})?)?")


def tidy_wolfram(text: str) -> str:
    text = _WOLF_STAMP_RE.sub("", text.strip())
    return text if text.endswith((".", "!", "?")) else text + "."


def ask_wolfram(question: str) -> str | None:
    if not WOLFRAM_APP_ID:
        return None
    q = question.strip().lower()
    if not _FACTUAL_RE.match(q) or _CONTEXT_WORDS_RE.search(q):
        return None
    try:
        r = requests.get(
            "https://api.wolframalpha.com/v1/spoken",
            params={"appid": WOLFRAM_APP_ID, "i": question,
                    "units": "imperial" if TEMP_UNIT == "fahrenheit" else "metric"},
            timeout=6,
        )
        if r.status_code == 200 and r.text.strip():
            log.info("Answered via Wolfram|Alpha.")
            return tidy_wolfram(r.text)
        log.info(f"Wolfram had no answer (HTTP {r.status_code}) — using Ollama.")
    except Exception as e:
        log.warning(f"Wolfram error: {e}")
    return None


def _ollama_is_running() -> bool:
    try:
        r = requests.get(f"{OLLAMA_HOST}/", timeout=3)
        return r.status_code == 200
    except Exception:
        return False


def _ollama_model_available(model: str) -> bool:
    try:
        r = requests.get(f"{OLLAMA_HOST}/api/tags", timeout=5)
        if r.status_code == 200:
            names = [m.get("name", "").split(":")[0] for m in r.json().get("models", [])]
            return model in names or model.split(":")[0] in names
    except Exception:
        pass
    return False


def _ensure_ollama() -> bool:
    if _ollama_is_running():
        return True
    log.warning("Ollama not running — attempting to start it...")
    try:
        env = {**os.environ, "OLLAMA_NUM_GPU": "999", "HSA_OVERRIDE_GFX_VERSION": "11.0.0"}
        subprocess.Popen(
            ["ollama", "serve"],
            env=env,
            creationflags=_NO_WINDOW,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        for _ in range(10):
            time.sleep(1)
            if _ollama_is_running():
                log.info("  \u2713 Ollama started successfully.")
                return True
        log.error("  \u2717 Ollama did not start in time.")
    except FileNotFoundError:
        log.error("  \u2717 Ollama not found — is it installed? https://ollama.com")
    except Exception as e:
        log.error(f"  \u2717 Failed to start Ollama: {e}")
    return False


def _ensure_ollama_model() -> bool:
    if _ollama_model_available(OLLAMA_MODEL):
        return True
    log.warning(f"Model '{OLLAMA_MODEL}' not found — pulling now (this may take a while)...")
    speak(f"Downloading the {OLLAMA_MODEL} model for the first time. This may take a few minutes.")
    try:
        result = subprocess.run(
            ["ollama", "pull", OLLAMA_MODEL],
            creationflags=_NO_WINDOW,
            timeout=600,
        )
        if result.returncode == 0:
            log.info(f"  \u2713 Model '{OLLAMA_MODEL}' pulled successfully.")
            speak("Model downloaded.")
            return True
        log.error(f"  \u2717 Failed to pull model '{OLLAMA_MODEL}'.")
    except subprocess.TimeoutExpired:
        log.error("  \u2717 Model pull timed out.")
    except FileNotFoundError:
        log.error("  \u2717 Ollama CLI not found.")
    except Exception as e:
        log.error(f"  \u2717 Model pull error: {e}")
    return False


# ── Speaking while the AI writes ──────────────────────────────────────────────
# A long answer took 3–6 s to finish before the first word was spoken. With a feed,
# each sentence goes to speech as soon as it's complete (tts prefetches the next one
# while this one plays). A reply that turns out to be "CMD: …" is never spoken.
_FEED_MIN = 25                      # chars before the first cut: "Sure." waits for more
_FEED_END = re.compile(r"[.!?]+[\"')\]]*\s+|\n+")
_FEED_CMD = re.compile(r"(?m)^\s*CMD\b", re.IGNORECASE)
_FEED_ABBR = {"mr", "mrs", "ms", "dr", "st", "vs", "etc", "e.g", "i.e", "approx", "no", "jr", "sr"}


class _SentenceFeed:
    """Cuts the streamed reply into sentences for on_sentence. Holds back anything
    that may be a command line; stops for good once one shows up."""

    def __init__(self, on_sentence, prompt: str):
        self.on_sentence, self.prompt = on_sentence, prompt
        self.buf = ""
        self.started = False        # something was handed on
        self.stopped = False        # a CMD line: the rest is a command, not speech

    def feed(self, text: str) -> None:
        if self.stopped or not text:
            return
        self.buf += text
        if _FEED_CMD.search(self.buf):
            self.stopped, self.buf = True, ""
            return
        head = self.buf.lstrip()[:4].upper()
        if not self.started and head and "CMD:".startswith(head):
            return                  # "C", "CM", "CMD" — wait and see
        while True:
            cut = None
            for m in _FEED_END.finditer(self.buf):
                if m.end() < _FEED_MIN and not self.started:
                    continue
                word = re.search(r"([A-Za-z.]+)[.!?]+[\"')\]]*\s*$", self.buf[:m.end()])
                if word and m.group(0)[0] == "." and (word.group(1).lower().rstrip(".") in _FEED_ABBR
                                                       or re.fullmatch(r"[A-Z]", word.group(1))):
                    continue        # "Dr. Who", "J. R. R. Tolkien" — not a sentence end
                if m.end() < 12:
                    continue        # "1. " in a list
                cut = m.end()
                break
            if cut is None:
                return
            piece, self.buf = self.buf[:cut], self.buf[cut:]
            self._emit(piece)
            if self.stopped:
                return

    def finish(self) -> None:
        """End of the reply: hand on the rest, if anything was spoken already
        (a short reply that never started is left to the normal path)."""
        if self.started and not self.stopped and self.buf.strip():
            self._emit(self.buf)
        self.buf = ""

    def _emit(self, piece: str) -> None:
        piece = _strip_lore(" ".join(piece.split()), self.prompt).strip()
        if piece:
            self.started = True
            self.on_sentence(piece)


def _read_stream(r, field, feed) -> str | None:
    """Ollama's streamed lines → the whole reply (None if cancelled)."""
    parts = []
    for line in r.iter_lines():
        if _ai_cancelled.is_set():
            log.info("AI generation cancelled mid-stream.")
            return None
        if not line:
            continue
        try:
            chunk = json.loads(line)
        except ValueError:
            continue
        piece = (chunk.get("message") or {}).get("content", "") if field == "message" \
            else chunk.get("response", "")
        parts.append(piece)
        if feed:
            feed.feed(piece)
        if chunk.get("done"):
            break
    if feed and not _ai_cancelled.is_set():
        feed.finish()
    return "".join(parts).strip()


def _ask_ollama(prompt: str, history: list | None = None, route: bool = False,
                feed: _SentenceFeed | None = None) -> str | None:
    if not _ensure_ollama():
        return None
    _ensure_ollama_model()
    try:
        if history:
            messages = [{"role": "system", "content": _system_prompt(route)}]
            messages.extend(history)
            messages.append({"role": "user", "content": prompt})
            data = {"model": OLLAMA_MODEL, "messages": messages, "stream": True,
                    "keep_alive": OLLAMA_KEEP_ALIVE}
            url, field = OLLAMA_CHAT_URL, "message"
        else:
            data = {"model": OLLAMA_MODEL, "prompt": prompt, "stream": True,
                    "system": _system_prompt(route), "keep_alive": OLLAMA_KEEP_ALIVE}
            url, field = OLLAMA_URL, "response"
        if route:                           # picking a command: steadier, fewer odd choices
            data["options"] = {"temperature": OLLAMA_ROUTE_TEMPERATURE}
        with requests.post(url, json=data, timeout=180, stream=True) as r:
            if r.status_code != 200:
                log.error(f"Ollama HTTP {r.status_code}: {r.text[:200]}")
                return None
            reply = _read_stream(r, field, feed)
            if reply is None:
                return None
            if reply:
                return reply
            log.warning("Ollama returned an empty response.")
    except requests.exceptions.ConnectionError:
        if _ai_cancelled.is_set():
            return None  # connection closed by cancellation — expected
        log.error("Ollama connection refused — server may have crashed.")
    except requests.exceptions.Timeout:
        log.error("Ollama request timed out.")
    except Exception as e:
        if _ai_cancelled.is_set():
            return None
        log.error(f"Ollama error: {e}")
    return None


def ask_ai(prompt: str, history: list | None = None, route: bool = False,
           on_sentence=None) -> str:
    """on_sentence(text): called with each finished sentence while the answer is still
    being written (never for a CMD reply, never for a reply shorter than one cut)."""
    feed = _SentenceFeed(on_sentence, prompt) if on_sentence else None
    reply = _ask_ollama(prompt, history=history, route=route, feed=feed)
    if reply:
        if route and command_from_reply(reply):
            return reply                    # dispatcher runs it
        reply = _strip_lore(reply, prompt)
        if not reply:
            return "I'm not sure about that one."
        log.info("AI answered via Ollama.")
        return reply
    if _ai_cancelled.is_set():
        return ""  # intentionally cancelled — don't announce a fake error
    log.info("Ollama unavailable.")
    return "AI is offline right now. Make sure Ollama is running."


def _warm_up() -> None:
    """Load the model into VRAM and cache the router prompt now, so the first
    question doesn't wait ~6 s for a cold load."""
    t0 = time.perf_counter()
    try:
        requests.post(OLLAMA_URL, timeout=120, json={
            "model": OLLAMA_MODEL, "prompt": "hi", "system": _system_prompt(route=True),
            "stream": False, "keep_alive": OLLAMA_KEEP_ALIVE, "options": {"num_predict": 1}})
        log.info(f"  ✓ AI warmed up in {time.perf_counter() - t0:.1f}s.")
    except Exception as e:
        log.warning(f"AI warm-up failed: {e}")


def _check_ollama_startup() -> None:
    try:
        if _ollama_is_running():
            log.info("  \u2713 Ollama is running.")
            if _ollama_model_available(OLLAMA_MODEL):
                log.info(f"  \u2713 Model '{OLLAMA_MODEL}' is ready.")
                from config import OLLAMA_WARM_AT_START
                if OLLAMA_WARM_AT_START:
                    _warm_up()     # off by default: it held ~5 GB for 10 min after every start
            else:
                log.warning(f"  \u2717 Model '{OLLAMA_MODEL}' not pulled yet — will auto-pull on first AI query.")
        else:
            log.warning("  \u2717 Ollama is not running — will attempt auto-start on first AI query.")
    except Exception:
        pass
