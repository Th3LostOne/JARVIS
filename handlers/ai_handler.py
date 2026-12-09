"""Ollama AI backend."""
import datetime
import json
import logging
import os
import re
import subprocess
import time

import requests

from logging_config import _NO_WINDOW
from config import (
    OLLAMA_URL, OLLAMA_CHAT_URL, OLLAMA_MODEL, OLLAMA_HOST, OLLAMA_KEEP_ALIVE,
    WOLFRAM_APP_ID, TEMP_UNIT,
)
from tts import speak, _ai_cancelled

log = logging.getLogger("JARVIS")

_SYSTEM_PROMPT_BASE = (
    "You are JARVIS, a helpful voice assistant. Reply in 1-2 sentences maximum. "
    "No markdown, no bullet points, no lists. Voice interface — be brief and direct."
)


def _system_prompt() -> str:
    # The model has no clock — without this it guesses the date from its training cutoff.
    now = datetime.datetime.now()
    return (f"{_SYSTEM_PROMPT_BASE} Current date and time: "
            f"{now.strftime('%A, %B')} {now.day}, {now.year}, {now.strftime('%I:%M %p')}.")


# ── Wolfram|Alpha (optional, free key) ────────────────────────────────────────
# Only for self-contained factual questions; anything with a pronoun may lean on
# conversation context that Wolfram can't see, so Ollama keeps those.
_FACTUAL_RE = re.compile(
    r"^(?:what(?:'s|\s+is|\s+are|\s+was)|when|where|which|who\s+(?:is|was|invented|wrote|discovered)"
    r"|how\s+(?:many|much|far|old|tall|long|big|fast|hot|cold|high|deep|heavy|large))\b"
)
_CONTEXT_WORDS_RE = re.compile(r"\b(?:he|she|it|they|him|her|them|that|this|those|these|you|your|i|my|me)\b")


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
            return r.text.strip()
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


def _ask_ollama(prompt: str, history: list | None = None) -> str | None:
    if not _ensure_ollama():
        return None
    _ensure_ollama_model()
    try:
        if history:
            messages = [{"role": "system", "content": _system_prompt()}]
            messages.extend(history)
            messages.append({"role": "user", "content": prompt})
            data = {"model": OLLAMA_MODEL, "messages": messages, "stream": True,
                    "keep_alive": OLLAMA_KEEP_ALIVE}
            with requests.post(OLLAMA_CHAT_URL, json=data, timeout=180, stream=True) as r:
                if r.status_code != 200:
                    log.error(f"Ollama chat HTTP {r.status_code}: {r.text[:200]}")
                    return None
                parts = []
                for line in r.iter_lines():
                    if _ai_cancelled.is_set():
                        log.info("AI generation cancelled mid-stream.")
                        return None
                    if not line:
                        continue
                    try:
                        chunk = json.loads(line)
                        parts.append(chunk.get("message", {}).get("content", ""))
                        if chunk.get("done"):
                            break
                    except Exception:
                        pass
                reply = "".join(parts).strip()
                if reply:
                    return reply
                log.warning("Ollama chat returned an empty response.")
        else:
            data = {"model": OLLAMA_MODEL, "prompt": prompt, "stream": True,
                    "system": _system_prompt(), "keep_alive": OLLAMA_KEEP_ALIVE}
            with requests.post(OLLAMA_URL, json=data, timeout=180, stream=True) as r:
                if r.status_code != 200:
                    log.error(f"Ollama HTTP {r.status_code}: {r.text[:200]}")
                    return None
                parts = []
                for line in r.iter_lines():
                    if _ai_cancelled.is_set():
                        log.info("AI generation cancelled mid-stream.")
                        return None
                    if not line:
                        continue
                    try:
                        chunk = json.loads(line)
                        parts.append(chunk.get("response", ""))
                        if chunk.get("done"):
                            break
                    except Exception:
                        pass
                reply = "".join(parts).strip()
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


def ask_ai(prompt: str, history: list | None = None) -> str:
    reply = _ask_ollama(prompt, history=history)
    if reply:
        log.info("AI answered via Ollama.")
        return reply
    if _ai_cancelled.is_set():
        return ""  # intentionally cancelled — don't announce a fake error
    log.info("Ollama unavailable.")
    return "AI is offline right now. Make sure Ollama is running."


def _check_ollama_startup() -> None:
    try:
        if _ollama_is_running():
            log.info("  \u2713 Ollama is running.")
            if _ollama_model_available(OLLAMA_MODEL):
                log.info(f"  \u2713 Model '{OLLAMA_MODEL}' is ready.")
            else:
                log.warning(f"  \u2717 Model '{OLLAMA_MODEL}' not pulled yet — will auto-pull on first AI query.")
        else:
            log.warning("  \u2717 Ollama is not running — will attempt auto-start on first AI query.")
    except Exception:
        pass
