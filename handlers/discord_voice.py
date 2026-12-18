"""Discord voice — "join gaming on discord": Discord's local RPC (pypresence),
OAuth2 token cache, and fuzzy voice-channel matching across every server you're in.
Split out of media.py; messaging lives in discord_msg.py (drives the desktop app)."""
import json
import logging
import os
import re
import threading
import uuid

import requests

from config import (
    DISCORD_CLIENT_ID, DISCORD_CLIENT_SECRET, DISCORD_REDIRECT_URI,
    DISCORD_VOICE_CHANNELS, DISCORD_TOKEN_CACHE, DISCORD_GUILD_ID,
)
from tts import speak
import state

log = logging.getLogger("JARVIS")

# ── Discord token helpers ─────────────────────────────────────────────────────
def _save_discord_token_data(data: dict) -> None:
    import time as _time
    cache = {
        "access_token":  data["access_token"],
        "refresh_token": data.get("refresh_token", ""),
        "expires_at":    _time.time() + data.get("expires_in", 604800),
    }
    try:
        with open(DISCORD_TOKEN_CACHE, "w") as f:
            json.dump(cache, f)
    except OSError as e:
        log.error(f"Failed to save Discord token cache — re-auth required next time: {e}")


def _refresh_discord_token(refresh_token: str) -> dict | None:
    try:
        resp = requests.post(
            "https://discord.com/api/oauth2/token",
            data={
                "client_id":     DISCORD_CLIENT_ID,
                "client_secret": DISCORD_CLIENT_SECRET,
                "grant_type":    "refresh_token",
                "refresh_token": refresh_token,
            },
            headers={"Content-Type": "application/x-www-form-urlencoded"},
            timeout=10,
        )
        if resp.status_code == 200:
            return resp.json()
        log.error(f"Discord token refresh failed: {resp.status_code} {resp.text}")
    except Exception as e:
        log.error(f"Discord token refresh error: {e}")
    return None


def _load_discord_token() -> str | None:
    import time as _time
    if not os.path.exists(DISCORD_TOKEN_CACHE):
        return None
    try:
        with open(DISCORD_TOKEN_CACHE, "r") as f:
            data = json.load(f)
        if _time.time() < data.get("expires_at", 0) - 60:
            return data["access_token"]
        refresh = data.get("refresh_token")
        if refresh:
            new_data = _refresh_discord_token(refresh)
            if new_data:
                _save_discord_token_data(new_data)
                return new_data["access_token"]
    except Exception as e:
        log.error(f"Discord token load error: {e}")
    return None


def _exchange_discord_code(code: str) -> dict | None:
    try:
        resp = requests.post(
            "https://discord.com/api/oauth2/token",
            data={
                "client_id":     DISCORD_CLIENT_ID,
                "client_secret": DISCORD_CLIENT_SECRET,
                "grant_type":    "authorization_code",
                "code":          code,
                "redirect_uri":  DISCORD_REDIRECT_URI,
            },
            headers={"Content-Type": "application/x-www-form-urlencoded"},
            timeout=10,
        )
        if resp.status_code == 200:
            return resp.json()
        log.error(f"Discord code exchange failed: {resp.status_code} {resp.text}")
    except Exception as e:
        log.error(f"Discord code exchange error: {e}")
    return None


def handle_discord_join(channel: str) -> None:
    if not channel:
        speak("Which channel?")
        return
    threading.Thread(
        target=_discord_join_voice_channel, args=(channel,), daemon=True
    ).start()


def _norm_channel(name: str) -> str:
    """'🚗Vibin'🚗' → 'vibin', 'Study Room 1' → 'study room 1' (how it sounds when said)."""
    return " ".join(re.sub(r"[^a-z0-9 ]+", " ", name.lower()).split())


def _voice_channels(dc) -> list:
    """[(guild_id, guild_name, channel_id, channel_name)] for every voice/stage channel."""
    out = []
    for g in dc.get_guilds()["data"]["guilds"]:
        try:
            for c in dc.get_channels(g["id"])["data"]["channels"]:
                if c.get("type") in (2, 13):            # voice, stage
                    out.append((g["id"], g["name"], c["id"], c["name"]))
        except Exception as e:
            log.debug(f"Discord: channels of {g.get('name')!r} unreadable: {e}")
    return out


def _match_voice_channel(spoken: str, channels: list):
    """Best (guild_id, guild_name, channel_id, channel_name) for what was said, or None.
    'gaming in hell' / 'gaming on hell' picks the server too; otherwise the home
    server (DISCORD_GUILD_ID) wins ties."""
    import difflib
    want = _norm_channel(spoken)
    server = None
    m = re.match(r"(.+?)\s+(?:in|on|from)\s+(.+)$", want)
    if m:
        want, server = m.group(1), m.group(2)
    tries = [want]
    stripped = re.sub(r"\s+(?:chat|call|vc|voice|channel|room)$", "", want)
    if stripped != want:
        tries.append(stripped)

    def score(entry, w):
        name = _norm_channel(entry[3])
        if not name:
            return 0.0
        if name == w:
            s = 1.0
        elif name.startswith(w) or w.startswith(name):
            s = 0.9
        elif re.search(rf"\b{re.escape(w)}\b", name):
            s = 0.85
        else:
            s = difflib.SequenceMatcher(None, w, name).ratio()
        if server and server in _norm_channel(entry[1]):
            s += 0.5
        if entry[0] == DISCORD_GUILD_ID:
            s += 0.05
        return s

    best, best_s = None, 0.0
    for w in tries:
        for entry in channels:
            s = score(entry, w)
            if s > best_s:
                best, best_s = entry, s
    return best if best_s >= 0.75 else None


def _discord_join_voice_channel(channel_name: str) -> None:
    channel_name = channel_name.lower().strip()
    try:
        from pypresence import Client as _DiscordClient
    except ImportError:
        speak("pypresence not installed.")
        return
    dc = None
    try:
        dc = _DiscordClient(DISCORD_CLIENT_ID)
        dc.start()
        access_token = _load_discord_token()
        if not access_token:
            log.info("No cached Discord token — starting OAuth2 authorisation flow.")
            speak("Authorising Discord. Accept the prompt in Discord.")
            auth_resp = dc.authorize(DISCORD_CLIENT_ID, ["rpc", "rpc.voice.write"])
            code       = auth_resp["data"]["code"]
            token_data = _exchange_discord_code(code)
            if not token_data:
                speak("Discord auth failed.")
                return
            _save_discord_token_data(token_data)
            access_token = token_data["access_token"]
        dc.authenticate(access_token)

        # Saved shortcuts in config first ("party chat": "<channel id>"), then live lookup.
        # A shortcut may be an ID or another name ("party chat": "gaming in hell").
        channel_id, label = DISCORD_VOICE_CHANNELS.get(channel_name), channel_name
        if channel_id and not str(channel_id).isdigit():
            channel_name, channel_id = str(channel_id), None
        if not channel_id:
            hit = _match_voice_channel(channel_name, _voice_channels(dc))
            if not hit:
                speak(f"I couldn't find a voice channel called {channel_name}.")
                log.info(f"Discord: no voice channel matches {channel_name!r}.")
                return
            _, guild_name, channel_id, label = hit
            log.info(f"Discord: {channel_name!r} → '{label}' in '{guild_name}'.")

        # force=True — without it Discord silently refuses when you're already in a call.
        dc.send_data(1, {"cmd": "SELECT_VOICE_CHANNEL", "nonce": str(uuid.uuid4()),
                         "args": {"channel_id": str(channel_id), "force": True, "timeout": 10}})
        resp = dc.loop.run_until_complete(dc.read_output())
        if (resp or {}).get("evt") == "ERROR":
            raise RuntimeError((resp.get("data") or {}).get("message", "unknown error"))
        state.set_party_mode(True)          # don't wait for the call detector's next poll
        speak(f"Joining {_norm_channel(label) or 'the channel'}.")
        log.info(f"Discord RPC: joined voice channel '{label}' ({channel_id}).")
    except Exception as e:
        log.error(f"Discord RPC error: {type(e).__name__}: {e}")
        msg = str(e).lower()
        if "connect" in msg or "pipe" in msg or "could not find discord" in msg:
            speak("Discord isn't open.")
        else:
            speak("Discord wouldn't let me join that channel.")
    finally:
        if dc is not None:
            try:
                dc.close()
            except Exception:
                pass
