"""Outlook mail via Microsoft Graph — "check my email", "read my latest email".

Read-only (Mail.Read). Sign-in is the device-code flow: "set up outlook" opens the
Microsoft sign-in page and copies the code to the clipboard; the refresh token is
kept in .outlook_token_cache (gitignored) so it's a one-time step.

Needs OUTLOOK_CLIENT_ID in local_secrets.py — a free app registration of your own
(the steps are in local_secrets.py).
"""
import logging
import os
import threading
import webbrowser

import requests

from config import OUTLOOK_CLIENT_ID, OUTLOOK_TOKEN_CACHE
from tts import speak

log = logging.getLogger("JARVIS")

_SCOPES = ["Mail.Read"]
_AUTHORITY = "https://login.microsoftonline.com/common"
_GRAPH = "https://graph.microsoft.com/v1.0"
_TIMEOUT = 8

_lock = threading.Lock()
_app = None
_cache = None
_auth_running = threading.Event()


def configured() -> bool:
    return bool(OUTLOOK_CLIENT_ID)


def _client():
    """msal PublicClientApplication with the on-disk token cache (lazy)."""
    global _app, _cache
    if _app is None:
        import msal
        _cache = msal.SerializableTokenCache()
        if os.path.exists(OUTLOOK_TOKEN_CACHE):
            try:
                with open(OUTLOOK_TOKEN_CACHE, encoding="utf-8") as f:
                    _cache.deserialize(f.read())
            except (OSError, ValueError) as e:
                log.warning(f"Outlook token cache unreadable — sign in again: {e}")
        _app = msal.PublicClientApplication(OUTLOOK_CLIENT_ID, authority=_AUTHORITY,
                                            token_cache=_cache)
    return _app


def _save_cache() -> None:
    if _cache is not None and _cache.has_state_changed:
        tmp = OUTLOOK_TOKEN_CACHE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            f.write(_cache.serialize())
        os.replace(tmp, OUTLOOK_TOKEN_CACHE)


def _token() -> str | None:
    with _lock:
        app = _client()
        accounts = app.get_accounts()
        if not accounts:
            return None
        result = app.acquire_token_silent(_SCOPES, account=accounts[0])
        _save_cache()
    return (result or {}).get("access_token")


def signed_in() -> bool:
    return configured() and bool(_token())


def _get(path: str, params: dict | None = None) -> dict:
    tok = _token()
    if not tok:
        raise PermissionError("not signed in")
    r = requests.get(_GRAPH + path, params=params, timeout=_TIMEOUT,
                     headers={"Authorization": f"Bearer {tok}"})
    r.raise_for_status()
    return r.json()


def _sender(msg: dict) -> str:
    ea = (msg.get("from") or {}).get("emailAddress") or {}
    return ea.get("name") or ea.get("address") or "someone"


def _unread(top: int = 3) -> tuple:
    """(unread count, [latest unread messages])."""
    count = _get("/me/mailFolders/inbox", {"$select": "unreadItemCount"}).get("unreadItemCount", 0)
    msgs = []
    if count:
        # Graph needs the $orderby property in the $filter too, first.
        msgs = _get("/me/mailFolders/inbox/messages", {
            "$filter": "receivedDateTime ge 1900-01-01T00:00:00Z and isRead eq false",
            "$orderby": "receivedDateTime desc", "$top": top,
            "$select": "from,subject,receivedDateTime",
        }).get("value", [])
    return count, msgs


# ── Sign-in ───────────────────────────────────────────────────────────────────
def handle_outlook_auth() -> None:
    if not configured():
        speak("Outlook isn't set up yet. Add your app's client ID to local secrets, "
              "under OUTLOOK_CLIENT_ID. The steps are written there.")
        return
    if _auth_running.is_set():
        speak("Sign-in is already waiting for you in the browser.")
        return
    try:
        with _lock:
            flow = _client().initiate_device_flow(scopes=_SCOPES)
    except Exception as e:
        log.warning(f"Outlook device flow failed to start: {type(e).__name__}: {e}")
        speak("I couldn't start the Microsoft sign-in.")
        return
    if "user_code" not in flow:
        log.warning(f"Outlook device flow error: {flow.get('error')}: {flow.get('error_description')}")
        speak("Microsoft refused the sign-in request. Check that public client flows "
              "are allowed in your app registration.")
        return
    try:
        import pyperclip
        pyperclip.copy(flow["user_code"])
        copied = " and copied your code, just paste it"
    except Exception:
        copied = ""
    webbrowser.open(flow["verification_uri"])
    speak(f"I've opened the Microsoft sign-in page{copied}.")
    log.info("Outlook: device-code sign-in started.")

    def _wait():
        _auth_running.set()
        try:
            result = _client().acquire_token_by_device_flow(flow)   # blocks until done/expired
            with _lock:
                _save_cache()
            if "access_token" in result:
                speak("Outlook is connected.")
                log.info("Outlook: signed in.")
            else:
                log.warning(f"Outlook sign-in failed: {result.get('error')}: {result.get('error_description')}")
                speak("The Outlook sign-in didn't go through.")
        except Exception as e:
            log.warning(f"Outlook sign-in crashed: {type(e).__name__}: {e}")
        finally:
            _auth_running.clear()

    threading.Thread(target=_wait, daemon=True, name="outlook-auth").start()


# ── Mail ──────────────────────────────────────────────────────────────────────
def unread_sentence() -> str | None:
    """For the briefing — None when Outlook isn't connected or unreachable."""
    if not configured():
        return None
    try:
        count, msgs = _unread(top=2)
    except Exception as e:
        log.info(f"Briefing: Outlook skipped ({type(e).__name__})")
        return None
    if not count:
        return "No unread email."
    who = " and ".join(dict.fromkeys(_sender(m) for m in msgs))
    return f"You have {count} unread email{'s' * (count != 1)}" + (f", latest from {who}." if who else ".")


def handle_email(action: str = "check") -> None:
    if not configured():
        speak("Outlook isn't connected yet. Add your app's client ID to local secrets "
              "under OUTLOOK_CLIENT_ID, then say set up outlook.")
        return
    try:
        if action == "latest":
            msgs = _get("/me/mailFolders/inbox/messages", {
                "$orderby": "receivedDateTime desc", "$top": 1,
                "$select": "from,subject,bodyPreview,receivedDateTime",
            }).get("value", [])
            if not msgs:
                speak("Your inbox is empty.")
                return
            m = msgs[0]
            preview = " ".join((m.get("bodyPreview") or "").split())
            if len(preview) > 300:
                preview = preview[:300].rsplit(" ", 1)[0] + "…"
            speak(f"From {_sender(m)}: {m.get('subject') or 'no subject'}. {preview}")
        else:
            count, msgs = _unread()
            if not count:
                speak("No unread email. Inbox zero.")
                return
            lines = [f"{_sender(m)}, about {m.get('subject') or 'no subject'}" for m in msgs]
            speak(f"You have {count} unread email{'s' * (count != 1)}. "
                  + ("Latest: " + "; ".join(lines) + "." if lines else ""))
        log.info(f"Outlook: {action}")
    except PermissionError:
        speak("You're not signed in to Outlook yet. Say set up outlook.")
    except requests.HTTPError as e:
        code = e.response.status_code if e.response is not None else 0
        log.warning(f"Outlook HTTP {code}: {e}")
        speak("Outlook wants you to sign in again. Say set up outlook."
              if code == 401 else "Outlook isn't answering right now.")
    except Exception as e:
        log.warning(f"Outlook failed: {type(e).__name__}: {e}")
        speak("I couldn't check your email right now.")
