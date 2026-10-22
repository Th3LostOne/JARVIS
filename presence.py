"""Auto party mode — detects a live Discord voice call via Windows' per-app
microphone usage tracking (Settings > Privacy > Microphone) and toggles
state.party_mode on the rising/falling edge, so no voice command is needed.
"""
import time
import logging
import threading
import winreg

import state

log = logging.getLogger("JARVIS")

_MIC_CONSENT_KEY = (
    r"SOFTWARE\Microsoft\Windows\CurrentVersion\CapabilityAccessManager"
    r"\ConsentStore\microphone\NonPackaged"
)
_POLL_INTERVAL = 5  # seconds


def _discord_mic_active() -> bool:
    """True if any Discord.exe install is currently holding the mic open
    (LastUsedTimeStop == 0 means 'in use right now', per Windows' privacy
    tracking for classic desktop apps)."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _MIC_CONSENT_KEY) as root:
            i = 0
            while True:
                try:
                    subkey_name = winreg.EnumKey(root, i)
                except OSError:
                    break
                i += 1
                if "discord.exe" not in subkey_name.lower():
                    continue
                try:
                    with winreg.OpenKey(root, subkey_name) as sub:
                        stop, _ = winreg.QueryValueEx(sub, "LastUsedTimeStop")
                        if stop == 0:
                            return True
                except OSError:
                    continue
    except OSError:
        pass
    return False


def _poll_loop() -> None:
    prev_active = False
    while True:
        try:
            active = _discord_mic_active()
            if active and not prev_active:
                state.set_party_mode(True)
                log.info("Auto party mode: Discord call detected.")
            elif not active and prev_active:
                state.set_party_mode(False)
                log.info("Auto party mode: Discord call ended.")
            prev_active = active
        except Exception as e:
            log.error(f"Presence poll error: {e}")
        time.sleep(_POLL_INTERVAL)


def start() -> None:
    threading.Thread(target=_poll_loop, daemon=True, name="discord-presence").start()
