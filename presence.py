"""Auto party mode — while you're in a Discord call, JARVIS needs the wake word
for every command (no follow-up listening), so call chatter is never taken as a
command. Toggles state.party_mode on the rising/falling edge.

Detection: Windows' live audio sessions on every microphone. Discord holds an
*active* capture session for exactly as long as it's connected to voice. (The
old registry method — CapabilityAccessManager LastUsedTimeStop — went stale:
Windows stopped updating it, so calls were never detected.)
"""
import time
import logging
import threading

import state

log = logging.getLogger("JARVIS")

_POLL_INTERVAL = 3          # seconds
_END_GRACE     = 2          # consecutive "not in call" polls before ending (reconnect blips)
_CALL_APPS     = {"discord.exe", "discordptb.exe", "discordcanary.exe"}

_E_CAPTURE, _DEVICE_STATE_ACTIVE, _SESSION_ACTIVE = 1, 1, 1


def _capture_session_apps() -> set:
    """Lower-case exe names holding an active microphone session right now."""
    import psutil
    from comtypes import CLSCTX_ALL, CoCreateInstance, GUID
    from pycaw.pycaw import IMMDeviceEnumerator, IAudioSessionManager2, IAudioSessionControl2

    enum = CoCreateInstance(GUID("{BCDE0395-E52F-467C-8E3D-C4579291692E}"),
                            IMMDeviceEnumerator, CLSCTX_ALL)
    devices = enum.EnumAudioEndpoints(_E_CAPTURE, _DEVICE_STATE_ACTIVE)
    apps = set()
    for i in range(devices.GetCount()):
        try:
            mgr = devices.Item(i).Activate(IAudioSessionManager2._iid_, CLSCTX_ALL, None)
            mgr = mgr.QueryInterface(IAudioSessionManager2)
            sessions = mgr.GetSessionEnumerator()
            for j in range(sessions.GetCount()):
                ctl = sessions.GetSession(j).QueryInterface(IAudioSessionControl2)
                if ctl.GetState() != _SESSION_ACTIVE:
                    continue
                pid = ctl.GetProcessId()
                if pid:
                    try:
                        apps.add(psutil.Process(pid).name().lower())
                    except psutil.Error:
                        pass
        except Exception:
            continue                    # one odd device shouldn't hide the rest
    return apps


def in_discord_call() -> bool:
    import comtypes
    comtypes.CoInitialize()             # callers (game-watch, command threads) may not have COM yet
    return bool(_capture_session_apps() & _CALL_APPS)


def _poll_loop() -> None:
    import comtypes
    comtypes.CoInitialize()             # COM is per-thread
    in_call, misses = False, 0
    while True:
        try:
            active = in_discord_call()
            if active:
                misses = 0
                if not in_call:
                    in_call = True
                    state.set_party_mode(True)
                    log.info("Auto party mode: Discord call detected — wake word needed for every command.")
            elif in_call:
                misses += 1
                if misses >= _END_GRACE:
                    in_call = False
                    state.set_party_mode(False)
                    log.info("Auto party mode: Discord call ended — follow-ups back on.")
        except Exception as e:
            log.error(f"Presence poll error: {e}")
        time.sleep(_POLL_INTERVAL)


def start() -> None:
    threading.Thread(target=_poll_loop, daemon=True, name="discord-presence").start()
