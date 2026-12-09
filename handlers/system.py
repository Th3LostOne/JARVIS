"""OS, window, battery, screenshot, brightness, theme, and system handlers."""
import os
import sys
import ctypes
import logging
import datetime
import socket
import subprocess
import threading
import time

import requests

from config import (
    FOLDER_MAP, BASE_DIR,
    VK_WIN, VK_DOWN, VK_UP, VK_F4, VK_ALT, VK_F11,
    KEYEVENTF_KEYDOWN, KEYEVENTF_KEYUP,
)
from logging_config import _NO_WINDOW, end_session
from tts import speak, _stop_tts
import state

log = logging.getLogger("JARVIS")


def _find_folder(name: str) -> str | None:
    search_roots = [
        os.path.expanduser("~/Desktop"),
        os.path.expanduser("~/Documents"),
        os.path.expanduser("~/Downloads"),
        os.path.expanduser("~/Pictures"),
        os.path.expanduser("~/Videos"),
        os.path.expanduser("~/Music"),
        os.path.expanduser("~"),
        os.path.expandvars("%USERPROFILE%/OneDrive"),
    ]
    name_lower = name.lower()
    for root in search_roots:
        if not os.path.isdir(root):
            continue
        try:
            for entry in os.scandir(root):
                if entry.is_dir() and entry.name.lower() == name_lower:
                    return entry.path
        except PermissionError:
            pass
    return None


# ── Handlers ──────────────────────────────────────────────────────────────────
def _power_countdown(label: str, cmd: list, seconds: int = 10) -> None:
    """Announce a power action and run it unless "abort"/"cancel" is heard first.
    While pending, voice_listener accepts abort phrases without the wake word."""
    state.shutdown_flag.clear()
    state.power_pending = label
    speak(f"{label} in {seconds} seconds. Say abort to cancel.")

    def _do():
        try:
            if not state.shutdown_flag.wait(timeout=seconds + 3):  # +3: let the warning finish
                log.info(f"{label} proceeding — no abort received.")
                subprocess.run(cmd, creationflags=_NO_WINDOW)
            else:
                speak("Aborted.")
                log.info(f"{label} aborted by user.")
        finally:
            state.power_pending = None

    threading.Thread(target=_do, daemon=True).start()


def handle_abort() -> None:
    if state.power_pending:
        state.shutdown_flag.set()
    else:
        _stop_tts()  # bare "stop"/"cancel" — just go quiet


def handle_shutdown() -> None:
    _power_countdown("Shutting down", ["shutdown", "/s", "/t", "1"])


def handle_restart_jarvis() -> None:
    speak("Restarting JARVIS. Back in a moment.")
    log.info("Self-restart initiated.")
    end_session()                      # deliberate — not a crash
    subprocess.Popen(
        [sys.executable, os.path.join(BASE_DIR, "jarvis.py")],
        creationflags=_NO_WINDOW,
    )
    time.sleep(2)
    os._exit(0)


def handle_restart() -> None:
    _power_countdown("Restarting", ["shutdown", "/r", "/t", "1"])


def handle_sleep() -> None:
    _power_countdown("Sleeping", ["rundll32.exe", "powrprof.dll,SetSuspendState", "0,1,0"],
                     seconds=5)


def handle_lock() -> None:
    speak("Locking.")
    ctypes.windll.user32.LockWorkStation()
    log.info("Screen locked.")


def handle_screenshot(custom_name: str | None, folder_arg: tuple | None) -> None:
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    if folder_arg is None:
        save_dir  = os.path.expanduser("~/Desktop")
        dir_label = "Desktop"
    elif folder_arg[0] == "new":
        new_name = folder_arg[1]
        save_dir  = os.path.join(os.path.expanduser("~/Desktop"), new_name)
        os.makedirs(save_dir, exist_ok=True)
        dir_label = f"new folder '{new_name}' on your Desktop"
    else:
        folder_key = folder_arg[1].lower()
        if folder_key in FOLDER_MAP:
            save_dir  = FOLDER_MAP[folder_key]
            dir_label = folder_key
        else:
            found = _find_folder(folder_key)
            if found:
                save_dir  = found
                dir_label = f"folder '{folder_key}'"
            else:
                save_dir  = os.path.join(os.path.expanduser("~/Desktop"), folder_key)
                os.makedirs(save_dir, exist_ok=True)
                dir_label = f"new folder '{folder_key}' on your Desktop"

    file_name = (custom_name if custom_name else f"screenshot_{ts}") + ".png"
    save_path = os.path.join(save_dir, file_name)
    try:
        from PIL import ImageGrab
        img = ImageGrab.grab()
        img.save(save_path)
        if custom_name:
            speak(f"Saved as {file_name}.")
        else:
            speak("Saved.")
        log.info(f"Screenshot saved: {save_path}")
    except Exception as e:
        speak("Screenshot failed.")
        log.error(f"Screenshot error: {e}")


def handle_system_status() -> None:
    try:
        import psutil
        cpu     = psutil.cpu_percent(interval=1)
        ram_pct = psutil.virtual_memory().percent
        speak(f"CPU {cpu:.0f}%, RAM {ram_pct:.0f}%.")
        log.info(f"System status: CPU {cpu}%, RAM {ram_pct}%")
    except ImportError:
        speak("psutil not installed.")


def handle_battery() -> None:
    try:
        import psutil
        battery = psutil.sensors_battery()
        if battery is None:
            speak("No battery detected.")
        else:
            status = "charging" if battery.power_plugged else "not charging"
            speak(f"{battery.percent:.0f}%, {status}.")
            log.info(f"Battery: {battery.percent:.0f}%, {status}.")
    except ImportError:
        speak("psutil not installed.")


def _brightness_nircmd(direction: str, level: int | None) -> None:
    val = str(level) if direction == "set" else ("10" if direction == "up" else "-10")
    cmd = "setbrightness" if direction == "set" else "changebrightness"
    subprocess.run(["nircmd.exe", cmd, val], creationflags=_NO_WINDOW, check=False)


def handle_brightness(direction: str, level: int | None = None) -> None:
    """All monitors. Laptop panels via WMI, external monitors via DDC/CI
    (screen-brightness-control). Falls back to nircmd if the package is missing."""
    step = 10
    try:
        import screen_brightness_control as sbc
        if direction == "set":
            target = max(0, min(100, level))
            sbc.set_brightness(target)
            speak(f"Brightness {target} percent.")
        else:
            current = sbc.get_brightness()
            for i, cur in enumerate(current):
                new = cur + step if direction == "up" else cur - step
                sbc.set_brightness(max(0, min(100, new)), display=i)
            avg = round(sum(sbc.get_brightness()) / max(len(current), 1))
            speak(f"Brightness {direction}, {avg} percent.")
        log.info(f"Brightness {direction} {level if level is not None else ''}".strip())
    except ImportError:
        try:
            _brightness_nircmd(direction, level)
            speak(f"Brightness {direction}.")
        except FileNotFoundError:
            speak("Brightness control isn't installed.")
            log.error("Neither screen-brightness-control nor nircmd available.")
    except Exception as e:
        speak("Couldn't change brightness.")
        log.error(f"Brightness error: {e}")


def handle_theme(mode: str) -> None:
    try:
        import winreg
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\Themes\Personalize",
            0, winreg.KEY_READ | winreg.KEY_WRITE,
        )
        current, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        if mode == "dark":
            new_val = 0
        elif mode == "light":
            new_val = 1
        else:
            new_val = 0 if current == 1 else 1
        winreg.SetValueEx(key, "AppsUseLightTheme",    0, winreg.REG_DWORD, new_val)
        winreg.SetValueEx(key, "SystemUsesLightTheme", 0, winreg.REG_DWORD, new_val)
        label = "dark" if new_val == 0 else "light"
        speak(f"Switched to {label} mode.")
        log.info(f"Theme set to {label} mode.")
    except Exception as e:
        speak("Theme change failed.")
        log.error(f"Theme error: {e}")


# Windows Night Light state lives in an undocumented CloudStore blob. Layout:
#   [0:10] header  [10:15] varint unix timestamp  [15:18] 2A 2B 0E  [18] payload size
#   [19:23] 43 42 01 00  then "10 00" only when ON, then the rest (D0 0A 02 ...).
# Windows applies a write only if the timestamp is newer than the last one.
_NIGHT_LIGHT_KEY = (
    r"Software\Microsoft\Windows\CurrentVersion\CloudStore\Store\DefaultAccount\Current"
    r"\default$windows.data.bluelightreduction.bluelightreductionstate"
    r"\windows.data.bluelightreduction.bluelightreductionstate"
)


def _varint(n: int) -> bytes:
    out = bytearray()
    while True:
        b = n & 0x7F
        n >>= 7
        if n:
            out.append(b | 0x80)
        else:
            out.append(b)
            return bytes(out)


def handle_night_light(mode: str) -> None:
    """Night Light applies to every connected monitor. Strength (how little blue
    is left) is the slider in Settings → Display → Night light; 100% is warmest."""
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _NIGHT_LIGHT_KEY,
                             0, winreg.KEY_READ | winreg.KEY_WRITE)
        with key:
            data, kind = winreg.QueryValueEx(key, "Data")
            if data[:4] != b"CB\x01\x00" or data[8:10] != b"\x2a\x06" or len(data) < 25:
                raise ValueError(f"unrecognised Night Light blob: {data.hex(' ')}")
            is_on = data[23:25] == b"\x10\x00"
            enable = (not is_on) if mode == "toggle" else (mode == "on")
            if enable != is_on:
                rest = data[25:] if is_on else data[23:]
                new = (data[:10] + _varint(int(time.time())) + data[15:18]
                       + bytes([data[18] + (2 if enable else -2)]) + data[19:23]
                       + (b"\x10\x00" if enable else b"") + rest)
                winreg.SetValueEx(key, "Data", 0, kind, new)
        speak("Night light on." if enable else "Night light off.")
        log.info(f"Night light {'on' if enable else 'off'}.")
    except Exception as e:
        speak("Couldn't change night light.")
        log.error(f"Night light error: {e}")


def handle_party_mode(enabled: bool) -> None:
    state.set_party_mode(enabled)
    speak("Party mode on. I'll only listen when you say my name." if enabled
          else "Party mode off.")


def handle_open_settings(label: str, uri: str) -> None:
    speak(f"Opening {label}.")
    os.startfile(uri)
    log.info(f"Opened settings: {uri}")


def handle_recycle_bin() -> None:
    answer = ctypes.windll.user32.MessageBoxW(
        0, "Empty the recycle bin? This cannot be undone.", "JARVIS \u2014 Confirm", 0x34
    )
    if answer == 6:
        ctypes.windll.shell32.SHEmptyRecycleBinW(None, None, 0x0007)
        speak("Recycle bin emptied.")
        log.info("Recycle bin emptied.")
    else:
        speak("Cancelled.")
        log.info("Recycle bin empty — cancelled by user.")


def handle_window(action: str) -> None:
    user32 = ctypes.windll.user32
    if action == "minimize":
        speak("Minimizing.")
        user32.keybd_event(VK_WIN,  0, KEYEVENTF_KEYDOWN, 0)
        user32.keybd_event(VK_DOWN, 0, KEYEVENTF_KEYDOWN, 0)
        user32.keybd_event(VK_DOWN, 0, KEYEVENTF_KEYUP,   0)
        user32.keybd_event(VK_WIN,  0, KEYEVENTF_KEYUP,   0)
    elif action == "maximize":
        speak("Maximizing.")
        user32.keybd_event(VK_WIN, 0, KEYEVENTF_KEYDOWN, 0)
        user32.keybd_event(VK_UP,  0, KEYEVENTF_KEYDOWN, 0)
        user32.keybd_event(VK_UP,  0, KEYEVENTF_KEYUP,   0)
        user32.keybd_event(VK_WIN, 0, KEYEVENTF_KEYUP,   0)
    elif action == "close":
        speak("Closing the window.")
        user32.keybd_event(VK_ALT, 0, KEYEVENTF_KEYDOWN, 0)
        user32.keybd_event(VK_F4,  0, KEYEVENTF_KEYDOWN, 0)
        user32.keybd_event(VK_F4,  0, KEYEVENTF_KEYUP,   0)
        user32.keybd_event(VK_ALT, 0, KEYEVENTF_KEYUP,   0)
    log.info(f"Window action: {action}.")


def handle_ip_address(mode: str) -> None:
    if mode == "local":
        try:
            # UDP "connect" sends nothing — it just asks the OS which adapter
            # would route to the internet. gethostbyname(hostname) often
            # returns a virtual adapter (VMware, VPN, WSL) instead.
            with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
                s.connect(("8.8.8.8", 80))
                local_ip = s.getsockname()[0]
            speak(f"{local_ip}.")
            log.info(f"Local IP: {local_ip}")
        except Exception as e:
            speak("IP lookup failed.")
            log.error(f"Local IP error: {e}")
    else:
        try:
            r = requests.get("https://api.ipify.org", timeout=5)
            public_ip = r.text.strip()
            speak(f"{public_ip}.")
            log.info(f"Public IP: {public_ip}")
        except Exception as e:
            speak("IP lookup failed.")
            log.error(f"Public IP error: {e}")


def handle_internet_check() -> None:
    try:
        socket.create_connection(("8.8.8.8", 53), timeout=3).close()
        start = time.time()
        requests.head("https://www.google.com", timeout=5)
        ms = int((time.time() - start) * 1000)
        speak(f"Online, {ms}ms.")
        log.info(f"Internet check: online, {ms}ms.")
    except OSError:
        speak("No connection.")
        log.warning("Internet check: offline.")


def handle_audio_switch(device: str | None = None) -> None:
    import random
    speak(random.choice([
        "Switching output.",
        "Cycling audio.",
        "Done.",
    ]))
    if device:
        log.info(f"Audio switch: specific device '{device}' requested but not supported; cycling instead.")
    user32 = ctypes.windll.user32
    user32.keybd_event(VK_ALT, 0, KEYEVENTF_KEYDOWN, 0)
    user32.keybd_event(VK_F11, 0, KEYEVENTF_KEYDOWN, 0)
    user32.keybd_event(VK_F11, 0, KEYEVENTF_KEYUP,   0)
    user32.keybd_event(VK_ALT, 0, KEYEVENTF_KEYUP,   0)
    log.info("Audio switch triggered via Alt+F11 (SoundSwitch hotkey).")
