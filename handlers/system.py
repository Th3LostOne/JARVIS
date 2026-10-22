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
from logging_config import _NO_WINDOW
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


def handle_weather() -> None:
    from handlers.apps import open_in_brave
    open_in_brave("https://wttr.in/?lang=en")
    log.info("Opened weather.")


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


def handle_brightness(direction: str) -> None:
    val = "10" if direction == "up" else "-10"
    speak(f"Brightness {direction}.")
    try:
        subprocess.run(["nircmd.exe", "changebrightness", val], creationflags=_NO_WINDOW)
        log.info(f"Brightness {direction}.")
    except FileNotFoundError:
        speak("nircmd not installed.")
        log.error("nircmd.exe not found — brightness control unavailable.")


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
            local_ip = socket.gethostbyname(socket.gethostname())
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
        socket.create_connection(("8.8.8.8", 53), timeout=3)
        start = time.time()
        requests.get("https://www.google.com", timeout=5)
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
