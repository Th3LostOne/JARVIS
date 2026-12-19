"""System tray icon and menu."""
import os
import sys
import time
import logging
import threading
import subprocess

import pystray
from PIL import Image, ImageDraw

from logging_config import _LOG_FILE, _NO_WINDOW, end_session
from config import FOLDER_MAP, NOTES_FILE, BASE_DIR
from tts import speak
from handlers import process_command
from handlers.ai_handler import _ensure_ollama
import hud_bridge
import state

log = logging.getLogger("JARVIS")


def make_icon() -> Image.Image:
    img = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
    d   = ImageDraw.Draw(img)
    d.ellipse([0, 0, 63, 63], fill=(0, 20, 40))
    d.text((20, 14), "J", fill=(0, 212, 255))
    return img


def build_tray(on_ready=None) -> pystray.Icon:
    def on_quit(icon, _):
        log.info("\U0001f44b Shutting down.")
        end_session()
        icon.stop()
        os._exit(0)

    def on_restart_jarvis(icon, _):
        def _do():
            speak("Restarting JARVIS. Back in a moment, sir.")
            log.info("Self-restart initiated from tray.")
            end_session()
            icon.stop()
            subprocess.Popen(
                [sys.executable, os.path.join(BASE_DIR, "jarvis.py")],
                creationflags=_NO_WINDOW,
            )
            time.sleep(2)
            os._exit(0)
        threading.Thread(target=_do, daemon=True).start()

    def on_status(icon, _):
        threading.Thread(
            target=speak, args=("All systems are fully operational, sir.",), daemon=True
        ).start()

    def on_open_log(icon, _):
        try:
            os.startfile(_LOG_FILE)
        except Exception as e:
            log.error(f"Could not open log: {e}")

    def on_open_notes(icon, _):
        if not os.path.exists(NOTES_FILE):
            with open(NOTES_FILE, "w", encoding="utf-8"):
                pass
        try:
            os.startfile(NOTES_FILE)
        except Exception as e:
            log.error(f"Could not open notes: {e}")

    def on_open_downloads(icon, _):
        path = FOLDER_MAP.get("downloads")
        if path:
            os.startfile(path)

    def on_open_desktop(icon, _):
        path = FOLDER_MAP.get("desktop")
        if path:
            os.startfile(path)

    def on_screenshot(icon, _):
        threading.Thread(
            target=process_command, args=("take a screenshot",), daemon=True
        ).start()

    def on_system_status(icon, _):
        threading.Thread(
            target=process_command, args=("system status",), daemon=True
        ).start()

    def on_lock(icon, _):
        threading.Thread(
            target=process_command, args=("lock screen",), daemon=True
        ).start()

    def on_restart_ollama(icon, _):
        def _do():
            speak("Restarting Ollama, sir. One moment.")
            try:
                subprocess.run(
                    ["taskkill", "/f", "/im", "ollama.exe"],
                    capture_output=True, creationflags=_NO_WINDOW,
                )
                time.sleep(1)
            except Exception:
                pass
            if _ensure_ollama():
                speak("Ollama is back online, sir.")
            else:
                speak("I was unable to restart Ollama, sir. Please check your installation.")
        threading.Thread(target=_do, daemon=True).start()

    def on_help(icon, _):
        # Opens the Command Center (hud_app.py) — the full, searchable command list.
        def _do():
            if not hud_bridge.open_hud():
                import ctypes
                ctypes.windll.user32.MessageBoxW(
                    0, "Couldn't open the Command Center — see jarvis.log.\n"
                       "Full list: docs/JARVIS_COMMANDS.txt", "JARVIS", 0x30)
        threading.Thread(target=_do, daemon=True).start()

    def on_diagnostics(icon, _):
        threading.Thread(target=process_command, args=("run diagnostics",),
                         daemon=True).start()

    def on_crash_reports(icon, _):
        from logging_config import CRASH_DIR
        os.makedirs(CRASH_DIR, exist_ok=True)
        os.startfile(CRASH_DIR)

    def _setup(icon):
        icon.visible = True
        log.info("System tray icon is now visible.")
        if on_ready:
            on_ready()

    menu = pystray.Menu(
        pystray.MenuItem("JARVIS \u2014 LINKS Mark II", None, enabled=False),
        pystray.Menu.SEPARATOR,
        pystray.MenuItem("Status",                on_status),
        pystray.MenuItem("Screenshot",            on_screenshot),
        pystray.MenuItem("System Info",           on_system_status),
        pystray.MenuItem("Lock Screen",           on_lock),
        pystray.Menu.SEPARATOR,
        pystray.MenuItem("Open Downloads",        on_open_downloads),
        pystray.MenuItem("Open Desktop",          on_open_desktop),
        pystray.MenuItem("Open Notes",            on_open_notes),
        pystray.MenuItem("View Log",              on_open_log),
        pystray.MenuItem("Restart Ollama",        on_restart_ollama),
        pystray.MenuItem("Run Diagnostics",       on_diagnostics),
        pystray.MenuItem("Open Crash Reports",    on_crash_reports),
        pystray.Menu.SEPARATOR,
        pystray.MenuItem("Command Center",        on_help, default=True),
        pystray.Menu.SEPARATOR,
        pystray.MenuItem("Restart JARVIS",        on_restart_jarvis),
        pystray.MenuItem("Quit JARVIS",           on_quit),
    )
    tray = pystray.Icon("JARVIS", make_icon(), "JARVIS \u2014 Listening", menu)
    tray._jarvis_setup = _setup
    state.tray_icon = tray                      # state.notify() shows Windows notifications
    return tray
