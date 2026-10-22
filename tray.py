"""System tray icon and menu."""
import os
import sys
import time
import logging
import threading
import subprocess

import pystray
from PIL import Image, ImageDraw

from logging_config import log as _root_log, _LOG_FILE, _NO_WINDOW
from config import FOLDER_MAP, NOTES_FILE, BASE_DIR
from tts import speak
from handlers import process_command
from handlers.ai_handler import _ensure_ollama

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
        icon.stop()
        os._exit(0)

    def on_restart_jarvis(icon, _):
        def _do():
            speak("Restarting JARVIS. Back in a moment, sir.")
            log.info("Self-restart initiated from tray.")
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
        import ctypes
        help_text = (
            "JARVIS Voice Commands:\n\n"
            "APPS:      'open [app]', 'close/quit [app]'\n"
            "SITES:     'open youtube', 'go to github', 'load [url]'\n"
            "SEARCH:    'search for [query]', 'google [query]'\n"
            "MEDIA:     'play', 'pause', 'next song', 'previous song', 'stop music'\n"
            "            'what's playing', 'now playing', 'current song'\n"
            "            'shazam this', 'what song is this' (system audio ID)\n"
            "            'what's the OST', 'anime OST' (vocal removal + Shazam)\n"
            "SPOTIFY:   'add to [playlist]', 'save to [playlist]' (after ID)\n"
            "            'set up Spotify' (one-time authorisation)\n"
            "AUDIO:     'switch audio', 'switch to headphones/speakers'\n"
            "VOLUME:    'volume up/down', 'mute', 'set volume to 50'\n"
            "TIME:      'what time is it', 'what's the date'\n"
            "            'what time is it in Tokyo'\n"
            "SYSTEM:    'system status', 'battery', 'lock screen'\n"
            "            'brightness up/down'\n"
            "            'shutdown', 'restart', 'sleep', 'restart JARVIS'\n"
            "            'empty recycle bin'\n"
            "SCREENSHOT: 'screenshot', 'screenshot named report in downloads'\n"
            "            'screenshot in a new folder called diagrams'\n"
            "NETWORK:   'what's my ip', 'public ip', 'check my internet'\n"
            "WINDOW:    'minimize window', 'maximize window', 'close window'\n"
            "THEME:     'dark mode', 'light mode', 'toggle theme'\n"
            "SETTINGS:  'open settings'\n"
            "            'sound / display / bluetooth / wifi / network settings'\n"
            "FOLDERS:   'open downloads/desktop/documents/pictures/music/videos'\n"
            "NOTES:     'note that [text]', 'read my notes', 'clear my notes'\n"
            "WEATHER:   'what's the weather'\n"
            "MATH:      'what is 5 + 3 * 2'\n"
            "CONVERT:   'convert 5 miles to kilometers'\n"
            "            'convert 100 fahrenheit to celsius'\n"
            "DEFINE:    'define [word]', 'what does [word] mean'\n"
            "LOOKUP:    'who is [person]', 'tell me about [topic]'\n"
            "TIMERS:    'set a timer for 5 minutes', 'cancel timer'\n"
            "            'list timers', 'my timers'\n"
            "REMINDER:  'remind me in 10 minutes to check the oven'\n"
            "STOPWATCH: 'start stopwatch', 'stop stopwatch'\n"
            "            'check stopwatch', 'reset stopwatch'\n"
            "CLIPBOARD: 'what's in my clipboard'\n"
            "MODES:     'work mode', 'gaming mode', 'anime mode'\n"
            "            'research mode', 'exam mode', 'movie mode'\n"
            "NEWS:      'world news', 'news update', 'current events'\n"
            "            'f1 news', 'formula 1 update'\n"
            "FUN:       'tell me a joke', 'flip a coin', 'roll a dice'\n"
            "            'random number between 1 and 100'\n"
            "            'say that again', 'repeat that'\n"
            "AI:        anything else \u2192 Ollama (llama3)"
        )
        def _do():
            try:
                ctypes.windll.user32.MessageBoxW(0, help_text, "JARVIS \u2014 Voice Commands", 0x40)
            except Exception:
                log.info(help_text)
        threading.Thread(target=_do, daemon=True).start()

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
        pystray.Menu.SEPARATOR,
        pystray.MenuItem("Voice Commands (Help)", on_help),
        pystray.Menu.SEPARATOR,
        pystray.MenuItem("Restart JARVIS",        on_restart_jarvis),
        pystray.MenuItem("Quit JARVIS",           on_quit),
    )
    tray = pystray.Icon("JARVIS", make_icon(), "JARVIS \u2014 Listening", menu)
    tray._jarvis_setup = _setup
    return tray
