"""
╔══════════════════════════════════════════╗
║   JARVIS - LINKS Mark II                 ║
║   Lightweight Background Voice Assistant ║
╚══════════════════════════════════════════╝
Requires Python 3.10  (py -3.10 jarvis.py)
Install (run with py -3.10 -m pip install ...):
         speechrecognition pyttsx3 requests pyaudio pystray pillow
         edge-tts pygame psutil
         pyaudiowpatch            ← system audio loopback for music recognition
         demucs torch torchaudio  ← anime OST isolation (vocal removal)
         "numpy<2.0"              ← keep numpy 1.x; torch 2.2.2 crashes on numpy 2.x
         pypresence               ← Discord RPC for voice channel joining
Requires Ollama running locally: https://ollama.com  (ollama pull llama3.1:8b)
"""
import sys
import time
import threading

# ── Mandatory dependency check ────────────────────────────────────────────────
try:
    import requests         # noqa: F401
    import pyttsx3          # noqa: F401
    import speech_recognition as sr  # noqa: F401
    import pystray          # noqa: F401
    from PIL import Image   # noqa: F401
except ImportError as e:
    print(
        f"Missing dependency: {e}.\n"
        "Run: pip install speechrecognition pyttsx3 requests pyaudio pystray pillow"
    )
    sys.exit(1)

# ── Speech model first: it's the slowest thing to load, so it loads while
#    everything below is imported (listen_loop's own call is then a no-op) ──────
if __name__ == "__main__":
    import stt
    stt.load_async()

# ── Module imports (logging + config run at import time) ──────────────────────
from logging_config import log, begin_session
from tts import speak
from handlers.ai_handler import _check_ollama_startup
from tray import build_tray
from voice_listener import listen_loop
import presence
import game_watch

# ── Entry point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    log.info("═" * 50)
    log.info("JARVIS — LINKS Mark II starting up")
    log.info("═" * 50)
    _prev = begin_session()
    try:
        import ducking
        ducking.restore_leftovers()          # a crash mid-sentence left apps quiet
    except Exception:
        pass
    if _prev == "stopped":
        log.info("Previous session was ended without a clean exit (no crash report) — "
                 "Windows shutdown/sign-out or killed; not announced.")
    if _prev == "crash":
        log.warning("Previous session crashed — say 'run diagnostics' for a full report.")

        def _announce_recovery():
            time.sleep(12)          # after "Online."
            speak("Heads up. I crashed last time. "
                  "Say run diagnostics if anything seems off.")
        threading.Thread(target=_announce_recovery, daemon=True, name="recovery-notice").start()
    threading.Thread(target=_check_ollama_startup, daemon=True, name="ollama-check").start()
    presence.start()
    game_watch.start()
    try:
        from handlers.agenda import start_deadline_watch
        start_deadline_watch()
    except Exception as e:
        log.warning(f"Deadline watch not started: {e}")
    try:
        from handlers.clipboard import start_clipboard_watch
        start_clipboard_watch()
    except Exception as e:
        log.warning(f"Clipboard history not started: {e}")
    for _mod, _fn, _what in (("handlers.scheduler", "start_schedule_watch", "Scheduled commands"),
                             ("handlers.inbox", "start_message_watch", "New-message watch"),
                             ("handlers.info", "start_f1_watch", "F1 alerts"),
                             ("handlers.deals", "start_deal_watch", "Game sale watch"),
                             ("handlers.prayer", "start_prayer_watch", "Prayer reminders"),
                             ("handlers.session", "start_session_watch", "Last-session tracking"),
                             ("handlers.screentime", "start_screen_time", "Screen time")):
        try:
            getattr(__import__(_mod, fromlist=[_fn]), _fn)()
        except Exception as e:
            log.warning(f"{_what} not started: {e}")

    try:
        from handlers.transit import restore_leave_alert
        restore_leave_alert()
    except Exception as e:
        log.warning(f"Bus alert not restored: {e}")

    def _start_listener():
        def _watchdog():
            while True:
                try:
                    listen_loop()
                    # Normal return means no microphone — retry slowly so a
                    # mic plugged in later is picked up without a busy loop.
                    time.sleep(10)
                except Exception as e:
                    log.critical(f"listen_loop crashed: {e}", exc_info=True)
                    try:
                        speak("Voice listener restarting, sir.")
                    except Exception:
                        pass
                    time.sleep(3)
        threading.Thread(target=_watchdog, daemon=True, name="listen-watchdog").start()

    try:
        tray = build_tray(on_ready=_start_listener)
        log.info("Starting system tray (main thread)...")
        tray.run(setup=tray._jarvis_setup)
    except Exception as e:
        log.critical(f"Fatal error: {e}", exc_info=True)
        sys.exit(1)
