"""Where JARVIS keeps runtime files: %LOCALAPPDATA%\\JARVIS, not the (OneDrive-synced) repo.

Logs, caches, sign-in tokens and IPC files change constantly; in OneDrive that meant
endless sync traffic and OAuth tokens copied to the cloud. Your own data (notes,
.jarvis_memory.json) stays in the project folder so OneDrive keeps backing it up.

Imports nothing from JARVIS, so logging_config and the standalone apps (hud_app.py,
timer_app.py) can all use it. Files left in the repo by older versions are moved over
once, on first import.
"""
import os
import shutil

REPO_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "JARVIS")
os.makedirs(DATA_DIR, exist_ok=True)


def data(name: str) -> str:
    return os.path.join(DATA_DIR, name)


_MOVED = (
    "jarvis.log", "discord_utils.log", "crash_reports", "diagnostics", ".session_active",
    ".tts_cache", ".spotify_token_cache", ".discord_token_cache", ".outlook_token_cache",
    ".timer_queue.json", ".timer_state.json", ".timer_pid", ".reminders.json",
    ".hud_pid", ".hud_signal", ".hud_status.json", ".duck_state.json",
)


def _migrate() -> None:
    for name in _MOVED:
        old, new = os.path.join(REPO_DIR, name), data(name)
        if not os.path.exists(old):
            continue
        try:
            if name == ".outlook_token_cache" or os.path.exists(new):
                # Outlook support is gone; an older copy elsewhere is superseded.
                shutil.rmtree(old) if os.path.isdir(old) else os.remove(old)
            else:
                shutil.move(old, new)
        except OSError:
            pass                     # in use by a still-running old instance — next start


_migrate()
