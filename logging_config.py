"""Logging setup — must be the first module imported."""
import os
import sys
import time
import logging
import subprocess

from paths import data   # runtime files live in %LOCALAPPDATA%\JARVIS

_LOG_FILE  = data("jarvis.log")
_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)


class HourlyClearHandler(logging.FileHandler):
    """File handler that wipes the log once per hour to keep it small."""
    def __init__(self, filename, mode="a", encoding=None, delay=False):
        super().__init__(filename, mode, encoding, delay)
        self.next_clear = time.time() + 3600

    def emit(self, record):
        if time.time() >= self.next_clear:
            self.close()
            with open(self.baseFilename, "w", encoding=self.encoding):
                pass
            self.stream = self._open()
            self.next_clear = time.time() + 3600
        super().emit(record)


_log_handlers = [HourlyClearHandler(_LOG_FILE, encoding="utf-8")]
try:
    _console_stream = open(
        sys.stdout.fileno(), mode="w", encoding="utf-8", errors="replace", closefd=False
    )
    _log_handlers.append(logging.StreamHandler(_console_stream))
except Exception:
    pass

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=_log_handlers,
)
log = logging.getLogger("JARVIS")

CRASH_DIR = data("crash_reports")
_MAX_CRASH_REPORTS = 30


# ── Recent problems (for "run diagnostics") ──────────────────────────────────
class _RecentProblems(logging.Handler):
    """Keeps the last WARNING+ records in memory so diagnostics can report them
    without reading jarvis.log (which is cleared hourly anyway)."""
    def __init__(self, capacity: int = 60):
        super().__init__(level=logging.WARNING)
        import collections
        self.records = collections.deque(maxlen=capacity)

    def emit(self, record):
        try:
            self.records.append((record.created, record.levelname, record.getMessage()))
        except Exception:
            pass


_recent = _RecentProblems()
logging.getLogger().addHandler(_recent)


def recent_problems() -> list:
    """[(unix_time, level, message)] — oldest first."""
    return list(_recent.records)


# ── Crash reports ─────────────────────────────────────────────────────────────
def write_crash_report(title: str, exc_info) -> str | None:
    """Write a timestamped traceback file to crash_reports/. Returns its path."""
    try:
        import platform
        import traceback
        import threading as _th
        os.makedirs(CRASH_DIR, exist_ok=True)
        stamp = time.strftime("%Y%m%d_%H%M%S")
        path = os.path.join(CRASH_DIR, f"crash_{stamp}.txt")
        with open(path, "w", encoding="utf-8") as f:
            f.write(f"JARVIS crash report — {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"{title}\n")
            f.write(f"Thread: {_th.current_thread().name}\n")
            f.write(f"Python {platform.python_version()} on {platform.platform()}\n\n")
            f.write("".join(traceback.format_exception(*exc_info)))
            f.write("\nRecent warnings/errors before the crash:\n")
            for ts, lvl, msg in recent_problems()[-15:]:
                f.write(f"  {time.strftime('%H:%M:%S', time.localtime(ts))} [{lvl}] {msg}\n")
        reports = sorted(f for f in os.listdir(CRASH_DIR) if f.startswith("crash_"))
        for old in reports[:-_MAX_CRASH_REPORTS]:
            try:
                os.remove(os.path.join(CRASH_DIR, old))
            except OSError:
                pass
        return path
    except Exception:
        return None


class _CrashReportHandler(logging.Handler):
    """Any CRITICAL record carrying a traceback becomes a crash report — covers
    unhandled exceptions, the listener watchdog and the tray's fatal path."""
    def __init__(self):
        super().__init__(level=logging.CRITICAL)

    def emit(self, record):
        if record.exc_info and record.exc_info[0] is not None:
            write_crash_report(record.getMessage(), record.exc_info)


logging.getLogger().addHandler(_CrashReportHandler())


def _exc_hook(exc_type, exc_value, exc_tb):
    log.critical("Unhandled exception", exc_info=(exc_type, exc_value, exc_tb))


def _thread_exc_hook(args):
    # sys.excepthook never sees worker-thread crashes; under pythonw they'd be lost.
    if args.exc_type is SystemExit:
        return
    name = args.thread.name if args.thread else "?"
    log.critical(f"Unhandled exception in thread {name!r}",
                 exc_info=(args.exc_type, args.exc_value, args.exc_traceback))


sys.excepthook = _exc_hook
import threading as _threading  # noqa: E402
_threading.excepthook = _thread_exc_hook


# ── Session marker — detects a crash / kill since the last clean exit ────────
SESSION_FILE = data(".session_active")
# "clean" | "crash" | "stopped" | "reboot" | "first" — set by begin_session()
last_session = "first"


def _crashed_since(t: float) -> bool:
    """True if a crash report was written after time t."""
    try:
        return any(os.path.getmtime(os.path.join(CRASH_DIR, f)) > t
                   for f in os.listdir(CRASH_DIR) if f.startswith("crash_"))
    except OSError:
        return False


def begin_session() -> str:
    """Call once at startup. A leftover marker means the previous run never
    reached end_session(). That only counts as a crash ("crash") if it left a
    crash report; otherwise it was just ended from outside ("stopped") —
    Windows shutting down or signing out kills JARVIS without a clean exit,
    and with Fast Startup the boot time doesn't change, so the reboot check
    alone flagged every normal day as a crash."""
    global last_session
    try:
        if os.path.exists(SESSION_FILE):
            marker_time = os.path.getmtime(SESSION_FILE)
            try:
                import psutil
                rebooted = psutil.boot_time() > marker_time
            except Exception:
                rebooted = False
            if _crashed_since(marker_time):
                last_session = "crash"
            else:
                last_session = "reboot" if rebooted else "stopped"
        else:
            last_session = "clean" if os.path.exists(_LOG_FILE) else "first"
        with open(SESSION_FILE, "w", encoding="utf-8") as f:
            f.write(f"{os.getpid()} {time.time():.0f}")
    except OSError:
        pass
    return last_session


def end_session() -> None:
    """Call right before a deliberate exit (Quit, restart JARVIS)."""
    try:
        os.remove(SESSION_FILE)
    except OSError:
        pass
