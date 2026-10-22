"""Logging setup — must be the first module imported."""
import os
import sys
import time
import logging
import subprocess

_LOG_FILE  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "jarvis.log")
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


def _exc_hook(exc_type, exc_value, exc_tb):
    log.critical("Unhandled exception", exc_info=(exc_type, exc_value, exc_tb))


sys.excepthook = _exc_hook
