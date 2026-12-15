"""PC temperatures by voice: "how hot is my GPU", "what's my CPU temp".
The readings come from hwtemps.py (shared with the Command Center)."""
import logging
import re

from hwtemps import cpu_info, cpu_temp, gpu_temps, main_gpu, short_gpu_name  # noqa: F401
from tts import speak

log = logging.getLogger("JARVIS")


def handle_temps(which: str = "all") -> None:
    parts = []
    if which in ("gpu", "all"):
        try:
            g = main_gpu()
        except Exception as e:
            log.warning(f"GPU temperature read failed: {e}")
            g = None
        if g:
            fan = f", fan at {g['fan']:,} RPM" if g["fan"] else ""
            verdict = (" That's hot." if g["temp"] >= 85 else
                       " Nice and cool." if g["temp"] < 50 and which == "gpu" else "")
            parts.append(f"Your {short_gpu_name(g['name'])} is at {g['temp']:.0f} degrees{fan}.{verdict}")
        elif which == "gpu":
            parts.append("Your graphics driver doesn't report a temperature.")
    if which in ("cpu", "all"):
        c, name = cpu_info()
        if c is not None:
            who = re.sub(r"^(?:AMD|Intel\(R\)|Intel)\s+", "", name) if name else "CPU"
            parts.append(f"{'Your ' + who + ' is at' if which == 'cpu' else who + ' at'} {c:.0f} degrees."
                         + (" That's hot." if c >= 85 else ""))
        elif which == "cpu":
            parts.append("I can't read your CPU temperature right now. Start LibreHardwareMonitor "
                         "as admin, with its web server on, and I'll read it from there.")
    speak(" ".join(parts) or "I couldn't read any temperatures.")
    log.info(f"Temps ({which}): {' '.join(parts)}")
