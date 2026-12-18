"""Screen time: which app was in front, and for how long. "What did I do today".

A named thread ("screen-time") samples the foreground window's process every
SCREEN_TIME_SAMPLE seconds; nothing is counted after SCREEN_TIME_IDLE seconds without
keyboard/mouse input, or while the PC is locked. Only process names and seconds are
kept — no window titles — in %LOCALAPPDATA%\\JARVIS\\screen_time.json, for
SCREEN_TIME_DAYS days.
"""
import ctypes
import ctypes.wintypes as wt
import datetime
import json
import os
import threading
import time

from config import APP_MAP, SCREEN_TIME_SAMPLE, SCREEN_TIME_IDLE, SCREEN_TIME_DAYS
from logging_config import log
from paths import data
from tts import speak, show_or_say

FILE = data("screen_time.json")
_lock = threading.Lock()
_days: dict = {}             # "YYYY-MM-DD" → {exe: seconds}
_loaded = False

# Processes that are the desktop/shell, not "an app you used".
_IGNORE = {"explorer.exe", "searchhost.exe", "startmenuexperiencehost.exe", "shellexperiencehost.exe",
           "lockapp.exe", "textinputhost.exe", "applicationframehost.exe", "pythonw.exe", "python.exe",
           "rundll32.exe", "dwm.exe", "winlogon.exe", "consent.exe"}
_NAMES = {"brave.exe": "Brave", "chrome.exe": "Chrome", "msedge.exe": "Edge", "firefox.exe": "Firefox",
          "code.exe": "VS Code", "discord.exe": "Discord", "spotify.exe": "Spotify", "steam.exe": "Steam",
          "steamwebhelper.exe": "Steam", "whatsapp.root.exe": "WhatsApp", "whatsapp.exe": "WhatsApp",
          "olk.exe": "Outlook", "winword.exe": "Word", "excel.exe": "Excel", "powerpnt.exe": "PowerPoint",
          "windowsterminal.exe": "Terminal", "wt.exe": "Terminal", "cmd.exe": "Command Prompt",
          "powershell.exe": "PowerShell", "mintty.exe": "Git Bash", "notepad.exe": "Notepad",
          "iracingsim64dx11.exe": "iRacing", "iracingui.exe": "iRacing", "acs.exe": "Assetto Corsa",
          "leagueclientux.exe": "League of Legends", "league of legends.exe": "League of Legends",
          "rocketleague.exe": "Rocket League", "vlc.exe": "VLC", "wireshark.exe": "Wireshark",
          "packettracer.exe": "Packet Tracer", "vmware.exe": "VMware", "taskmgr.exe": "Task Manager",
          "claude.exe": "Claude", "obsidian.exe": "Obsidian"}


class _LASTINPUTINFO(ctypes.Structure):
    _fields_ = [("cbSize", wt.UINT), ("dwTime", wt.DWORD)]


def _idle_seconds() -> float:
    li = _LASTINPUTINFO(ctypes.sizeof(_LASTINPUTINFO))
    if not ctypes.windll.user32.GetLastInputInfo(ctypes.byref(li)):
        return 0.0
    return ((ctypes.windll.kernel32.GetTickCount() - li.dwTime) & 0xFFFFFFFF) / 1000.0


def _foreground_exe() -> str | None:
    import psutil
    hwnd = ctypes.windll.user32.GetForegroundWindow()
    if not hwnd:
        return None                               # locked / secure desktop
    pid = wt.DWORD()
    ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    try:
        return psutil.Process(pid.value).name().lower()
    except psutil.Error:
        return None


def app_name(exe: str) -> str:
    if exe in _NAMES:
        return _NAMES[exe]
    for name, path in APP_MAP.items():
        if path and os.path.basename(str(path)).lower() == exe:
            return name.title() if len(name) > 3 else name.upper()
    return os.path.splitext(exe)[0].replace("_", " ").title()


def _load() -> None:
    global _days, _loaded
    if _loaded:
        return
    try:
        with open(FILE, encoding="utf-8") as f:
            _days = json.load(f)
    except (OSError, ValueError):
        _days = {}
    _loaded = True


def _save() -> None:
    cutoff = (datetime.date.today() - datetime.timedelta(days=SCREEN_TIME_DAYS)).isoformat()
    with _lock:
        for d in [d for d in _days if d < cutoff]:
            del _days[d]
        snap = json.dumps(_days)
    tmp = FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(snap)
    os.replace(tmp, FILE)


def record(exe: str, seconds: float, day: str | None = None) -> None:
    day = day or datetime.date.today().isoformat()
    with _lock:
        _load()
        bucket = _days.setdefault(day, {})
        bucket[exe] = bucket.get(exe, 0) + seconds


def _loop() -> None:
    with _lock:
        _load()
    last_save = time.time()
    while True:
        time.sleep(SCREEN_TIME_SAMPLE)
        try:
            if _idle_seconds() < SCREEN_TIME_IDLE:
                exe = _foreground_exe()
                if exe and exe not in _IGNORE:
                    record(exe, SCREEN_TIME_SAMPLE)
            if time.time() - last_save > 60:
                _save()
                last_save = time.time()
        except Exception as e:
            log.warning(f"Screen time sample failed: {e}")
            time.sleep(30)


def start_screen_time() -> None:
    threading.Thread(target=_loop, daemon=True, name="screen-time").start()


def totals(period: str) -> dict:
    """{app name: seconds} for "today", "yesterday" or "week" (last 7 days incl. today)."""
    today = datetime.date.today()
    if period == "yesterday":
        days = [today - datetime.timedelta(days=1)]
    elif period == "week":
        days = [today - datetime.timedelta(days=i) for i in range(7)]
    else:
        days = [today]
    out: dict = {}
    with _lock:
        _load()
        for d in days:
            for exe, secs in _days.get(d.isoformat(), {}).items():
                name = app_name(exe)
                out[name] = out.get(name, 0) + secs
    return dict(sorted(out.items(), key=lambda kv: kv[1], reverse=True))


def spoken_time(secs: float) -> str:
    mins = int(secs // 60)
    h, m = divmod(mins, 60)
    if h and m:
        return f"{h} hour{'s' * (h != 1)} {m} minute{'s' * (m != 1)}"
    if h:
        return f"{h} hour{'s' * (h != 1)}"
    return f"{m} minute{'s' * (m != 1)}" if m else "under a minute"


def _short(secs: float) -> str:
    h, m = divmod(int(secs // 60), 60)
    return f"{h}h {m:02d}m" if h else f"{m}m"


_PERIOD_WORD = {"today": "today", "yesterday": "yesterday", "week": "this week"}


def handle_screen_time(period: str = "today", app: str | None = None) -> None:
    t = totals(period)
    when = _PERIOD_WORD.get(period, "today")
    if app:
        key = next((k for k in t if k.lower() == app.lower()), None) or \
              next((k for k in t if app.lower() in k.lower()), None)
        if not key:
            speak(f"I haven't seen you use {app} {when}.")
        else:
            speak(f"{spoken_time(t[key])} on {key} {when}.")
        return
    total = sum(t.values())
    if total < 60:
        speak(f"I don't have any screen time for {when} yet. I count while JARVIS is running.")
        return
    top = list(t.items())[:3]
    msg = f"{spoken_time(total)} at the PC {when}. Most of it on " + \
          ", ".join(f"{k}, {spoken_time(v)}" for k, v in top[:-1]) + \
          (" and " if len(top) > 1 else "") + f"{top[-1][0]}, {spoken_time(top[-1][1])}."
    rows = [[k, _short(v), f"{v * 100 / total:.0f}%"] for k, v in list(t.items())[:12] if v >= 60]
    show_or_say(msg, {"title": "SCREEN TIME", "subtitle": when.upper(), "caption": _short(total) + " total",
                      "rows": rows, "cols": [[0, "w"], [0.7, "e"], [1.0, "e"]], "text": msg})
