"""Agent driver for JARVIS — run from the repo root with: py -3.10 .claude/skills/run-jarvis/driver.py <cmd>

  parse PHRASE...          intent_parser only; prints (intent, *args). No side effects.
  say PHRASE [--mute]      full process_command() as if spoken. REAL side effects
                           (opens apps, changes settings). --mute prints instead of speaking.
  status                   list running jarvis.py processes
  launch                   start the full app (tray + mic) like START_JARVIS.bat; refuses if one is running
  stop                     kill every running jarvis.py process
  shot [TITLE] [OUT.png]   screenshot one window by exact title (default "Jarvis — Timer")
"""
import ctypes
import os
import subprocess
import sys
import tempfile
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
sys.path.insert(0, ROOT)
os.chdir(ROOT)
sys.stdout.reconfigure(encoding="utf-8", errors="replace")

PYTHONW = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")


def cmd_parse(phrases):
    from intent_parser import parse_intent
    for p in phrases:
        print(f"{p!r:45} -> {parse_intent(p.lower())}")


def cmd_say(args):
    mute = "--mute" in args
    phrase = " ".join(a for a in args if a != "--mute")
    import tts
    import handlers
    real_speak = tts.speak

    def _speak(text):
        print(f"JARVIS: {text}", flush=True)
        if not mute:
            real_speak(text)

    # Handlers do `from tts import speak`, so each module holds its own reference.
    for mod in [tts, handlers] + [m for n, m in sys.modules.items() if n.startswith("handlers.")]:
        if getattr(mod, "speak", None) is real_speak:
            mod.speak = _speak
    handlers.process_command(phrase)
    if not mute:
        tts._tts_queue.join()


def _jarvis_pids():
    out = subprocess.run(
        ["powershell", "-NoProfile", "-Command",
         "Get-CimInstance Win32_Process -Filter \"Name like 'python%'\" | "
         "Where-Object { $_.CommandLine -match 'jarvis\\.py' } | "
         "ForEach-Object { \"$($_.ProcessId) $($_.CommandLine)\" }"],
        capture_output=True, text=True,
    ).stdout
    return [line.split(" ", 1) for line in out.splitlines() if line.strip()]


def cmd_status():
    procs = _jarvis_pids()
    if not procs:
        print("JARVIS not running.")
    for pid, cl in procs:
        print(f"running pid={pid}  {cl}")


def cmd_launch():
    if _jarvis_pids():
        print("Already running — refusing to start a second instance (mic + tray conflict). "
              "Use `stop` first.")
        sys.exit(1)
    flags = subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP
    subprocess.Popen([PYTHONW, os.path.join(ROOT, "jarvis.py")], cwd=ROOT, creationflags=flags)
    for _ in range(20):
        time.sleep(0.5)
        if _jarvis_pids():
            cmd_status()
            return
    print("Started, but no jarvis.py process found after 10s.")
    sys.exit(1)


def cmd_stop():
    procs = _jarvis_pids()
    for pid, _ in procs:
        subprocess.run(["taskkill", "/PID", pid, "/F"], capture_output=True)
        print(f"killed {pid}")
    if not procs:
        print("JARVIS not running.")


def cmd_shot(args):
    from PIL import ImageGrab
    title = args[0] if args else "Jarvis — Timer"
    out = args[1] if len(args) > 1 else os.path.join(tempfile.gettempdir(), "jarvis-shot.png")
    # Without per-monitor DPI awareness GetWindowRect returns scaled coords that
    # don't line up with ImageGrab's physical pixels.
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
    user32 = ctypes.windll.user32
    hwnd = 0
    for _ in range(20):
        hwnd = user32.FindWindowW(None, title)
        if hwnd:
            break
        time.sleep(0.5)
    if not hwnd:
        print(f"No window titled {title!r}.")
        sys.exit(1)
    user32.ShowWindow(hwnd, 9)  # SW_RESTORE
    user32.SetForegroundWindow(hwnd)
    time.sleep(0.4)
    # GetWindowRect includes Win11's invisible resize border (desktop bleeds in
    # at the edges); the DWM extended frame is the visible window.
    r = ctypes.wintypes.RECT()
    ctypes.windll.dwmapi.DwmGetWindowAttribute(hwnd, 9, ctypes.byref(r), ctypes.sizeof(r))
    ImageGrab.grab(bbox=(r.left, r.top, r.right, r.bottom), all_screens=True).save(out)
    print(f"saved {out} ({r.right - r.left}x{r.bottom - r.top})")


if __name__ == "__main__":
    import ctypes.wintypes  # noqa: F401
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    cmd, rest = sys.argv[1], sys.argv[2:]
    {"parse":  lambda: cmd_parse(rest),
     "say":    lambda: cmd_say(rest),
     "status": cmd_status,
     "launch": cmd_launch,
     "stop":   cmd_stop,
     "shot":   lambda: cmd_shot(rest)}.get(cmd, lambda: print(__doc__))()
