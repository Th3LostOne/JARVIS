"""OS, window, battery, screenshot, brightness, theme, and system handlers."""
import os
import re
import sys
import ctypes
import logging
import datetime
import socket
import subprocess
import tempfile
import threading
import time

import requests

from config import (
    FOLDER_MAP, BASE_DIR,
    VK_WIN, VK_DOWN, VK_UP, VK_F4, VK_ALT, VK_F11, VK_LEFT, VK_RIGHT, VK_SHIFT, VK_G,
    VK_R, VK_SNAPSHOT, VK_CTRL,
    KEYEVENTF_KEYDOWN, KEYEVENTF_KEYUP,
)
from logging_config import _NO_WINDOW, end_session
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


# â”€â”€ Handlers â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
def _power_countdown(label: str, cmd: list, seconds: int = 10) -> None:
    """Announce a power action and run it unless "abort"/"cancel" is heard first.
    While pending, voice_listener accepts abort phrases without the wake word."""
    state.shutdown_flag.clear()
    state.power_pending = label
    speak(f"{label} in {seconds} seconds. Say abort to cancel.")

    def _do():
        try:
            if not state.shutdown_flag.wait(timeout=seconds + 3):  # +3: let the warning finish
                log.info(f"{label} proceeding â€” no abort received.")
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
        _stop_tts()  # bare "stop"/"cancel" â€” just go quiet


def handle_shutdown() -> None:
    _power_countdown("Shutting down", ["shutdown", "/s", "/t", "1"])


def handle_restart_jarvis() -> None:
    speak("Restarting JARVIS. Back in a moment.")
    log.info("Self-restart initiated.")
    end_session()                      # deliberate â€” not a crash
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


def handle_system_status() -> None:
    try:
        import psutil
        cpu     = psutil.cpu_percent(interval=1)
        ram_pct = psutil.virtual_memory().percent
        speak(f"CPU {cpu:.0f}%, RAM {ram_pct:.0f}%.")
        log.info(f"System status: CPU {cpu}%, RAM {ram_pct}%")
    except ImportError:
        speak("psutil not installed.")


_PROC_NAMES = {
    "msedge": "Edge", "chrome": "Chrome", "brave": "Brave", "firefox": "Firefox",
    "code": "VS Code", "discord": "Discord", "spotify": "Spotify", "steam": "Steam",
    "steamwebhelper": "Steam", "explorer": "File Explorer", "ollama": "Ollama",
    "ollama_llama_server": "Ollama", "ollama app": "Ollama", "dwm": "Windows graphics",
    "msmpeng": "Windows Defender", "memcompression": "Memory compression",
    "searchhost": "Windows Search", "wallpaper64": "Wallpaper Engine",
    "wallpaper32": "Wallpaper Engine", "python": "Python", "pythonw": "JARVIS / Python",
    "iracingsim64dx11": "iRacing", "acs": "Assetto Corsa", "rocketleague": "Rocket League",
    "leagueclient": "League of Legends", "league of legends": "League of Legends",
    "riotclientservices": "Riot Client", "vmware-vmx": "VMware", "audiodg": "Windows audio",
    "llama-server": "Ollama", "svchost": "Windows services", "wmiprvse": "Windows management",
    "asusfancontrolservice": "Asus fan control", "steelseriesgg": "SteelSeries GG",
    "steelseriesengine": "SteelSeries GG", "nvcontainer": "Nvidia", "nvidia web helper": "Nvidia",
    "radeonsoftware": "AMD Radeon", "onedrive": "OneDrive", "teams": "Teams", "ms-teams": "Teams",
    "msedgewebview2": "Edge WebView", "runtimebroker": "Windows runtime", "obs64": "OBS",
}
_SKIP_PROCS = {"system idle process", "idle", "system", "registry", "memory compression"}


def _friendly_proc(name: str) -> str:
    base = name.lower().removesuffix(".exe")
    return _PROC_NAMES.get(base, base.replace("_", " ").title())


def top_processes(kind: str = "cpu", n: int = 3) -> list:
    """[(friendly name, value)] â€” value is % of total CPU, or MB of RAM.
    Grouped by app, so Chrome's 30 helper processes count as one."""
    import psutil
    totals: dict = {}
    procs = list(psutil.process_iter(["name", "memory_info"]))
    if kind == "cpu":
        for p in procs:
            try:
                p.cpu_percent(None)          # prime the counter
            except psutil.Error:
                pass
        time.sleep(1.0)
    ncpu = psutil.cpu_count() or 1
    for p in procs:
        try:
            name = p.info["name"] or ""
            if name.lower().removesuffix(".exe") in _SKIP_PROCS or not name:
                continue
            val = (p.cpu_percent(None) / ncpu if kind == "cpu"
                   else p.info["memory_info"].rss / 2**20)
        except (psutil.Error, AttributeError):
            continue
        key = _friendly_proc(name)
        totals[key] = totals.get(key, 0.0) + val
    return sorted(totals.items(), key=lambda kv: kv[1], reverse=True)[:n]


def handle_top_processes(kind: str = "cpu") -> None:
    try:
        import psutil
    except ImportError:
        speak("psutil isn't installed.")
        return
    top = top_processes(kind)
    if not top:
        speak("I couldn't read the process list.")
        return
    if kind == "cpu":
        total = psutil.cpu_percent(interval=None)
        if top[0][1] < 2:
            speak(f"Nothing's working hard. CPU is at {total:.0f} percent overall.")
            return
        parts = [f"{n} {v:.0f} percent" for n, v in top if v >= 1]
        speak(f"CPU is at {total:.0f} percent. Top users: {', '.join(parts)}.")
    else:
        vm = psutil.virtual_memory()
        fmt = lambda mb: f"{mb / 1024:.1f} gigs" if mb >= 1024 else f"{mb:.0f} megs"  # noqa: E731
        parts = [f"{n} {fmt(v)}" for n, v in top]
        speak(f"Memory is {vm.percent:.0f} percent used. Biggest: {', '.join(parts)}.")
    log.info(f"Top {kind}: {top}")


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


def _brightness_nircmd(direction: str, level: int | None) -> None:
    val = str(level) if direction == "set" else ("10" if direction == "up" else "-10")
    cmd = "setbrightness" if direction == "set" else "changebrightness"
    subprocess.run(["nircmd.exe", cmd, val], creationflags=_NO_WINDOW, check=False)


def handle_brightness(direction: str, level: int | None = None) -> None:
    """All monitors. Laptop panels via WMI, external monitors via DDC/CI
    (screen-brightness-control). Falls back to nircmd if the package is missing."""
    step = 10
    try:
        import screen_brightness_control as sbc
        if direction == "set":
            target = max(0, min(100, level))
            sbc.set_brightness(target)
            speak(f"Brightness {target} percent.")
        else:
            current = sbc.get_brightness()
            for i, cur in enumerate(current):
                new = cur + step if direction == "up" else cur - step
                sbc.set_brightness(max(0, min(100, new)), display=i)
            avg = round(sum(sbc.get_brightness()) / max(len(current), 1))
            speak(f"Brightness {direction}, {avg} percent.")
        log.info(f"Brightness {direction} {level if level is not None else ''}".strip())
    except ImportError:
        try:
            _brightness_nircmd(direction, level)
            speak(f"Brightness {direction}.")
        except FileNotFoundError:
            speak("Brightness control isn't installed.")
            log.error("Neither screen-brightness-control nor nircmd available.")
    except Exception as e:
        speak("Couldn't change brightness.")
        log.error(f"Brightness error: {e}")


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


# Windows Night Light state lives in an undocumented CloudStore blob. Layout:
#   [0:10] header  [10:15] varint unix timestamp  [15:18] 2A 2B 0E  [18] payload size
#   [19:23] 43 42 01 00  then "10 00" only when ON, then the rest (D0 0A 02 ...).
# Windows applies a write only if the timestamp is newer than the last one.
_NIGHT_LIGHT_KEY = (
    r"Software\Microsoft\Windows\CurrentVersion\CloudStore\Store\DefaultAccount\Current"
    r"\default$windows.data.bluelightreduction.bluelightreductionstate"
    r"\windows.data.bluelightreduction.bluelightreductionstate"
)


def _varint(n: int) -> bytes:
    out = bytearray()
    while True:
        b = n & 0x7F
        n >>= 7
        if n:
            out.append(b | 0x80)
        else:
            out.append(b)
            return bytes(out)


def handle_night_light(mode: str) -> None:
    """Night Light applies to every connected monitor. Strength (how little blue
    is left) is the slider in Settings â†’ Display â†’ Night light; 100% is warmest."""
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _NIGHT_LIGHT_KEY,
                             0, winreg.KEY_READ | winreg.KEY_WRITE)
        with key:
            data, kind = winreg.QueryValueEx(key, "Data")
            if data[:4] != b"CB\x01\x00" or data[8:10] != b"\x2a\x06" or len(data) < 25:
                raise ValueError(f"unrecognised Night Light blob: {data.hex(' ')}")
            is_on = data[23:25] == b"\x10\x00"
            enable = (not is_on) if mode == "toggle" else (mode == "on")
            if enable != is_on:
                rest = data[25:] if is_on else data[23:]
                new = (data[:10] + _varint(int(time.time())) + data[15:18]
                       + bytes([data[18] + (2 if enable else -2)]) + data[19:23]
                       + (b"\x10\x00" if enable else b"") + rest)
                winreg.SetValueEx(key, "Data", 0, kind, new)
        speak("Night light on." if enable else "Night light off.")
        log.info(f"Night light {'on' if enable else 'off'}.")
    except Exception as e:
        speak("Couldn't change night light.")
        log.error(f"Night light error: {e}")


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
        log.info("Recycle bin empty â€” cancelled by user.")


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
    elif action in ("snap_left", "snap_right"):
        vk = VK_LEFT if action == "snap_left" else VK_RIGHT
        speak("Snapping.")
        user32.keybd_event(VK_WIN, 0, KEYEVENTF_KEYDOWN, 0)
        user32.keybd_event(vk,     0, KEYEVENTF_KEYDOWN, 0)
        user32.keybd_event(vk,     0, KEYEVENTF_KEYUP,   0)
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
            # UDP "connect" sends nothing â€” it just asks the OS which adapter
            # would route to the internet. gethostbyname(hostname) often
            # returns a virtual adapter (VMware, VPN, WSL) instead.
            with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
                s.connect(("8.8.8.8", 80))
                local_ip = s.getsockname()[0]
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
        socket.create_connection(("8.8.8.8", 53), timeout=3).close()
        start = time.time()
        requests.head("https://www.google.com", timeout=5)
        ms = int((time.time() - start) * 1000)
        speak(f"Online, {ms}ms.")
        log.info(f"Internet check: online, {ms}ms.")
    except OSError:
        speak("No connection.")
        log.warning("Internet check: offline.")


_CF = "https://speed.cloudflare.com"


def _ping_stats(host: str = "1.1.1.1", count: int = 10) -> dict | None:
    out = subprocess.run(["ping", "-n", str(count), "-w", "1000", host], capture_output=True,
                         text=True, timeout=count * 2 + 5, creationflags=_NO_WINDOW).stdout
    times = [1 if m.group(1) == "<" else int(m.group(2))
             for m in re.finditer(r"time([=<])(\d+)\s*ms", out, re.I)]
    sent = count
    if not times:
        return {"loss": 100}
    jitter = (sum(abs(a - b) for a, b in zip(times, times[1:])) / (len(times) - 1)
              if len(times) > 1 else 0)
    return {"avg": sum(times) / len(times), "jitter": jitter,
            "loss": round(100 * (sent - len(times)) / sent)}


def handle_ping_test() -> None:
    speak("Pinging.")
    try:
        st = _ping_stats()
    except Exception as e:
        log.warning(f"Ping failed: {e}")
        speak("Ping failed.")
        return
    if st["loss"] == 100:
        speak("No replies at all. You look offline.")
        return
    verdict = ("Great for gaming." if st["avg"] < 30 and st["jitter"] < 5 and not st["loss"] else
               "Fine." if st["avg"] < 70 and st["loss"] < 2 else "That'll feel laggy.")
    loss = "no packet loss" if not st["loss"] else f"{st['loss']} percent packet loss"
    speak(f"Ping {st['avg']:.0f} milliseconds, jitter {st['jitter']:.0f}, {loss}. {verdict}")
    log.info(f"Ping: {st}")


def _download_mbps(seconds: float = 6.0) -> float:
    """One keep-alive connection, back-to-back 25 MB downloads (Cloudflare caps a
    single request at ~100 MB and throttles bursts of parallel ones). Cloudflare
    sometimes stalls a request outright, so a stall is dropped after 4 s and
    retried; the clock only counts time spent actually receiving data."""
    total, active = 0, 0.0
    hard_stop = time.perf_counter() + seconds + 12       # never more than ~18 s overall
    with requests.Session() as sess:
        while active < seconds and time.perf_counter() < hard_stop:
            try:
                with sess.get(f"{_CF}/__down?bytes=25000000", stream=True, timeout=(4, 4)) as r:
                    if r.status_code != 200:
                        break
                    t = time.perf_counter()
                    for chunk in r.iter_content(262144):
                        total += len(chunk)
                        now = time.perf_counter()
                        active += now - t
                        t = now
                        if active >= seconds:
                            break
            except requests.RequestException:
                continue                                  # stalled â€” try a fresh request
    return total * 8 / active / 1e6 if active > 0.5 else 0.0


def _upload_mbps(seconds: float = 5.0) -> float | None:
    """None if no upload completed (Cloudflare stalls or throttles uploads at times).
    Only time spent on successful posts counts; ~15 s hard stop either way."""
    payload = b"0" * 2**20                 # 1 MB posts
    sent, active = 0, 0.0
    hard_stop = time.perf_counter() + seconds + 10
    with requests.Session() as sess:
        while active < seconds and time.perf_counter() < hard_stop:
            t = time.perf_counter()
            try:
                r = sess.post(f"{_CF}/__up", data=payload, timeout=(4, 6))
            except requests.RequestException:
                if not sent:
                    continue                      # stalled before any success â€” retry
                break
            if r.status_code != 200:
                break
            sent += len(payload)
            active += time.perf_counter() - t
    return sent * 8 / active / 1e6 if sent and active > 0 else None


def handle_speed_test() -> None:
    speak("Running a speed test. About fifteen seconds.")
    try:
        ping = _ping_stats("1.1.1.1", 5)
        down = _download_mbps()
        up = _upload_mbps()
    except Exception as e:
        log.warning(f"Speed test failed: {e}")
        speak("The speed test failed.")
        return
    if down < 0.1:
        speak("I couldn't reach the speed test server.")
        return
    ping_txt = f", ping {ping['avg']:.0f} milliseconds" if ping and ping.get("avg") else ""
    up_txt = f", upload {up:.0f}" if up is not None else ""
    speak(f"Download {down:.0f} megabits{up_txt}{ping_txt}."
          + ("" if up is not None else " Upload couldn't be measured this time."))
    log.info(f"Speed test: down {down:.1f} Mbps, up {up} Mbps, ping {ping}")


def handle_storage() -> None:
    import psutil
    parts = []
    for p in psutil.disk_partitions(all=False):
        if "cdrom" in p.opts or not p.fstype:
            continue
        try:
            u = psutil.disk_usage(p.mountpoint)
        except OSError:
            continue
        drive = p.device.rstrip("\\").rstrip(":")
        parts.append((drive, u.free / 2**30, u.total / 2**30, u.percent))
    if not parts:
        speak("I couldn't read your drives.")
        return
    def gb(x):
        return f"{x / 1024:.1f} terabytes" if x >= 1000 else f"{x:.0f} gigs"
    said = [f"{d} drive, {gb(free)} free of {gb(total)}" for d, free, total, _ in parts]
    msg = ". ".join(said) + "."
    full = [d for d, free, total, pct in parts if pct >= 90]
    if full:
        msg += f" {' and '.join(full)} {'is' if len(full) == 1 else 'are'} nearly full."
    speak(msg)
    log.info(f"Storage: {parts}")


def handle_window_move(direction: str = "right") -> None:
    """Win+Shift+Arrow: move the focused window to the neighbouring monitor."""
    user32 = ctypes.windll.user32
    vk = VK_LEFT if direction == "left" else VK_RIGHT
    speak("Moving it.")
    for key in (VK_WIN, VK_SHIFT, vk):
        user32.keybd_event(key, 0, KEYEVENTF_KEYDOWN, 0)
    for key in (vk, VK_SHIFT, VK_WIN):
        user32.keybd_event(key, 0, KEYEVENTF_KEYUP, 0)
    log.info(f"Window moved {direction}.")


# â”€â”€ Game clips (Windows Game Bar "Record what happened") â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
_GAMEDVR_KEY = r"Software\Microsoft\Windows\CurrentVersion\GameDVR"
_clip_lock = threading.Lock()


def captures_dir() -> str:
    """Game Bar saves to <Videos known folder>\Captures (OneDrive-redirected here)."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders") as k:
            videos = winreg.QueryValueEx(k, "My Video")[0]
    except OSError:
        videos = os.path.join(os.path.expanduser("~"), "Videos")
    return os.path.join(videos, "Captures")


def game_bar_replay() -> dict:
    """{'enabled': bool, 'seconds': int} from Game Bar's background-recording settings."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _GAMEDVR_KEY) as k:
            def val(name, default):
                try:
                    return winreg.QueryValueEx(k, name)[0]
                except OSError:
                    return default
            enabled = bool(val("AppCaptureEnabled", 0)) and bool(val("HistoricalCaptureEnabled", 0))
            length, unit = int(val("HistoricalBufferLength", 30)), int(val("HistoricalBufferLengthUnit", 1))
        # unit 1 = seconds, 2 = minutes, 3 = hours
        secs = length * {1: 1, 2: 60, 3: 3600}.get(unit, 1)
        return {"enabled": enabled, "seconds": secs}
    except OSError:
        return {"enabled": False, "seconds": 0}


def _clip_game_name(filename: str) -> str:
    name = re.sub(r"\s+\d{1,2}_\d{1,2}_\d{4}\s+\d{1,2}_\d{2}_\d{2}\s*[AP]M.*$", "", filename)
    name = re.sub(r"\s*\(.*?\)", "", name).strip()
    return name or "the game"


def _span(secs: int) -> str:
    if secs % 60 == 0 and secs >= 60:
        m = secs // 60
        return f"{m} minute{'s' * (m != 1)}"
    return f"{secs} seconds"


def handle_clip() -> None:
    """'Clip that': Win+Alt+G saves Game Bar's rolling buffer, then confirm the file."""
    if not _clip_lock.acquire(blocking=False):
        return                                  # a double "clip that" saves one clip
    try:
        replay = game_bar_replay()
        if not replay["enabled"]:
            speak("Background recording is off. Turn on Record what happened in "
                  "Settings, Gaming, Captures, and I can clip.")
            return
        folder = captures_dir()
        try:
            existing = set(os.listdir(folder))
        except OSError:
            existing = set()
        user32 = ctypes.windll.user32
        for key in (VK_WIN, VK_ALT, VK_G):
            user32.keybd_event(key, 0, KEYEVENTF_KEYDOWN, 0)
        for key in (VK_G, VK_ALT, VK_WIN):
            user32.keybd_event(key, 0, KEYEVENTF_KEYUP, 0)
        log.info("Clip: sent Win+Alt+G.")
        # Game Bar writes the .mp4 a few seconds later; wait for it to appear.
        clip = None
        for _ in range(30):
            time.sleep(0.5)
            try:
                fresh = [f for f in os.listdir(folder)
                         if f.lower().endswith(".mp4") and f not in existing]
            except OSError:
                fresh = []
            if fresh:
                clip = max(fresh, key=lambda f: os.path.getmtime(os.path.join(folder, f)))
                break
        if clip:
            speak(f"Clipped the last {_span(replay['seconds'])} of {_clip_game_name(clip)}.")
            log.info(f"Clip saved: {clip}")
        else:
            speak("No clip appeared. Game Bar only records while a game window has focus.")
            log.warning("Clip: no new .mp4 in captures folder after 15s.")
    finally:
        _clip_lock.release()


def _press(*keys) -> None:
    user32 = ctypes.windll.user32
    for key in keys:
        user32.keybd_event(key, 0, KEYEVENTF_KEYDOWN, 0)
    for key in reversed(keys):
        user32.keybd_event(key, 0, KEYEVENTF_KEYUP, 0)


def _wait_new_capture(existing: set, ext: str, timeout: float = 15.0) -> str | None:
    folder = captures_dir()
    for _ in range(int(timeout / 0.5)):
        time.sleep(0.5)
        try:
            fresh = [f for f in os.listdir(folder)
                     if f.lower().endswith(ext) and f not in existing]
        except OSError:
            fresh = []
        if fresh:
            return max(fresh, key=lambda f: os.path.getmtime(os.path.join(folder, f)))
    return None


_recording = {"on": False, "since": 0.0}


def handle_game_capture(action: str) -> None:
    """Game Bar: screenshot (Win+Alt+PrtScn), record toggle (Win+Alt+R)."""
    try:
        existing = set(os.listdir(captures_dir()))
    except OSError:
        existing = set()
    if action == "screenshot":
        _press(VK_WIN, VK_ALT, VK_SNAPSHOT)
        shot = _wait_new_capture(existing, ".png", timeout=6)
        speak(f"Screenshot of {_clip_game_name(shot)} saved." if shot else
              "No screenshot appeared. Game Bar only captures the focused game.")
        return
    if action == "record_start":
        if _recording["on"]:
            speak("Already recording.")
            return
        _press(VK_WIN, VK_ALT, VK_R)
        _recording.update(on=True, since=time.time())
        speak("Recording.")
        log.info("Game Bar recording started.")
        return
    # record_stop
    if not _recording["on"]:
        # We may not know (started by hand) â€” Win+Alt+R would START one, so don't guess.
        speak("I didn't start a recording. Press Windows, Alt, R to stop one you started.")
        return
    _press(VK_WIN, VK_ALT, VK_R)
    mins = (time.time() - _recording["since"]) / 60
    _recording["on"] = False
    vid = _wait_new_capture(existing, ".mp4", timeout=20)
    speak(f"Recording saved, {mins:.0f} minute{'s' * (round(mins) != 1)} of "
          f"{_clip_game_name(vid)}." if vid and mins >= 1 else
          "Recording saved." if vid else "Recording stopped, but no file showed up yet.")
    log.info(f"Game Bar recording stopped: {vid}")


def handle_monitors_off() -> None:
    """Power down all displays (any mouse move / key press wakes them)."""
    speak("Screens off.")
    try:
        from tts import _tts_queue
        _tts_queue.join()                       # let "Screens off" finish first
    except Exception:
        time.sleep(1.5)
    time.sleep(0.5)
    # PostMessage, not SendMessage: a broadcast SendMessage can hang on a stuck window.
    ctypes.windll.user32.PostMessageW(0xFFFF, 0x0112, 0xF170, 2)   # WM_SYSCOMMAND, SC_MONITORPOWER, off
    log.info("Monitors off.")


# â”€â”€ Typing into the focused window (SendInput, Unicode â€” no clipboard) â”€â”€â”€â”€â”€â”€
class _KEYBDINPUT(ctypes.Structure):
    _fields_ = [("wVk", ctypes.c_ushort), ("wScan", ctypes.c_ushort), ("dwFlags", ctypes.c_ulong),
                ("time", ctypes.c_ulong), ("dwExtraInfo", ctypes.c_size_t)]


class _INPUT(ctypes.Structure):
    class _U(ctypes.Union):
        _fields_ = [("ki", _KEYBDINPUT), ("pad", ctypes.c_byte * 32)]
    _anonymous_ = ("u",)
    _fields_ = [("type", ctypes.c_ulong), ("u", _U)]


_KEYEVENTF_UNICODE = 0x0004
_NAMED_KEYS = {"enter": 0x0D, "return": 0x0D, "escape": 0x1B, "space": 0x20, "tab": 0x09,
               "backspace": 0x08, "delete": 0x2E}


def _send_unicode(text: str) -> None:
    inputs = []
    for ch in text:
        code = ord(ch)
        for flags in (_KEYEVENTF_UNICODE, _KEYEVENTF_UNICODE | KEYEVENTF_KEYUP):
            inp = _INPUT(type=1)
            inp.ki = _KEYBDINPUT(0, code, flags, 0, 0)
            inputs.append(inp)
    arr = (_INPUT * len(inputs))(*inputs)
    ctypes.windll.user32.SendInput(len(inputs), arr, ctypes.sizeof(_INPUT))


def _spoken_punctuation(text: str) -> str:
    """Dictation words â†’ symbols ("comma", "question mark", "new line")."""
    for word, sym in ((r"\s*\bnew (?:line|paragraph)\b\s*", "\n"), (r"\s*\bcomma\b", ","),
                      (r"\s*\b(?:period|full stop)\b", "."), (r"\s*\bquestion mark\b", "?"),
                      (r"\s*\bexclamation (?:mark|point)\b", "!"), (r"\s*\bcolon\b", ":")):
        text = re.sub(word, sym, text, flags=re.I)
    return text


def handle_type_text(text: str) -> None:
    out = _spoken_punctuation(text)
    out = out[:1].upper() + out[1:]
    # No spoken confirmation: the window you're typing in already shows it,
    # and speech would duck your audio for nothing.
    _send_unicode(out)
    log.info(f"Typed {len(out)} chars.")


def handle_read_selection() -> None:
    """Copy whatever is selected in the focused window and read it aloud.
    The previous clipboard contents are put back afterwards."""
    import pyperclip
    try:
        previous = pyperclip.paste()
    except Exception:
        previous = None
    sentinel = f"__jarvis_{time.time()}__"
    try:
        pyperclip.copy(sentinel)
        _press(VK_CTRL, ord("C"))
        text = ""
        for _ in range(12):                       # up to ~0.6 s for the app to answer
            time.sleep(0.05)
            text = pyperclip.paste()
            if text != sentinel:
                break
    finally:
        if previous is not None:
            try:
                pyperclip.copy(previous)
            except Exception:
                pass
    text = " ".join((text or "").split()) if text != sentinel else ""
    if not text:
        speak("Select some text first, then ask me again.")
        return
    if len(text) > 1500:
        text = text[:1500].rsplit(" ", 1)[0] + ". That's the first part."
    speak(text)
    log.info(f"Read selection aloud ({len(text)} chars).")


_HWND_TOPMOST, _HWND_NOTOPMOST = -1, -2
_SWP_KEEP = 0x0001 | 0x0002 | 0x0010            # NOSIZE | NOMOVE | NOACTIVATE


def handle_pin_window(on: bool) -> None:
    import win32gui
    hwnd = win32gui.GetForegroundWindow()
    if not hwnd or win32gui.GetClassName(hwnd) in ("Progman", "WorkerW", "Shell_TrayWnd"):
        speak("Click the window you want first.")
        return
    title = win32gui.GetWindowText(hwnd).rsplit(" - ", 1)[-1].strip() or "that window"
    try:   # pywin32, not ctypes: HWND_TOPMOST (-1) must be pointer-width on x64
        win32gui.SetWindowPos(hwnd, _HWND_TOPMOST if on else _HWND_NOTOPMOST, 0, 0, 0, 0, _SWP_KEEP)
    except Exception as e:
        log.warning(f"Pin window failed: {e}")
        speak("Windows wouldn't let me change that one.")   # e.g. an elevated app
        return
    speak(f"{title} stays on top." if on else f"{title} is back to normal.")
    log.info(f"Pin window {'on' if on else 'off'}: {title!r}")


def handle_press_key(name: str) -> None:
    vk = _NAMED_KEYS.get(name)
    if vk:
        _press(vk)
        log.info(f"Pressed {name}.")


# â”€â”€ Start with Windows â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
# A logon scheduled task (no admin needed) starts the moment you log in. The Run
# key and Startup folder are held back by Explorer's startup delay and queued
# behind every other startup app, so they're only cleaned up as legacy entries.
_RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"
_RUN_NAME = "JARVIS"
_TASK_NAME = "JARVIS"
_STARTUP_VBS = os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Windows",
                            "Start Menu", "Programs", "Startup", "jarvis_startup.vbs")


def _pythonw() -> str:
    return os.path.join(os.path.dirname(sys.executable), "pythonw.exe")


def _autostart_command() -> str:
    return f'"{_pythonw()}" "{os.path.join(BASE_DIR, "jarvis.py")}"'


def _task_xml() -> str:
    from xml.sax.saxutils import escape
    user = f"{os.environ.get('USERDOMAIN', '')}\\{os.environ.get('USERNAME', '')}"
    return f"""<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo><Description>Start JARVIS at logon</Description></RegistrationInfo>
  <Triggers><LogonTrigger><Enabled>true</Enabled><UserId>{escape(user)}</UserId></LogonTrigger></Triggers>
  <Principals><Principal id="Author"><UserId>{escape(user)}</UserId>
    <LogonType>InteractiveToken</LogonType><RunLevel>LeastPrivilege</RunLevel></Principal></Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <ExecutionTimeLimit>PT0S</ExecutionTimeLimit>
    <Priority>4</Priority>
    <Enabled>true</Enabled>
  </Settings>
  <Actions Context="Author"><Exec>
    <Command>{escape(_pythonw())}</Command>
    <Arguments>"{escape(os.path.join(BASE_DIR, "jarvis.py"))}"</Arguments>
    <WorkingDirectory>{escape(BASE_DIR)}</WorkingDirectory>
  </Exec></Actions>
</Task>"""


def _schtasks(*args: str) -> bool:
    r = subprocess.run(["schtasks", *args], capture_output=True, text=True,
                       creationflags=_NO_WINDOW)
    return r.returncode == 0


def _task_exists() -> bool:
    return _schtasks("/Query", "/TN", _TASK_NAME)


def _run_key_set() -> bool:
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _RUN_KEY) as k:
            return bool(winreg.QueryValueEx(k, _RUN_NAME)[0])
    except OSError:
        return False


def _remove_legacy_autostart() -> None:
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _RUN_KEY, 0, winreg.KEY_SET_VALUE) as k:
            winreg.DeleteValue(k, _RUN_NAME)
    except OSError:
        pass
    try:
        os.remove(_STARTUP_VBS)
    except OSError:
        pass


def autostart_enabled() -> bool:
    return _task_exists() or _run_key_set() or os.path.exists(_STARTUP_VBS)


def enable_fast_autostart() -> bool:
    """Register the logon task, then drop the slower Run-key / Startup-folder entries."""
    xml_path = os.path.join(tempfile.gettempdir(), "jarvis_task.xml")
    with open(xml_path, "w", encoding="utf-16") as f:
        f.write(_task_xml())
    try:
        ok = _schtasks("/Create", "/TN", _TASK_NAME, "/XML", xml_path, "/F")
    finally:
        try:
            os.remove(xml_path)
        except OSError:
            pass
    if ok:
        _remove_legacy_autostart()
    return ok


def handle_autostart(action: str) -> None:
    on = autostart_enabled()
    if action == "status":
        speak("Yes, I start with Windows." if on else "No, I don't start with Windows yet.")
        return
    if action == "on":
        if enable_fast_autostart():
            speak("Done. I'll start the moment you log in." if not on else
                  "I already start with Windows.")
            log.info("Autostart on (logon task).")
        else:
            log.error("Autostart: could not create the logon task.")
            speak("Windows wouldn't let me change that.")
        return
    if _task_exists():
        _schtasks("/Delete", "/TN", _TASK_NAME, "/F")
    _remove_legacy_autostart()
    speak("Okay, I won't start with Windows." if on else
          "I wasn't set to start with Windows.")
    log.info("Autostart off.")


def handle_open_clips() -> None:
    folder = captures_dir()
    if not os.path.isdir(folder):
        speak("You don't have any clips yet.")
        return
    speak("Opening your clips.")
    os.startfile(folder)


def _output_devices() -> list:
    """[(id, friendly name)] of active playback devices."""
    import comtypes
    from pycaw.pycaw import AudioUtilities
    comtypes.CoInitialize()
    out = []
    for d in AudioUtilities.GetAllDevices():
        try:
            if d.id.startswith("{0.0.0.") and str(d.state).endswith("Active") and d.FriendlyName:
                out.append((d.id, d.FriendlyName))
        except Exception:
            continue
    return out


def _default_output_id() -> str | None:
    import comtypes
    from comtypes import CLSCTX_ALL, CoCreateInstance, GUID
    from pycaw.pycaw import IMMDeviceEnumerator
    comtypes.CoInitialize()
    enum = CoCreateInstance(GUID("{BCDE0395-E52F-467C-8E3D-C4579291692E}"), IMMDeviceEnumerator, CLSCTX_ALL)
    return enum.GetDefaultAudioEndpoint(0, 1).GetId()       # eRender, eMultimedia


def _device_label(name: str) -> str:
    """'Headphones (SteelSeries Arctis Pro Game)' → 'Arctis Pro Game headphones'."""
    m = re.match(r"(.+?)\s*\((.+)\)$", name)
    if not m:
        return name
    kind, dev = m.group(1).strip(), m.group(2).strip()
    dev = re.sub(r"^(?:SteelSeries|Realtek\(R\)|AMD|NVIDIA|Sony)\s+", "", dev)
    dev = re.sub(r"\s*(?:High Definition Audio Device|Audio)$", "", dev).strip()
    kind_l = kind.lower()
    mon = re.match(r"^\d+\s*-\s*(.+)", kind)            # "2 - MSI MAG275CQF" (a monitor's speakers)
    if mon:
        return f"{mon.group(1).strip()} monitor"
    return f"{dev} {kind_l}" if dev else kind_l


def match_output_device(spoken: str, devices: list) -> tuple | None:
    """Best (id, name) for "headphones", "speakers", "arctis", "the monitor"…"""
    from config import AUDIO_DEVICE_ALIASES
    s = re.sub(r"^(?:the|my)\s+", "", spoken.lower().strip())
    s = re.sub(r"\s+(?:speakers?|audio|output)$", "", s) if s not in ("speaker", "speakers") else s
    want = AUDIO_DEVICE_ALIASES.get(s, s)
    words = [w for w in re.split(r"\W+", want.lower()) if w]
    if not words:
        return None
    def score(dev):
        n = dev[1].lower()
        hits = sum(1 for w in words if re.search(rf"\b{re.escape(w.rstrip('s'))}", n))
        return (hits, "game" in n, -len(n))      # Arctis "Game" over "Chat"; shorter names win ties
    best = max(devices, key=score, default=None)
    return best if best and score(best)[0] else None


def handle_audio_switch(device: str | None = None) -> None:
    if not device:
        speak("Switching audio.")
        user32 = ctypes.windll.user32
        user32.keybd_event(VK_ALT, 0, KEYEVENTF_KEYDOWN, 0)
        user32.keybd_event(VK_F11, 0, KEYEVENTF_KEYDOWN, 0)
        user32.keybd_event(VK_F11, 0, KEYEVENTF_KEYUP,   0)
        user32.keybd_event(VK_ALT, 0, KEYEVENTF_KEYUP,   0)
        log.info("Audio switch triggered via Alt+F11 (SoundSwitch hotkey).")
        return
    try:
        devices = _output_devices()
        hit = match_output_device(device, devices)
        if not hit:
            names = ", ".join(_device_label(n) for _, n in devices[:5])
            speak(f"I don't have an audio device called {device}. You have: {names}.")
            return
        from pycaw.pycaw import AudioUtilities
        from pycaw.constants import ERole
        if hit[0] == _default_output_id():
            speak(f"You're already on the {_device_label(hit[1])}.")
            return
        AudioUtilities.SetDefaultDevice(hit[0], [ERole.eConsole, ERole.eMultimedia])
        speak(f"Switched to the {_device_label(hit[1])}.")
        log.info(f"Audio output → {hit[1]}")
    except Exception as e:
        log.error(f"Audio switch to {device!r} failed: {type(e).__name__}: {e}")
        speak("I couldn't switch the audio device.")


def handle_audio_which() -> None:
    try:
        cur = _default_output_id()
        name = next((n for i, n in _output_devices() if i == cur), None)
    except Exception as e:
        log.warning(f"Audio device lookup failed: {e}")
        name = None
    speak(f"Sound is going to the {_device_label(name)}." if name else "I couldn't tell which device is playing.")


# â”€â”€ Uptime / running apps / last screenshot â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
def handle_uptime() -> None:
    secs = ctypes.windll.kernel32.GetTickCount64() // 1000
    days, rem = divmod(int(secs), 86400)
    hrs, rem = divmod(rem, 3600)
    mins = rem // 60
    parts = [f"{v} {u}{'s' * (v != 1)}" for v, u in ((days, "day"), (hrs, "hour"), (mins, "minute")) if v]
    msg = f"Your PC has been on for {' '.join(parts[:2]) or 'less than a minute'}."
    if days >= 7:
        msg += " A restart now and then keeps Windows happy."
    speak(msg)
    log.info(f"Uptime: {secs}s")


def _running_processes() -> set:
    import psutil
    names = set()
    for p in psutil.process_iter(["name"]):
        try:
            names.add((p.info["name"] or "").lower())
        except Exception:
            pass
    return names


def handle_is_running(app: str) -> None:
    from config import APP_MAP
    try:
        running = _running_processes()
    except Exception:
        speak("I can't check running apps right now.")
        return
    app = app.strip().lower()
    exe = None
    path = APP_MAP.get(app)
    if path and str(path).lower().endswith(".exe"):
        exe = os.path.basename(str(path)).lower()
    wanted = {exe} if exe else set()
    wanted |= {f"{app.replace(' ', '')}.exe", f"{app}.exe"}
    hit = bool(wanted & running) or any(app.replace(" ", "") in n.replace(" ", "") for n in running if n)
    speak(f"Yes, {app} is running." if hit else f"No, {app} isn't running.")
    log.info(f"Is running {app}: {hit}")


def _screenshot_dirs() -> list:
    dirs = [os.path.expanduser("~/Desktop")]
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders") as k:
            pics = winreg.QueryValueEx(k, "My Pictures")[0]
        dirs.append(os.path.join(pics, "Screenshots"))
    except OSError:
        dirs.append(os.path.expanduser("~/Pictures/Screenshots"))
    try:
        dirs.append(captures_dir())
    except Exception:
        pass
    return dirs


def latest_screenshot() -> str | None:
    best, best_t = None, 0.0
    for d in _screenshot_dirs():
        try:
            for e in os.scandir(d):
                if e.is_file() and e.name.lower().endswith((".png", ".jpg", ".jpeg")):
                    t = e.stat().st_mtime
                    if t > best_t:
                        best, best_t = e.path, t
        except OSError:
            continue
    return best


def handle_open_screenshot(kind: str = "file") -> None:
    path = latest_screenshot()
    if not path:
        speak("I couldn't find any screenshots.")
        return
    if kind == "folder":
        subprocess.Popen(["explorer", "/select,", path])
        speak("Here's the folder, with your latest screenshot selected.")
        return
    os.startfile(path)
    age = time.time() - os.path.getmtime(path)
    when = ("just now" if age < 120 else f"{int(age // 60)} minutes ago" if age < 3600 else
            f"{int(age // 3600)} hours ago" if age < 86400 else
            datetime.datetime.fromtimestamp(os.path.getmtime(path)).strftime("on %B %d").replace(" 0", " "))
    speak(f"Here's your latest screenshot, from {when}.")
    log.info(f"Opened screenshot: {path}")
