"""App launching, sequences, site navigation, folder opening, web search."""
import os
import ctypes
import logging
import threading
import time
import webbrowser
import urllib.parse
import subprocess

from config import (
    APP_MAP, APP_EXTRA_CANDIDATES, APP_NAMES, SEQUENCES, FOLDER_MAP,
    KEYEVENTF_KEYDOWN, KEYEVENTF_KEYUP,
    VK_CTRL, VK_W, VK_TAB, VK_L, VK_A, VK_C,
)
from tts import speak, _q, _QUIPS_LAUNCH, _QUIPS_DONE, _QUIPS_SEARCH
from logging_config import _NO_WINDOW

log = logging.getLogger("JARVIS")


def open_in_brave(url: str, new_tab: bool = True) -> None:
    brave = APP_MAP.get("brave")
    try:
        if brave and os.path.exists(brave):
            args = [brave]
            if new_tab:
                args.append("--new-tab")
            args.append(url)
            subprocess.Popen(args)
        else:
            webbrowser.open(url)
    except Exception as e:
        log.error(f"Brave error: {e}")
        webbrowser.open(url)


def _launch_sequence_item(item, is_new_tab: bool) -> None:
    if isinstance(item, list):
        app_name = next((k for k, v in APP_EXTRA_CANDIDATES.items() if v == item), None)
        if app_name and app_name in APP_MAP:
            try:
                os.startfile(APP_MAP[app_name])
            except Exception as e:
                log.error(f"Failed to launch {app_name}: {e}")
        else:
            log.warning(f"Could not resolve app for sequence item: {item}")
    elif isinstance(item, str):
        if item.startswith("http") or "www." in item:
            open_in_brave(item, new_tab=is_new_tab)
        elif item in APP_MAP:
            try:
                os.startfile(APP_MAP[item])
            except Exception as e:
                log.error(f"Failed to launch app {item}: {e}")
        else:
            open_in_brave(item, new_tab=is_new_tab)


def run_sequence(name: str) -> None:
    def _runner():
        for i, item in enumerate(SEQUENCES.get(name, [])):
            if i:
                time.sleep(0.8)
            _launch_sequence_item(item, i > 0)
    threading.Thread(target=_runner, daemon=True).start()


# ── Handlers ──────────────────────────────────────────────────────────────────
def handle_open_app(name: str, path: str | None) -> None:
    if not path:
        speak(f"{name} not found.")
        return
    speak(_q(_QUIPS_LAUNCH))
    try:
        os.startfile(path)
        log.info(f"Opened {name}.")
    except Exception:
        speak(f"Couldn't launch {name}.")


def handle_close_app(app_name: str) -> None:
    exe_map = {
        "spotify": "Spotify.exe", "brave": "brave.exe", "chrome": "chrome.exe",
        "edge": "msedge.exe", "discord": "Discord.exe", "steam": "steam.exe",
        "vlc": "vlc.exe", "vs code": "Code.exe",
        "notepad": "notepad.exe", "calculator": "Calculator.exe",
        "league of legends": "LeagueClient.exe",
        "git bash": "git-bash.exe", "terminal": "WindowsTerminal.exe",
        "7-zip": "7zFM.exe", "qbittorrent": "qbittorrent.exe",
        "task manager": "Taskmgr.exe", "paint": "mspaint.exe",
        "word": "WINWORD.EXE", "excel": "EXCEL.EXE", "powerpoint": "POWERPNT.EXE",
        "iracing": "iRacingUI.exe", "assetto corsa": "AssettoCorsa.exe",
        "rocket league": "RocketLeague.exe", "wallpaper engine": "wallpaper64.exe",
        "garage 61": "garage61-agent.exe", "crew chief": "CrewChiefV4.exe",
        "moza": "MOZA Pit House.exe", "riot client": "RiotClientServices.exe",
        "proton vpn": "ProtonVPN.Client.exe", "steelseries": "SteelSeriesGG.exe",
        "vmware": "vmware.exe", "packet tracer": "PacketTracer.exe",
        "xampp": "xampp-control.exe", "revo uninstaller": "RevoUnin.exe",
        "outlook": "olk.exe", "whatsapp": "WhatsApp.Root.exe",
    }
    exe = exe_map.get(app_name, app_name.replace(" ", "") + ".exe")
    speak(f"Closing {app_name}.")
    try:
        subprocess.run(["taskkill", "/im", exe],
                       capture_output=True, creationflags=_NO_WINDOW)
        time.sleep(1)
        still = subprocess.run(
            ["tasklist", "/fi", f"imagename eq {exe}"],
            capture_output=True, text=True, creationflags=_NO_WINDOW,
        )
        if exe.lower() in still.stdout.lower():
            result = subprocess.run(
                ["taskkill", "/f", "/im", exe],
                capture_output=True, creationflags=_NO_WINDOW,
            )
            if result.returncode != 0:
                speak(f"{app_name} isn't running.")
                log.warning(f"taskkill /f failed for {exe}: {result.stderr.strip()}")
                return
        log.info(f"Closed {app_name} ({exe}).")
    except Exception as e:
        speak(f"Couldn't close {app_name}.")
        log.error(f"close_app error for {exe}: {e}")


def handle_sequence(name: str) -> None:
    urls = SEQUENCES[name]
    speak(f"Activating {name}.")
    log.info(f"{name}. {len(urls)} items.")
    run_sequence(name)


def handle_multi_sequence(seqs: list) -> None:
    label = " and ".join(seqs)
    speak(f"{label}.")
    log.info(f"Running sequences: {', '.join(seqs)}.")
    all_items = []
    for name in seqs:
        all_items.extend(SEQUENCES.get(name, []))

    def _runner(items=all_items):
        for i, item in enumerate(items):
            if i:
                time.sleep(0.8)
            _launch_sequence_item(item, i > 0)
    threading.Thread(target=_runner, daemon=True).start()


def handle_open_site(name: str, url: str) -> None:
    speak(f"Navigating to {name}.")
    open_in_brave(url)
    log.info(f"Opened {name}.")


_SEARCH_URLS = {
    None:        "https://www.google.com/search?q={}",
    "youtube":   "https://www.youtube.com/results?search_query={}",
    "github":    "https://github.com/search?q={}",
    "reddit":    "https://www.reddit.com/search/?q={}",
    "amazon":    "https://www.amazon.ca/s?k={}",
    "wikipedia": "https://en.wikipedia.org/w/index.php?search={}",
    "spotify":   "https://open.spotify.com/search/{}",
    "maps":      "https://www.google.com/maps/search/{}",
    "images":    "https://www.google.com/search?tbm=isch&q={}",
    "twitch":    "https://www.twitch.tv/search?term={}",
    "steam":     "https://store.steampowered.com/search/?term={}",
}


def handle_web_search(query: str, site: str | None = None) -> None:
    speak(_q(_QUIPS_SEARCH))
    template = _SEARCH_URLS.get(site, _SEARCH_URLS[None])
    open_in_brave(template.format(urllib.parse.quote_plus(query)))
    log.info(f"Searching {site or 'google'} for {query}.")


def handle_open_folder(folder_name: str) -> None:
    path = FOLDER_MAP.get(folder_name)
    if path and os.path.exists(path):
        speak(_q(_QUIPS_LAUNCH))
        os.startfile(path)
        log.info(f"Opened folder: {path}")
    else:
        speak(f"{folder_name} not found.")


def handle_open_terminal(app_name: str, folder_name: str) -> None:
    path = FOLDER_MAP.get(folder_name)
    if not path or not os.path.exists(path):
        speak(f"{folder_name} not found.")
        return
    exe = APP_MAP.get(app_name)
    if not exe:
        speak(f"{app_name} not found.")
        return
    speak(_q(_QUIPS_LAUNCH))
    try:
        if app_name == "terminal":
            subprocess.Popen([exe, "-d", path])
        elif app_name == "git bash":
            subprocess.Popen([exe, f"--cd={path}"])
        else:
            subprocess.Popen([exe], cwd=path)
        log.info(f"Opened {app_name} in {path}.")
    except Exception as e:
        log.error(f"Failed to open {app_name} in {path}: {e}")
        speak(f"Couldn't open {app_name}.")


# ── Browser tab helpers ───────────────────────────────────────────────────────

def _get_fg_title() -> str:
    u = ctypes.windll.user32
    hwnd = u.GetForegroundWindow()
    buf = ctypes.create_unicode_buffer(512)
    u.GetWindowTextW(hwnd, buf, 512)
    return buf.value


def _combo(mod: int, key: int) -> None:
    u = ctypes.windll.user32
    u.keybd_event(mod, 0, KEYEVENTF_KEYDOWN, 0)
    u.keybd_event(key, 0, KEYEVENTF_KEYDOWN, 0)
    u.keybd_event(key, 0, KEYEVENTF_KEYUP,   0)
    u.keybd_event(mod, 0, KEYEVENTF_KEYUP,   0)


# ── Tab handlers ──────────────────────────────────────────────────────────────

def handle_tab_close_current() -> None:
    speak("Closing this tab.")
    _combo(VK_CTRL, VK_W)
    log.info("Closed current browser tab.")


def handle_tab_close_others() -> None:
    original = _get_fg_title()
    if not original:
        speak("No active browser window found.")
        return
    speak("Closing other tabs.")
    # Up to 3 passes handles tabs on both sides of the active tab regardless
    # of which direction Chrome focuses after a close operation.
    for _pass in range(3):
        found_others = False
        for _ in range(25):
            _combo(VK_CTRL, VK_TAB)
            time.sleep(0.15)
            current = _get_fg_title()
            if current == original:
                break
            found_others = True
            _combo(VK_CTRL, VK_W)
            time.sleep(0.2)
        if not found_others:
            break
    log.info("Closed other browser tabs.")


def handle_tab_close_named(name: str) -> None:
    original = _get_fg_title()
    for _ in range(25):
        _combo(VK_CTRL, VK_TAB)
        time.sleep(0.15)
        current = _get_fg_title()
        if current == original:
            speak(f"No {name} tab found.")
            return
        if name.lower() in current.lower():
            _combo(VK_CTRL, VK_W)
            speak(_q(_QUIPS_DONE))
            log.info(f"Closed tab matching '{name}'.")
            return
    speak(f"No {name} tab found.")


def handle_tab_pop() -> None:
    speak(_q(_QUIPS_DONE))
    time.sleep(0.3)
    _combo(VK_CTRL, VK_L)   # focus address bar — shows full URL selected
    time.sleep(0.15)
    _combo(VK_CTRL, VK_A)   # select all (belt-and-braces)
    time.sleep(0.05)
    _combo(VK_CTRL, VK_C)   # copy URL
    time.sleep(0.2)
    url = ""
    try:
        import tkinter as tk
        root = tk.Tk()
        root.withdraw()
        url = root.clipboard_get()
        root.destroy()
    except Exception:
        pass
    if not url or not url.startswith("http"):
        speak("Couldn't read the tab URL.")
        return
    _combo(VK_CTRL, VK_W)   # close original tab
    time.sleep(0.15)
    brave = APP_MAP.get("brave")
    if brave and os.path.exists(brave):
        subprocess.Popen([brave, "--new-window", url])
    else:
        webbrowser.open_new(url)
    log.info(f"Popped tab to new window: {url}")


# ── Steam games ───────────────────────────────────────────────────────────────
def handle_steam_game(name: str, appid: str) -> None:
    """Launch an installed Steam game through Steam (starts Steam if needed)."""
    speak(f"Launching {name}.")
    try:
        os.startfile(f"steam://rungameid/{appid}")
        log.info(f"Steam launch: {name} ({appid})")
    except OSError as e:
        log.error(f"Steam launch failed for {name}: {e}")
        speak("Steam didn't respond.")


# ── Latest download ───────────────────────────────────────────────────────────
_PARTIAL = (".crdownload", ".part", ".tmp", ".partial", ".download")


def _downloads_dir() -> str:
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders") as k:
            return winreg.QueryValueEx(k, "{374DE290-123F-4565-9164-39C4925E467B}")[0]
    except OSError:
        return FOLDER_MAP.get("downloads", os.path.expanduser("~/Downloads"))


def latest_download() -> str | None:
    d = _downloads_dir()
    try:
        entries = [os.path.join(d, n) for n in os.listdir(d)
                   if not n.lower().endswith(_PARTIAL) and n.lower() != "desktop.ini"]
    except OSError:
        return None
    entries = [e for e in entries if os.path.isfile(e) or os.path.isdir(e)]
    return max(entries, key=os.path.getmtime) if entries else None


def handle_latest_download(action: str = "open") -> None:
    path = latest_download()
    if not path:
        speak("Your downloads folder is empty.")
        return
    name = os.path.basename(path)
    spoken = os.path.splitext(name)[0].replace("_", " ").replace("-", " ")
    if action == "say":
        speak(f"Your latest download is {spoken}.")
        return
    if name.lower().endswith((".exe", ".msi", ".bat", ".cmd", ".ps1", ".vbs", ".scr")):
        # Never auto-run an installer/script — show it instead.
        speak(f"That's a program, {spoken}. I'll show it rather than run it.")
        subprocess.Popen(["explorer", "/select,", path])
        return
    speak(f"Opening {spoken}.")
    os.startfile(path)
    log.info(f"Opened latest download: {name}")
