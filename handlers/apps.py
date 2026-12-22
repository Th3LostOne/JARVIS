"""App launching, sequences, site navigation, folder opening, web search."""
import os
import re
import ctypes
import logging
import threading
import time
import webbrowser
import urllib.parse
import subprocess

import modes
from config import (
    APP_MAP, APP_EXTRA_CANDIDATES, APP_NAMES, SITE_MAP, FOLDER_MAP, wait_for_apps,
    KEYEVENTF_KEYDOWN, KEYEVENTF_KEYUP,
    VK_CTRL, VK_W, VK_TAB, VK_L, VK_A, VK_C,
)
from tts import speak, _q, _QUIPS_LAUNCH, _QUIPS_DONE, _QUIPS_SEARCH
from logging_config import _NO_WINDOW
from wording import join_and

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
    wait_for_apps()                   # right after logon the app list may still be loading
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
        elif item in APP_NAMES:
            log.warning(f"Mode item {item!r} isn't installed (not in APP_MAP) — skipped.")
        else:
            open_in_brave(item, new_tab=is_new_tab)


def run_sequence(name: str) -> None:
    def _runner():
        for i, item in enumerate(modes.all_modes().get(name, [])):
            if i:
                time.sleep(0.8)
            _launch_sequence_item(item, i > 0)
    threading.Thread(target=_runner, daemon=True, name="sequence").start()


def _item_app(item) -> str | None:
    """App name for a mode item (a candidate-path list or an app name); None for sites."""
    if isinstance(item, list):
        return next((k for k, v in APP_EXTRA_CANDIDATES.items() if v == item), None)
    if isinstance(item, str) and item in APP_NAMES:
        return item
    return None


def _item_label(item) -> str:
    app = _item_app(item)
    if app:
        return app
    url = str(item)
    site = next((n for n, u in SITE_MAP.items() if u.rstrip("/") == url.rstrip("/")), None)
    return site or urllib.parse.urlparse(url).netloc.removeprefix("www.") or url


def _claude_exe() -> str | None:
    import shutil
    found = shutil.which("claude")
    if found:
        return found
    for p in (os.path.expanduser(r"~\.local\bin\claude.exe"),
              os.path.join(os.environ.get("APPDATA", ""), "npm", "claude.cmd")):
        if os.path.isfile(p):
            return p
    return None


def handle_claude_code() -> None:
    """"open claude code": PowerShell in the JARVIS folder with `claude` typed and run —
    the same as `PS ...\\Jarvis> claude`, so quitting Claude leaves you at that prompt.
    Windows Terminal if it's installed, else a plain PowerShell window."""
    import shutil
    from config import BASE_DIR
    claude = _claude_exe()
    if not claude:
        speak("I can't find Claude Code on this PC. Install it, then ask again.")
        return
    # On PATH → plain `claude` (what you'd type); else the full path via the call operator
    run = "claude" if shutil.which("claude") else f"& '{claude}'"
    shell = shutil.which("pwsh") or shutil.which("powershell") or "powershell.exe"
    ps = [shell, "-NoLogo", "-NoExit", "-Command", run]
    wt = shutil.which("wt") or os.path.join(os.environ.get("LOCALAPPDATA", ""),
                                            "Microsoft", "WindowsApps", "wt.exe")
    try:
        if os.path.isfile(wt):
            subprocess.Popen([wt, "-d", BASE_DIR] + ps, cwd=BASE_DIR)
        else:
            subprocess.Popen(ps, cwd=BASE_DIR, creationflags=subprocess.CREATE_NEW_CONSOLE)
    except OSError as e:
        log.error(f"Claude Code launch failed: {e}")
        speak("I couldn't open Claude Code.")
        return
    log.info(f"Claude Code opened in {BASE_DIR}")
    speak("Opening Claude Code in the JARVIS folder.")


# ── Handlers ──────────────────────────────────────────────────────────────────
def handle_open_app(name: str, path: str | None) -> None:
    if not path and wait_for_apps():
        path = APP_MAP.get(name)      # asked before the app scan had finished
    if not path:
        speak(f"{name} not found.")
        return
    speak(_q(_QUIPS_LAUNCH))
    try:
        os.startfile(path)
        log.info(f"Opened {name}.")
    except Exception:
        speak(f"Couldn't launch {name}.")


_EXE_MAP = {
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


def _exe_for(app_name: str) -> str:
    return _EXE_MAP.get(app_name, app_name.replace(" ", "") + ".exe")


def _is_running(exe: str) -> bool:
    import psutil
    exe = exe.lower()
    return any((p.info.get("name") or "").lower() == exe for p in psutil.process_iter(["name"]))


# Processes that are part of Windows itself — never taskkill these. explorer.exe is the
# taskbar/desktop too, so "close file explorer" closes its folder windows instead.
_SHELL_EXES = {"explorer.exe", "dwm.exe", "csrss.exe", "winlogon.exe", "svchost.exe",
               "sihost.exe", "ctfmon.exe", "searchhost.exe", "startmenuexperiencehost.exe"}


def _close_explorer_windows() -> int:
    """WM_CLOSE every File Explorer folder window; returns how many."""
    import win32con
    import win32gui
    found = []
    win32gui.EnumWindows(lambda h, _: found.append(h) if win32gui.GetClassName(h) == "CabinetWClass"
                         and win32gui.IsWindowVisible(h) else None, None)
    for h in found:
        win32gui.PostMessage(h, win32con.WM_CLOSE, 0, 0)
    return len(found)


def _close_quietly(app_name: str) -> bool:
    """Close an app without speaking. True if it was running and is now closed."""
    exe = _exe_for(app_name)
    if exe.lower() in _SHELL_EXES:
        return exe.lower() == "explorer.exe" and _close_explorer_windows() > 0
    if not _is_running(exe):
        return False
    subprocess.run(["taskkill", "/im", exe], capture_output=True, creationflags=_NO_WINDOW)
    time.sleep(1)
    if _is_running(exe):
        subprocess.run(["taskkill", "/f", "/im", exe], capture_output=True, creationflags=_NO_WINDOW)
    log.info(f"Closed {app_name} ({exe}).")
    return True


def handle_restart_app(app_name: str) -> None:
    """"restart discord": close it (gracefully, then forced), wait for it to go, open it again."""
    exe = _exe_for(app_name)
    path = APP_MAP.get(app_name)
    if exe.lower() in _SHELL_EXES or not path:
        speak(f"I can't restart {app_name}.")
        return
    speak(f"Restarting {app_name}.")
    try:
        subprocess.run(["taskkill", "/im", exe], capture_output=True, creationflags=_NO_WINDOW)
        for i in range(10):
            time.sleep(0.5)
            out = subprocess.run(["tasklist", "/fi", f"imagename eq {exe}"], capture_output=True,
                                 text=True, creationflags=_NO_WINDOW).stdout.lower()
            if exe.lower() not in out:
                break
            if i == 5:
                subprocess.run(["taskkill", "/f", "/im", exe], capture_output=True, creationflags=_NO_WINDOW)
        os.startfile(path)
        log.info(f"Restarted {app_name}.")
    except Exception as e:
        log.error(f"restart_app error for {exe}: {e}")
        speak(f"Couldn't restart {app_name}.")


def handle_close_app(app_name: str) -> None:
    exe = _exe_for(app_name)
    if exe.lower() in _SHELL_EXES:
        if exe.lower() == "explorer.exe" and _close_explorer_windows():
            speak("Closed your File Explorer windows.")
        else:
            speak("That's part of Windows, so I'll leave it running." if exe.lower() != "explorer.exe"
                  else "No File Explorer windows are open.")
        return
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
    items = modes.all_modes().get(name, [])
    speak(f"Activating {name}.")
    log.info(f"{name}. {len(items)} items.")
    run_sequence(name)


def handle_multi_sequence(seqs: list) -> None:
    label = " and ".join(seqs)
    speak(f"{label}.")
    log.info(f"Running sequences: {', '.join(seqs)}.")
    all_modes = modes.all_modes()
    all_items = []
    for name in seqs:
        all_items.extend(i for i in all_modes.get(name, []) if i not in all_items)

    def _runner(items=all_items):
        for i, item in enumerate(items):
            if i:
                time.sleep(0.8)
            _launch_sequence_item(item, i > 0)
    threading.Thread(target=_runner, daemon=True, name="sequence").start()


def handle_close_sequence(name: str) -> None:
    """"close gaming mode" / "I'm done gaming" — close the mode's apps (sites stay open)."""
    apps = [a for a in (_item_app(i) for i in modes.all_modes().get(name, [])) if a]
    if not apps:
        speak(f"{name.capitalize()} only opens websites, so there's nothing to close.")
        return
    closed = [a for a in apps if _close_quietly(a)]
    if closed:
        speak(f"Closed {join_and(closed)}.")
    else:
        speak(f"Nothing from {name} is running.")
    log.info(f"Closed {name}: {closed or 'nothing running'}.")


_ITEM_SPLIT = re.compile(r"\s*,\s*|\s+(?:and|plus|also|then|&)\s+")
_APP_ALIASES = {"vscode": "vs code", "visual studio code": "vs code", "code": "vs code",
                "pit house": "moza", "moza pit house": "moza", "garage sixty one": "garage 61",
                "garage61": "garage 61", "crewchief": "crew chief", "league": "league of legends",
                "file explorer": "explorer", "windows terminal": "terminal", "music": "spotify"}


def resolve_mode_items(text: str) -> tuple:
    """"iracing, crew chief and youtube" → (["iracing", "crew chief", url], [unknown words])."""
    found, unknown = [], []
    for raw in _ITEM_SPLIT.split(text.lower().strip()):
        w = re.sub(r"^(?:the|my|a)\s+", "", raw.strip(" .")).strip()
        w = re.sub(r"\s+(?:app|website|site)$", "", w)
        if not w:
            continue
        w = _APP_ALIASES.get(w, w)
        if w in APP_NAMES:
            item = w
        elif w in SITE_MAP:
            item = SITE_MAP[w]
        elif re.fullmatch(r"[a-z0-9-]+(?:\.[a-z0-9-]+)+(?:/\S*)?", w):
            item = w if w.startswith("http") else f"https://{w}"
        else:
            unknown.append(w)
            continue
        if item not in found:
            found.append(item)
    return found, unknown


def handle_mode_edit(action: str, name: str | None = None, items_text: str | None = None) -> None:
    """Make, change, extend, trim, delete and list modes by voice."""
    if action == "list":
        all_m = modes.all_modes()
        custom = modes.custom_modes()
        names = [n.removesuffix(" mode") for n in all_m]
        msg = f"You have {len(names)} modes: {join_and(names)}."
        if custom:
            msg += f" {join_and([n.removesuffix(' mode') for n in custom])} {'are' if len(custom) > 1 else 'is'} yours."
        speak(msg)
        return
    key = modes.mode_key(name or "")
    base = key.removesuffix(" mode")
    if not base or base in modes.RESERVED:
        speak(f"{base.capitalize() or 'That'} mode already means something else. Pick another name.")
        return
    current = modes.all_modes().get(key)

    if action == "describe":
        if current is None:
            speak(f"There's no {key}.")
        else:
            speak(f"{key.capitalize()} opens {join_and([_item_label(i) for i in current])}.")
        return

    if action == "delete":
        if modes.delete_mode(key):
            back = " The built-in version is back." if modes.is_builtin(key) else ""
            speak(f"Deleted {key}.{back}")
        elif modes.is_builtin(key):
            speak(f"{key.capitalize()} is built in, so I can't delete it. You can change what it opens.")
        else:
            speak(f"There's no {key}.")
        return

    items, unknown = resolve_mode_items(items_text or "")
    skipped = f" I didn't recognise {join_and(unknown)}." if unknown else ""
    if action in ("add", "remove") and current is None:
        speak(f"There's no {key} yet. Say make a {base} mode with, and the apps.")
        return
    if not items:
        speak(f"I didn't recognise any apps or sites in that.{skipped}")
        return

    if action == "create":
        new = items
        verb = "Changed" if current is not None else "Made"
    elif action == "add":
        new = list(current) + [i for i in items if i not in current]
        verb = "Updated"
    else:                                   # remove
        labels = {_item_label(i) for i in items}
        new = [i for i in current if i not in items and _item_label(i) not in labels]
        if len(new) == len(current):
            speak(f"{key.capitalize()} doesn't open {join_and([_item_label(i) for i in items])}.")
            return
        verb = "Updated"
    if not new:
        speak(f"That would leave {key} empty. Say delete {key} instead.")
        return
    # Save as app names / URLs, so built-in candidate-path lists become portable names.
    modes.save_mode(key, [_item_app(i) or i for i in new])
    speak(f"{verb} {key}: {join_and([_item_label(i) for i in new])}.{skipped}")
    log.info(f"Mode {action}: {key} → {new}")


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
    if not folder_name:
        speak("Which folder? Say open downloads, open documents, or open the Jarvis folder.")
        return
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
