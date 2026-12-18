"""Morse code translator — a small pop-out window in the Command Center's style.

Opened by "open the morse code translator" or "translate hello to morse". Type text
and the morse appears as you type; paste morse (dots/dashes) and you get the text.
Play beeps it out (winsound, no files), Copy puts the result on the clipboard.

Standalone like timer_app.py / hud_app.py: JARVIS writes a request to
%LOCALAPPDATA%\\JARVIS\\.morse_request.json ({"id", "text", "play"}); the open window
picks it up (one instance — a second launch just hands its request over).
"""
import ctypes
import json
import os
import sys
import threading
import time
import tkinter as tk
import tkinter.font as tkfont

_DIR = os.path.dirname(os.path.abspath(__file__))
if _DIR not in sys.path:
    sys.path.insert(0, _DIR)
import morse_code as mc  # noqa: E402
from paths import data  # noqa: E402

PID_FILE = data(".morse_pid")
REQUEST_FILE = data(".morse_request.json")
TITLE = "JARVIS — Morse Code"
POLL_MS = 250
TONE_HZ = 650
WPM = 18

BG, PANEL, LINE, LINE_HI = "#02070e", "#03101b", "#0d3a52", "#13607f"
CYAN, CYAN_HI, CYAN_DIM = "#00d8ff", "#8ff3ff", "#0a5a78"
AMBER, TEXT, TEXT_DIM, HOVER = "#ffb02e", "#cfefff", "#5c8aa3", "#06263a"


def _pid_alive(pid: int) -> bool:
    k = ctypes.windll.kernel32
    h = k.OpenProcess(0x1000, False, pid)            # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return False
    code = ctypes.c_ulong()
    ok = k.GetExitCodeProcess(h, ctypes.byref(code))
    k.CloseHandle(h)
    return bool(ok) and code.value == 259            # STILL_ACTIVE


def running() -> bool:
    try:
        with open(PID_FILE, encoding="utf-8") as f:
            pid = int(f.read().strip())
        return pid != os.getpid() and _pid_alive(pid)
    except (OSError, ValueError):
        return False


def write_request(text: str = "", play: bool = False) -> None:
    tmp = f"{REQUEST_FILE}.{os.getpid()}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"id": time.time(), "text": text, "play": play}, f)
    os.replace(tmp, REQUEST_FILE)


class MorseWindow:
    def __init__(self, root: tk.Tk):
        self.root = root
        self._req_mtime = None
        self._play_stop = threading.Event()
        self._playing = False
        root.title(TITLE)
        root.configure(bg=BG)
        root.minsize(520, 380)
        icon = os.path.join(_DIR, "assets", "jarvis.ico")
        if os.path.exists(icon):
            try:
                root.iconbitmap(icon)
            except tk.TclError:
                pass
        fams = set(tkfont.families(root))
        hud = "Bahnschrift" if "Bahnschrift" in fams else "Segoe UI"
        mono = next((f for f in ("Cascadia Mono", "Consolas") if f in fams), "Courier New")
        self.f_title = tkfont.Font(family=hud, size=15, weight="bold")
        self.f_label = tkfont.Font(family=hud, size=9, weight="bold")
        self.f_text = tkfont.Font(family=hud, size=13)
        self.f_morse = tkfont.Font(family=mono, size=15, weight="bold")
        self.f_btn = tkfont.Font(family=hud, size=10, weight="bold")
        self._build()
        self._place()
        root.bind("<Escape>", lambda e: self.close())
        root.protocol("WM_DELETE_WINDOW", self.close)
        self._poll()

    # ── layout ────────────────────────────────────────────────────────────────
    def _build(self):
        r = self.root
        top = tk.Frame(r, bg=BG)
        top.pack(fill="x", padx=18, pady=(14, 4))
        tk.Label(top, text="MORSE CODE", font=self.f_title, fg=CYAN_HI, bg=BG).pack(side="left")
        self.mode_lbl = tk.Label(top, text="TEXT → MORSE", font=self.f_label, fg=AMBER, bg=BG)
        self.mode_lbl.pack(side="right")

        self.inp = self._box("TYPE TEXT — OR PASTE MORSE TO DECODE", self.f_text, TEXT, height=4)
        self.inp.bind("<<Modified>>", self._on_edit)
        self.out = self._box("RESULT", self.f_morse, CYAN, height=5)
        self.out.configure(state="disabled")

        bar = tk.Frame(r, bg=BG)
        bar.pack(fill="x", padx=18, pady=(6, 14))
        self.play_btn = self._button(bar, "▶  PLAY", self.toggle_play)
        self._button(bar, "COPY", self.copy)
        self._button(bar, "SWAP", self.swap)
        self._button(bar, "CLEAR", self.clear)
        self.status = tk.Label(bar, text="", font=self.f_label, fg=TEXT_DIM, bg=BG)
        self.status.pack(side="right")

    def _box(self, label, font, fg, height):
        tk.Label(self.root, text=label, font=self.f_label, fg=CYAN_DIM, bg=BG, anchor="w").pack(
            fill="x", padx=20, pady=(8, 2))
        wrap = tk.Frame(self.root, bg=LINE, padx=1, pady=1)
        wrap.pack(fill="both", expand=True, padx=18)
        t = tk.Text(wrap, height=height, wrap="word", font=font, fg=fg, bg=PANEL, insertbackground=CYAN,
                    relief="flat", padx=10, pady=8, selectbackground=LINE_HI, highlightthickness=0)
        t.pack(fill="both", expand=True)
        return t

    def _button(self, parent, text, cmd):
        b = tk.Label(parent, text=text, font=self.f_btn, fg=CYAN, bg=PANEL, padx=14, pady=6,
                     cursor="hand2", highlightthickness=1, highlightbackground=LINE)
        b.pack(side="left", padx=(0, 8))
        b.bind("<Button-1>", lambda e: cmd())
        b.bind("<Enter>", lambda e: b.configure(bg=HOVER))
        b.bind("<Leave>", lambda e: b.configure(bg=PANEL))
        return b

    def _place(self):
        r = self.root
        r.update_idletasks()
        w, h = 620, 440
        x = (r.winfo_screenwidth() - w) // 2
        y = (r.winfo_screenheight() - h) // 3
        r.geometry(f"{w}x{h}+{x}+{y}")
        try:                                          # dark title bar to match the HUD
            hwnd = ctypes.windll.user32.GetParent(r.winfo_id())
            v = ctypes.c_int(1)
            ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(v), ctypes.sizeof(v))
        except Exception:
            pass

    # ── behaviour ─────────────────────────────────────────────────────────────
    def _text(self, w) -> str:
        return w.get("1.0", "end-1c")

    def _set_out(self, s: str):
        self.out.configure(state="normal")
        self.out.delete("1.0", "end")
        self.out.insert("1.0", s)
        self.out.configure(state="disabled")

    def _on_edit(self, _e=None):
        self.inp.edit_modified(False)
        src = self._text(self.inp)
        if mc.looks_like_morse(src):
            self.mode_lbl.configure(text="MORSE → TEXT")
            self._set_out(mc.decode(src))
        else:
            self.mode_lbl.configure(text="TEXT → MORSE")
            self._set_out(mc.encode(src))

    def _morse(self) -> str:
        src = self._text(self.inp)
        return mc.normalise(src) if mc.looks_like_morse(src) else mc.encode(src)

    def set_text(self, text: str):
        self.inp.delete("1.0", "end")
        self.inp.insert("1.0", text)
        self._on_edit()

    def copy(self):
        res = self._text(self.out)
        self.root.clipboard_clear()
        self.root.clipboard_append(res)
        self._flash("COPIED")

    def swap(self):
        res = self._text(self.out)
        if res:
            self.set_text(res)

    def clear(self):
        self.stop_play()
        self.set_text("")

    def _flash(self, msg):
        self.status.configure(text=msg)
        self.root.after(1500, lambda: self.status.configure(text=""))

    def toggle_play(self):
        if self._playing:
            self.stop_play()
        else:
            self.play()

    def play(self):
        seq = mc.timeline(self._morse(), WPM)
        if not seq:
            self._flash("NOTHING TO PLAY")
            return
        self.stop_play()
        self._play_stop = threading.Event()
        stop = self._play_stop
        self._playing = True
        self.play_btn.configure(text="■  STOP", fg=AMBER)

        def _run():
            import winsound
            for on, secs in seq:
                if stop.is_set():
                    break
                if on:
                    winsound.Beep(TONE_HZ, max(10, int(secs * 1000)))
                else:
                    stop.wait(secs)
            self.root.after(0, self._play_done, stop)

        threading.Thread(target=_run, daemon=True, name="morse-play").start()

    def _play_done(self, stop):
        if stop is self._play_stop:
            self._playing = False
            self.play_btn.configure(text="▶  PLAY", fg=CYAN)

    def stop_play(self):
        self._play_stop.set()
        self._playing = False
        self.play_btn.configure(text="▶  PLAY", fg=CYAN)

    def bring_to_front(self):
        r = self.root
        r.deiconify()
        r.lift()
        r.attributes("-topmost", True)
        r.after(300, lambda: r.attributes("-topmost", False))
        r.focus_force()
        self.inp.focus_set()

    def _poll(self):
        try:
            mt = os.path.getmtime(REQUEST_FILE)
            if mt != self._req_mtime:
                self._req_mtime = mt
                with open(REQUEST_FILE, encoding="utf-8") as f:
                    req = json.load(f)
                os.remove(REQUEST_FILE)
                self.bring_to_front()
                if req.get("text"):
                    self.set_text(req["text"])
                if req.get("play"):
                    self.root.after(250, self.play)
        except (OSError, ValueError):
            pass
        self.root.after(POLL_MS, self._poll)

    def close(self):
        self._play_stop.set()
        try:
            with open(PID_FILE, encoding="utf-8") as f:
                mine = f.read().strip() == str(os.getpid())
            if mine:
                os.remove(PID_FILE)
        except OSError:
            pass
        self.root.destroy()


def main():
    if running():
        return                     # the open window picks up the request JARVIS wrote
    with open(PID_FILE, "w", encoding="utf-8") as f:
        f.write(str(os.getpid()))
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        pass
    root = tk.Tk()
    MorseWindow(root)
    root.mainloop()


if __name__ == "__main__":
    main()
