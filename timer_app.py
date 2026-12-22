#!/usr/bin/env python3
"""
timer_app.py — Jarvis Timer App
Full-featured countdown timer / stopwatch / reminder application.
Dark UI. Receives commands from Jarvis via a JSON queue file.

Usage:
  python timer_app.py                              — open the app
  python timer_app.py --add-timer   LABEL SECS     — queue a timer then open
  python timer_app.py --add-reminder SECS  MESSAGE  — queue a reminder then open
  python timer_app.py --stopwatch   start|stop|reset|lap
"""

import json
import os
import re
import sys
import threading
import time
import uuid
import tkinter as tk
from tkinter import ttk
from dataclasses import dataclass
from typing import Optional, Dict, List

try:
    import winsound
    _HAS_SOUND = True
except ImportError:
    _HAS_SOUND = False

# ─────────────────────────────────────────────────────────────────────────────
#  PATHS
# ─────────────────────────────────────────────────────────────────────────────
_DIR        = os.path.dirname(os.path.abspath(__file__))
if _DIR not in sys.path:
    sys.path.insert(0, _DIR)
from paths import data  # noqa: E402
QUEUE_FILE  = data(".timer_queue.json")
REMIND_FILE = data(".reminders.json")
STATE_FILE  = data(".timer_state.json")
PID_FILE    = data(".timer_pid")
GAME_FLAG   = data(".game_active")          # JARVIS's game_watch heartbeat
HELD_FILE   = data(".held_reminders.json")  # reminders that fired mid-game


def _game_running() -> bool:
    """A game is running if JARVIS refreshed the flag recently — a stale flag
    (JARVIS crashed) must never swallow reminders."""
    try:
        return time.time() - os.path.getmtime(GAME_FLAG) < 30
    except OSError:
        return False


def _hold_reminder(message: str) -> None:
    try:
        with open(HELD_FILE, encoding="utf-8") as f:
            held = json.load(f)
    except (OSError, ValueError):
        held = []
    held.append(message)
    with open(HELD_FILE, "w", encoding="utf-8") as f:
        json.dump(held, f)

# ─────────────────────────────────────────────────────────────────────────────
#  THEME
# ─────────────────────────────────────────────────────────────────────────────
BG   = "#0d0d1a"
BG2  = "#121228"
BG3  = "#191935"
CARD = "#0f0f26"
BORD = "#2a2a54"
FG   = "#dde0f5"
FG2  = "#6060a0"
CYAN = "#00d4ff"
GRN  = "#00e07a"
ORG  = "#ffaa22"
RED  = "#ff3355"
BTN  = "#1e1e46"
BTNR = "#3a1020"
BTNG = "#0e3820"
BTNC = "#082840"
ACNT = "#0f3460"

FF  = ("Segoe UI", 50, "bold")    # large countdown
FMO = ("Consolas", 36, "bold")    # stopwatch display
FM  = ("Segoe UI", 13)
FN  = ("Segoe UI", 11)
FS  = ("Segoe UI", 9)

# ─────────────────────────────────────────────────────────────────────────────
#  DATA CLASSES
# ─────────────────────────────────────────────────────────────────────────────
@dataclass
class TData:
    label    : str
    total    : float
    remaining: float
    paused   : bool = False
    done     : bool = False


@dataclass
class RData:
    message : str
    due     : float       # unix timestamp
    rid     : str = ""
    def __post_init__(self):
        if not self.rid:
            self.rid = uuid.uuid4().hex


# ─────────────────────────────────────────────────────────────────────────────
#  UTILITIES
# ─────────────────────────────────────────────────────────────────────────────
def _fmt(secs: float, cs: bool = False) -> str:
    """Format seconds → MM:SS or HH:MM:SS, optionally with centiseconds."""
    secs = max(0.0, secs)
    h, r = divmod(int(secs), 3600)
    m, s = divmod(r, 60)
    base = f"{h}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"
    return f"{base}.{int((secs % 1) * 100):02d}" if cs else base


def _parse(text: str) -> Optional[float]:
    """Parse '5m', '1h 30m', '90s', bare integer (→ minutes) into seconds."""
    t = text.lower().strip()
    total = 0.0
    for pat, mult in [(r'(\d+(?:\.\d+)?)\s*h', 3600),
                      (r'(\d+(?:\.\d+)?)\s*m(?!s)', 60),
                      (r'(\d+(?:\.\d+)?)\s*s', 1)]:
        hit = re.search(pat, t)
        if hit:
            total += float(hit.group(1)) * mult
    if not total:
        bare = re.fullmatch(r'\d+(?:\.\d+)?', t)
        if bare:
            total = float(bare.group()) * 60
    return total if total > 0 else None


def _beep_done():
    if not _HAS_SOUND:
        return
    def _b():
        for _ in range(3):
            try: winsound.Beep(880, 200)
            except Exception: pass
            time.sleep(0.12)
    threading.Thread(target=_b, daemon=True).start()


def _beep_remind():
    if not _HAS_SOUND:
        return
    def _b():
        for f in (523, 659, 784, 1047):
            try: winsound.Beep(f, 140)
            except Exception: pass
            time.sleep(0.07)
    threading.Thread(target=_b, daemon=True).start()


def _pid_alive(pid: int) -> bool:
    try:
        import ctypes
        h = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)
        if not h:
            return False
        c = ctypes.c_ulong()
        ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(c))
        ctypes.windll.kernel32.CloseHandle(h)
        return c.value == 259   # STILL_ACTIVE
    except Exception:
        return False


def _mkbtn(parent, text, cmd, bg=BTN, fg=FG, px=10, py=5, font=FS, **kw):
    b = tk.Button(parent, text=text, command=cmd, font=font,
                  bg=bg, fg=fg, activebackground="#282860", activeforeground=FG,
                  relief="flat", bd=0, cursor="hand2", padx=px, pady=py, **kw)
    return b


# ─────────────────────────────────────────────────────────────────────────────
#  SCROLLABLE FRAME
# ─────────────────────────────────────────────────────────────────────────────
class _ScrollFrame(tk.Frame):
    def __init__(self, parent, **kw):
        super().__init__(parent, **kw)
        bg = kw.get("bg", BG)
        self._c  = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self._sb = ttk.Scrollbar(self, orient="vertical", command=self._c.yview)
        self.inner = tk.Frame(self._c, bg=bg)
        self._wid  = self._c.create_window((0, 0), window=self.inner, anchor="nw")

        self._c.configure(yscrollcommand=self._sb.set)
        self._c.pack(side="left", fill="both", expand=True)
        self._sb.pack(side="right", fill="y")

        self.inner.bind("<Configure>",
                        lambda e: self._c.configure(scrollregion=self._c.bbox("all")))
        self._c.bind("<Configure>",
                     lambda e: self._c.itemconfig(self._wid, width=e.width))
        # Only scroll when mouse is inside
        self._c.bind("<Enter>", lambda e: self._c.bind_all("<MouseWheel>", self._scroll))
        self._c.bind("<Leave>", lambda e: self._c.unbind_all("<MouseWheel>"))

    def _scroll(self, event):
        self._c.yview_scroll(-1 * (event.delta // 120), "units")


# ─────────────────────────────────────────────────────────────────────────────
#  TIMER CARD
# ─────────────────────────────────────────────────────────────────────────────
class TimerCard:
    """One countdown timer rendered as a card inside the timers tab."""

    def __init__(self, parent: tk.Widget, data: TData, on_remove):
        self.data      = data
        self.on_remove = on_remove
        self._flashing = False
        self._flash_on = False

        self.frame = tk.Frame(parent, bg=CARD,
                              highlightbackground=BORD, highlightthickness=1)
        self.frame.pack(fill="x", padx=10, pady=5)
        self._build()

    def _build(self):
        d, f = self.data, self.frame

        # ── Label row ──────────────────────────────────────────────────────────
        tk.Label(f, text=d.label, font=FN, bg=CARD, fg=FG2).pack(
            anchor="w", padx=14, pady=(8, 0))

        # ── Countdown display ─────────────────────────────────────────────────
        self._t_var = tk.StringVar(value=_fmt(d.remaining))
        self._t_lbl = tk.Label(f, textvariable=self._t_var, font=FF, bg=CARD, fg=CYAN)
        self._t_lbl.pack(pady=(0, 4))

        # ── Progress bar ──────────────────────────────────────────────────────
        self._p_var = tk.DoubleVar(value=100.0)
        sname = f"P{id(self)}.Horizontal.TProgressbar"
        ttk.Style().configure(sname, troughcolor=BG3, background=CYAN,
                              borderwidth=0, thickness=5)
        ttk.Progressbar(f, variable=self._p_var, maximum=100,
                        style=sname).pack(fill="x", padx=14, pady=(0, 4))

        # ── Adjust buttons (+) ────────────────────────────────────────────────
        arow1 = tk.Frame(f, bg=CARD); arow1.pack(pady=1)
        for dv, txt in [(300, "+5m"), (60, "+1m"), (30, "+30s")]:
            _mkbtn(arow1, txt, lambda x=dv: self._adj(x), BTNC).pack(side="left", padx=2)

        # ── Adjust buttons (-) ────────────────────────────────────────────────
        arow2 = tk.Frame(f, bg=CARD); arow2.pack(pady=1)
        for dv, txt in [(-30, "−30s"), (-60, "−1m"), (-300, "−5m")]:
            _mkbtn(arow2, txt, lambda x=dv: self._adj(x), BTN).pack(side="left", padx=2)

        # ── Control buttons ───────────────────────────────────────────────────
        crow = tk.Frame(f, bg=CARD); crow.pack(pady=(5, 11))

        self._p_str = tk.StringVar(value="⏸  Pause")
        self._pbtn  = _mkbtn(crow, None, self._toggle, BTN, width=10)
        self._pbtn.config(textvariable=self._p_str)
        self._pbtn.pack(side="left", padx=6)

        self._cbtn = _mkbtn(crow, "✕  Cancel", self._cancel, BTNR)
        self._cbtn.pack(side="left", padx=6)

    # ── Public / event methods ─────────────────────────────────────────────────

    def _adj(self, delta: float):
        if not self.data.done:
            self.data.remaining = max(1.0, self.data.remaining + delta)

    def _toggle(self):
        if not self.data.done:
            self.data.paused = not self.data.paused
            self._p_str.set("▶  Resume" if self.data.paused else "⏸  Pause")

    def _cancel(self):
        if self.frame.winfo_exists():
            self.frame.destroy()
        self.on_remove(self.data.label)

    def tick(self, dt: float):
        d = self.data
        if not self.frame.winfo_exists():
            return

        if not d.paused and not d.done:
            d.remaining -= dt
            if d.remaining <= 0:
                d.remaining = 0.0
                d.done = True
                self._t_var.set("00:00")
                self._t_lbl.config(fg=RED)
                self._p_var.set(0)
                self._pbtn.config(state="disabled")
                self._cbtn.config(text="✓  Dismiss", bg=BTNG,
                                  activebackground="#143826")
                _beep_done()
                self._flashing = True
                self._flash()
                return

        self._t_var.set(_fmt(d.remaining))
        pct = (d.remaining / d.total * 100) if d.total else 0
        self._p_var.set(max(0.0, pct))

        if   d.remaining <= 30: self._t_lbl.config(fg=RED)
        elif d.remaining <= 60: self._t_lbl.config(fg=ORG)
        else:                   self._t_lbl.config(fg=CYAN)

    def _flash(self):
        if not self._flashing or not self.frame.winfo_exists():
            return
        self._flash_on = not self._flash_on
        self.frame.config(highlightbackground=RED if self._flash_on else CARD)
        self.frame.after(700, self._flash)


# ─────────────────────────────────────────────────────────────────────────────
#  MAIN APPLICATION
# ─────────────────────────────────────────────────────────────────────────────
class TimerApp:
    PRESETS = [(5, "5m"), (10, "10m"), (15, "15m"), (25, "25m"), (30, "30m"), (60, "1h")]

    def __init__(self):
        self._timers:   Dict[str, TimerCard] = {}
        self._reminders: List[RData]         = []

        # Stopwatch state
        self._sw_running = False
        self._sw_elapsed = 0.0
        self._sw_ref     = 0.0
        self._sw_laps:   List[tuple] = []   # (num, lap_time, total_time)

        # Timing state
        self._last_tick          = time.time()
        self._last_remind_check  = 0.0
        self._last_queue_poll    = 0.0
        self._last_state_write   = 0.0

        self.root = tk.Tk()
        self._setup_window()
        self._setup_style()
        self._build_ui()
        self._load_reminders()
        self._write_pid()
        self.root.after(50, self._tick)

    # ── Window setup ──────────────────────────────────────────────────────────

    def _setup_window(self):
        r = self.root
        r.title("Jarvis — Timer")
        r.configure(bg=BG2)
        r.resizable(True, True)
        r.minsize(460, 520)
        sw, sh = r.winfo_screenwidth(), r.winfo_screenheight()
        w, h = 500, 660
        r.geometry(f"{w}x{h}+{sw - w - 24}+{sh - h - 60}")
        r.protocol("WM_DELETE_WINDOW", self._on_close)

    def _setup_style(self):
        s = ttk.Style(self.root)
        s.theme_use("clam")
        s.configure(".", background=BG2, foreground=FG, font=FN)
        s.configure("TNotebook", background=BG2, borderwidth=0, tabmargins=0)
        s.configure("TNotebook.Tab", background=BG3, foreground=FG2,
                    padding=[20, 10], font=FM, borderwidth=0)
        s.map("TNotebook.Tab",
              background=[("selected", ACNT), ("active", BG3)],
              foreground=[("selected", FG),   ("active", FG)])
        s.configure("Treeview", background=CARD, foreground=FG,
                    fieldbackground=CARD, borderwidth=0, rowheight=26, font=FS)
        s.configure("Treeview.Heading", background=BG3, foreground=FG2,
                    borderwidth=0, font=FN, relief="flat")
        s.map("Treeview", background=[("selected", ACNT)], foreground=[("selected", FG)])
        s.configure("Vertical.TScrollbar", background=BG3, troughcolor=BG,
                    borderwidth=0, arrowcolor=FG2)
        s.configure("TSpinbox", background=BTN, foreground=FG, fieldbackground=BTN,
                    arrowcolor=FG2, borderwidth=0, font=FM, padding=4)

    def _build_ui(self):
        self._nb = ttk.Notebook(self.root)
        self._nb.pack(fill="both", expand=True)

        self._tab_t = tk.Frame(self._nb, bg=BG)
        self._tab_s = tk.Frame(self._nb, bg=BG)
        self._tab_r = tk.Frame(self._nb, bg=BG)

        self._nb.add(self._tab_t, text="  ⏳  Timers  ")
        self._nb.add(self._tab_s, text="  ⏱  Stopwatch  ")
        self._nb.add(self._tab_r, text="  🔔  Reminders  ")

        self._build_timers_tab()
        self._build_stopwatch_tab()
        self._build_reminders_tab()

    # ──────────────────────────────────────────────────────────────────────────
    #  TIMERS TAB
    # ──────────────────────────────────────────────────────────────────────────

    def _build_timers_tab(self):
        t = self._tab_t

        # Quick-add bar
        bar = tk.Frame(t, bg=BG2); bar.pack(fill="x")
        tk.Label(bar, text="Quick:", font=FS, bg=BG2, fg=FG2).pack(
            side="left", padx=(10, 4), pady=8)
        for mins, lbl in self.PRESETS:
            _mkbtn(bar, lbl, lambda m=mins: self.add_timer(f"{m} min", m * 60),
                   BTNC, py=4).pack(side="left", padx=2, pady=6)
        _mkbtn(bar, "＋ Custom", self._add_timer_dlg, BTN, py=4).pack(
            side="right", padx=10, pady=6)

        tk.Frame(t, bg=BORD, height=1).pack(fill="x")

        # Scrollable card area
        self._t_scroll = _ScrollFrame(t, bg=BG)
        self._t_scroll.pack(fill="both", expand=True)
        self._t_frame  = self._t_scroll.inner

        self._t_empty = tk.Label(
            self._t_frame,
            text="No active timers\n\nUse the quick buttons above,\ncustom timer, or say\n\"set a timer for 5 minutes\"",
            font=FN, bg=BG, fg=FG2, justify="center")
        self._t_empty.pack(pady=60)

    def _add_timer_dlg(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("New Timer"); dlg.configure(bg=BG2)
        dlg.resizable(False, False); dlg.transient(self.root); dlg.grab_set()
        x = self.root.winfo_x() + 60; y = self.root.winfo_y() + 80
        dlg.geometry(f"310x215+{x}+{y}")

        tk.Label(dlg, text="Timer Name", font=FN, bg=BG2, fg=FG2).pack(
            anchor="w", padx=20, pady=(14, 0))
        name_e = tk.Entry(dlg, font=FM, bg=BTN, fg=FG, insertbackground=FG,
                          relief="flat", bd=0, highlightthickness=0)
        name_e.pack(fill="x", padx=20, pady=(3, 10), ipady=4)
        name_e.insert(0, f"Timer {len(self._timers) + 1}")

        tk.Label(dlg, text="Duration", font=FN, bg=BG2, fg=FG2).pack(
            anchor="w", padx=20)
        drow = tk.Frame(dlg, bg=BG2); drow.pack(padx=20, pady=(3, 14), anchor="w")
        h_v = tk.StringVar(value="0")
        m_v = tk.StringVar(value="5")
        s_v = tk.StringVar(value="0")
        for var, lbl, mx in [(h_v, "h", 23), (m_v, "m", 59), (s_v, "s", 59)]:
            ttk.Spinbox(drow, from_=0, to=mx, textvariable=var,
                        width=4, font=FM).pack(side="left")
            tk.Label(drow, text=f"  {lbl}  ", font=FN, bg=BG2, fg=FG2).pack(side="left")

        def _ok():
            try:
                secs = int(h_v.get()) * 3600 + int(m_v.get()) * 60 + int(s_v.get())
            except ValueError:
                return
            lbl = name_e.get().strip() or f"Timer {len(self._timers) + 1}"
            if secs > 0:
                dlg.destroy()
                self.add_timer(lbl, secs)

        brow = tk.Frame(dlg, bg=BG2); brow.pack()
        _mkbtn(brow, "Set Timer", _ok, ACNT).pack(side="left", padx=6)
        _mkbtn(brow, "Cancel", dlg.destroy, BTNR).pack(side="left", padx=6)
        name_e.focus_set()
        dlg.bind("<Return>", lambda e: _ok())

    def add_timer(self, label: str, secs: float):
        """Add a countdown timer (called by UI or IPC)."""
        base = label; n = 1
        while label in self._timers:
            label = f"{base} ({n})"; n += 1

        if self._t_empty.winfo_ismapped():
            self._t_empty.pack_forget()

        data = TData(label=label, total=float(secs), remaining=float(secs))
        card = TimerCard(self._t_frame, data, self._remove_timer)
        self._timers[label] = card

        self._nb.select(self._tab_t)
        self.root.lift(); self.root.focus_force()

    def _remove_timer(self, label: str):
        self._timers.pop(label, None)
        if not self._timers:
            self._t_empty.pack(pady=60)

    # ──────────────────────────────────────────────────────────────────────────
    #  STOPWATCH TAB
    # ──────────────────────────────────────────────────────────────────────────

    def _build_stopwatch_tab(self):
        t = self._tab_s

        # Big display
        disp = tk.Frame(t, bg=BG); disp.pack(pady=(30, 6))
        self._sw_var = tk.StringVar(value="00:00.00")
        self._sw_lbl = tk.Label(disp, textvariable=self._sw_var,
                                font=FMO, bg=BG, fg=CYAN)
        self._sw_lbl.pack()
        self._sw_status = tk.Label(disp, text="Stopped", font=FN, bg=BG, fg=FG2)
        self._sw_status.pack()

        # Buttons
        brow = tk.Frame(t, bg=BG); brow.pack(pady=14)
        self._sw_startbtn = _mkbtn(brow, "▶  Start", self._sw_toggle,
                                   BTNG, font=FM, px=14, py=8)
        self._sw_startbtn.pack(side="left", padx=5)
        self._sw_lapbtn = _mkbtn(brow, "◉  Lap", self._sw_lap,
                                 BTNC, font=FM, px=14, py=8)
        self._sw_lapbtn.pack(side="left", padx=5)
        _mkbtn(brow, "↺  Reset", self._sw_reset,
               BTN, font=FM, px=14, py=8).pack(side="left", padx=5)

        tk.Frame(t, bg=BORD, height=1).pack(fill="x", padx=10)

        # Lap table header
        hdr = tk.Frame(t, bg=BG2); hdr.pack(fill="x", padx=10, pady=0)
        tk.Label(hdr, text=" #",     font=FS, bg=BG2, fg=FG2, width=4,  anchor="w").pack(side="left")
        tk.Label(hdr, text="Lap",    font=FS, bg=BG2, fg=FG2, width=12, anchor="center").pack(side="left")
        tk.Label(hdr, text="Split",  font=FS, bg=BG2, fg=FG2, width=12, anchor="center").pack(side="left")

        # Lap treeview
        tree_frame = tk.Frame(t, bg=BG); tree_frame.pack(fill="both", expand=True, padx=10, pady=2)
        scroll_y   = ttk.Scrollbar(tree_frame, orient="vertical")
        self._sw_tree = ttk.Treeview(tree_frame, columns=("#", "Lap", "Split"),
                                     show="headings", selectmode="none",
                                     yscrollcommand=scroll_y.set)
        scroll_y.config(command=self._sw_tree.yview)
        for col, w, anch in [("#", 44, "center"), ("Lap", 150, "center"), ("Split", 150, "center")]:
            self._sw_tree.heading(col, text=col)
            self._sw_tree.column(col, width=w, anchor=anch, stretch=False)
        scroll_y.pack(side="right", fill="y")
        self._sw_tree.pack(fill="both", expand=True)

        # Bottom bar
        bot = tk.Frame(t, bg=BG); bot.pack(pady=6)
        _mkbtn(bot, "📋  Copy Laps", self._sw_copy_laps, BTN).pack()

    def _sw_toggle(self):
        if self._sw_running:
            # Stop
            self._sw_elapsed += time.time() - self._sw_ref
            self._sw_running  = False
            self._sw_startbtn.config(text="▶  Start", bg=BTNG,
                                     activebackground="#153a22")
            self._sw_status.config(text="Stopped")
        else:
            self._sw_ref     = time.time()
            self._sw_running = True
            self._sw_startbtn.config(text="⏹  Stop", bg=BTNR,
                                     activebackground="#5a1825")
            self._sw_status.config(text="Running", fg=GRN)

    def _sw_lap(self):
        if not self._sw_running:
            return
        total = self._sw_elapsed + (time.time() - self._sw_ref)
        n     = len(self._sw_laps) + 1
        prev  = self._sw_laps[-1][2] if self._sw_laps else 0.0
        lap_t = total - prev
        self._sw_laps.append((n, lap_t, total))
        self._sw_tree.insert("", 0, values=(n, _fmt(lap_t, cs=True), _fmt(total, cs=True)))

    def _sw_reset(self):
        self._sw_running = False
        self._sw_elapsed = 0.0
        self._sw_ref     = 0.0
        self._sw_laps    = []
        self._sw_var.set("00:00.00")
        self._sw_lbl.config(fg=CYAN)
        self._sw_status.config(text="Stopped", fg=FG2)
        self._sw_startbtn.config(text="▶  Start", bg=BTNG,
                                  activebackground="#153a22")
        for row in self._sw_tree.get_children():
            self._sw_tree.delete(row)

    def _sw_copy_laps(self):
        if not self._sw_laps:
            return
        lines = ["#\tLap\tSplit"] + [
            f"{n}\t{_fmt(lt, cs=True)}\t{_fmt(tot, cs=True)}"
            for n, lt, tot in self._sw_laps
        ]
        self.root.clipboard_clear()
        self.root.clipboard_append("\n".join(lines))

    # ──────────────────────────────────────────────────────────────────────────
    #  REMINDERS TAB
    # ──────────────────────────────────────────────────────────────────────────

    def _build_reminders_tab(self):
        t = self._tab_r

        # Input panel
        inp = tk.Frame(t, bg=BG2); inp.pack(fill="x", padx=10, pady=10)

        tk.Label(inp, text="Message", font=FN, bg=BG2, fg=FG2).pack(anchor="w")
        self._rem_msg = tk.Entry(inp, font=FM, bg=BTN, fg=FG, insertbackground=FG,
                                 relief="flat", bd=0, highlightthickness=0)
        self._rem_msg.pack(fill="x", pady=(3, 10), ipady=4)

        tk.Label(inp, text="Remind me in:", font=FN, bg=BG2, fg=FG2).pack(anchor="w")
        drow = tk.Frame(inp, bg=BG2); drow.pack(anchor="w", pady=(3, 10))
        self._rem_h = tk.StringVar(value="0")
        self._rem_m = tk.StringVar(value="5")
        self._rem_s = tk.StringVar(value="0")
        for var, lbl, mx in [(self._rem_h, "h", 23),
                              (self._rem_m, "m", 59),
                              (self._rem_s, "s", 59)]:
            ttk.Spinbox(drow, from_=0, to=mx, textvariable=var,
                        width=4, font=FM).pack(side="left")
            tk.Label(drow, text=f"  {lbl}  ", font=FN, bg=BG2, fg=FG2).pack(side="left")

        _mkbtn(inp, "🔔  Add Reminder", self._add_reminder_ui,
               ACNT, font=FN).pack(anchor="e")

        tk.Frame(t, bg=BORD, height=1).pack(fill="x", padx=10)

        # Scrollable reminder list
        self._r_scroll     = _ScrollFrame(t, bg=BG)
        self._r_scroll.pack(fill="both", expand=True)
        self._r_list_frame = self._r_scroll.inner

        self._r_empty = tk.Label(self._r_list_frame,
                                 text="No reminders set",
                                 font=FN, bg=BG, fg=FG2)
        self._r_empty.pack(pady=40)

    def _add_reminder_ui(self):
        msg = self._rem_msg.get().strip()
        try:
            secs = (int(self._rem_h.get()) * 3600 +
                    int(self._rem_m.get()) * 60  +
                    int(self._rem_s.get()))
        except ValueError:
            return
        if not msg:
            self._rem_msg.config(bg="#3a1020")
            self.root.after(600, lambda: self._rem_msg.config(bg=BTN))
            return
        if secs <= 0:
            return
        self.add_reminder(msg, float(secs))
        self._rem_msg.delete(0, "end")
        self._rem_h.set("0"); self._rem_m.set("5"); self._rem_s.set("0")

    def add_reminder(self, message: str, secs: float):
        """Add a reminder (called by UI or IPC)."""
        r = RData(message=message, due=time.time() + secs)
        self._reminders.append(r)
        self._save_reminders()
        self._refresh_reminders()
        self._nb.select(self._tab_r)
        self.root.lift()

    def _remove_reminder(self, rid: str):
        self._reminders = [r for r in self._reminders if r.rid != rid]
        self._save_reminders()
        self._refresh_reminders()

    def _refresh_reminders(self):
        for w in list(self._r_list_frame.winfo_children()):
            if w is not self._r_empty:
                w.destroy()

        active = sorted(
            [r for r in self._reminders if r.due > time.time()],
            key=lambda x: x.due
        )
        if not active:
            self._r_empty.pack(pady=40)
            return
        self._r_empty.pack_forget()

        for r in active:
            card = tk.Frame(self._r_list_frame, bg=CARD,
                            highlightbackground=BORD, highlightthickness=1)
            card.pack(fill="x", padx=10, pady=4)

            left = tk.Frame(card, bg=CARD)
            left.pack(side="left", fill="both", expand=True, padx=10, pady=8)

            tk.Label(left, text=r.message, font=FN, bg=CARD, fg=FG,
                     wraplength=310, justify="left").pack(anchor="w")

            # Countdown (updated every tick via stored StringVar)
            rem = max(0.0, r.due - time.time())
            cvar = tk.StringVar(value=f"in {_fmt(rem)}")
            r._cvar = cvar   # type: ignore[attr-defined]
            tk.Label(left, textvariable=cvar, font=FS, bg=CARD, fg=FG2).pack(anchor="w")

            _mkbtn(card, "✕", lambda rid=r.rid: self._remove_reminder(rid),
                   BTNR, px=10, py=8).pack(side="right", padx=6)

    def _show_reminder_popup(self, r: RData):
        popup = tk.Toplevel(self.root)
        popup.title("Reminder")
        popup.configure(bg=BG2)
        popup.resizable(False, False)
        popup.attributes("-topmost", True)
        sw, sh = popup.winfo_screenwidth(), popup.winfo_screenheight()
        popup.geometry(f"380x175+{sw // 2 - 190}+{sh // 2 - 87}")

        tk.Label(popup, text="🔔  Reminder", font=FM, bg=BG2, fg=CYAN).pack(pady=(16, 4))
        tk.Label(popup, text=r.message, font=FN, bg=BG2, fg=FG,
                 wraplength=340, justify="center").pack(pady=8)

        btn_row = tk.Frame(popup, bg=BG2); btn_row.pack(pady=10)
        _mkbtn(btn_row, "Dismiss", popup.destroy, BTNG, font=FM).pack(side="left", padx=8)
        _mkbtn(btn_row, "Snooze 5m",
               lambda: [popup.destroy(),
                        self.add_reminder(r.message, 300)],
               BTNC, font=FM).pack(side="left", padx=8)
        _beep_remind()

    # ──────────────────────────────────────────────────────────────────────────
    #  MAIN TICK / IPC / PERSISTENCE
    # ──────────────────────────────────────────────────────────────────────────

    def _tick(self):
        now = time.time()
        dt  = now - self._last_tick
        self._last_tick = now

        # Timer cards
        for card in list(self._timers.values()):
            card.tick(dt)

        # Stopwatch display
        if self._sw_running:
            total = self._sw_elapsed + (now - self._sw_ref)
            self._sw_var.set(_fmt(total, cs=True))

        # Reminder countdowns
        for r in self._reminders:
            cvar = getattr(r, "_cvar", None)
            if cvar:
                rem = max(0.0, r.due - now)
                cvar.set(f"in {_fmt(rem)}")

        # Check for fired reminders (every second)
        if now - self._last_remind_check >= 1.0:
            self._last_remind_check = now
            fired = [r for r in self._reminders if r.due <= now]
            in_game = bool(fired) and _game_running()
            for r in fired:
                self._reminders.remove(r)
                if in_game:             # a topmost pop-up can knock a full-screen game out
                    _hold_reminder(r.message)
                else:
                    self._show_reminder_popup(r)
            if fired:
                self._save_reminders()
                self._refresh_reminders()

        # Poll IPC queue (every 500 ms)
        if now - self._last_queue_poll >= 0.5:
            self._last_queue_poll = now
            self._poll_queue()

        # Write state file (every 2 s)
        if now - self._last_state_write >= 2.0:
            self._last_state_write = now
            self._write_state()

        self.root.after(50, self._tick)

    def _poll_queue(self):
        if not os.path.exists(QUEUE_FILE):
            return
        taken = QUEUE_FILE + ".reading"
        try:
            # Take the file first: anything JARVIS queues after this lands in a new
            # file instead of being deleted unread with this one.
            os.replace(QUEUE_FILE, taken)
            with open(taken, encoding="utf-8") as f:
                cmds = json.load(f)
            os.remove(taken)
        except Exception:
            return
        if not hasattr(self, "_seen_qids"):
            self._seen_qids = []
        for cmd in cmds:
            qid = cmd.get("qid")
            if qid:
                if qid in self._seen_qids:
                    continue                       # read twice in a race: run once
                self._seen_qids = (self._seen_qids + [qid])[-200:]
            try:
                c = cmd.get("cmd", "")
                if c == "timer":
                    self.add_timer(cmd["label"], float(cmd["secs"]))
                elif c == "reminder":
                    self.add_reminder(cmd["message"], float(cmd["secs"]))
                elif c == "stopwatch":
                    act = cmd.get("action", "")
                    if   act == "start" and not self._sw_running: self._sw_toggle()
                    elif act == "stop"  and     self._sw_running: self._sw_toggle()
                    elif act == "reset":                           self._sw_reset()
                    elif act == "lap":                             self._sw_lap()
                elif c in ("pause_timers", "resume_timers"):
                    want = c == "pause_timers"
                    for card in self._timers.values():
                        if not card.data.done and card.data.paused != want:
                            card._toggle()
                elif c == "add_time":
                    live = [cd for cd in self._timers.values() if not cd.data.done]
                    if live:                      # the one finishing soonest
                        card = min(live, key=lambda cd: cd.data.remaining)
                        secs = float(cmd["secs"])
                        card._adj(secs)
                        card.data.total = max(card.data.total, card.data.remaining)
                elif c == "cancel_reminders":          # identified by due time (old entries have no rid)
                    gone = set(cmd.get("dues", []))
                    self._reminders = [r for r in self._reminders if r.due not in gone]
                    self._save_reminders()
                    self._refresh_reminders()
                elif c == "cancel_all_timers":
                    for card in list(self._timers.values()):
                        card._cancel()
                elif c == "cancel_timer":
                    for lbl, card in list(self._timers.items()):
                        if lbl == cmd.get("label") or lbl.startswith(cmd.get("label", "") + " ("):
                            card._cancel()
                elif c == "focus":
                    self.root.lift(); self.root.focus_force()
            except (KeyError, ValueError, TypeError) as e:
                import logging as _log
                _log.getLogger("timer_app").warning(f"Malformed queue command {cmd!r}: {e}")

    def _write_state(self):
        elapsed = (self._sw_elapsed + (time.time() - self._sw_ref)
                   if self._sw_running else self._sw_elapsed)
        state = {
            "timers": [
                {"label": c.data.label, "remaining": c.data.remaining,
                 "paused": c.data.paused, "done": c.data.done}
                for c in self._timers.values()
            ],
            "stopwatch": {
                "running": self._sw_running,
                "elapsed": elapsed,
                "laps":    len(self._sw_laps),
            },
            "reminders": [
                {"message": r.message, "due": r.due, "rid": r.rid}
                for r in self._reminders
            ],
        }
        try:
            with open(STATE_FILE, "w") as f:
                json.dump(state, f)
        except Exception:
            pass

    def _save_reminders(self):
        data = [{"message": r.message, "due": r.due, "rid": r.rid}
                for r in self._reminders]
        try:
            with open(REMIND_FILE, "w") as f:
                json.dump(data, f)
        except Exception:
            pass

    def _load_reminders(self):
        if not os.path.exists(REMIND_FILE):
            return
        try:
            with open(REMIND_FILE) as f:
                items = json.load(f)
            now = time.time()
            self._reminders = [
                RData(message=i["message"], due=i["due"], rid=i.get("rid", ""))
                for i in items if i["due"] > now
            ]
            if self._reminders:
                self._refresh_reminders()
        except Exception:
            pass

    def _write_pid(self):
        try:
            with open(PID_FILE, "w") as f:
                f.write(str(os.getpid()))
        except Exception:
            pass

    def _on_close(self):
        try: os.remove(PID_FILE)
        except Exception: pass
        self._write_state()
        self.root.destroy()

    def run(self):
        self.root.mainloop()


# ─────────────────────────────────────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────────────────────────────────────
def _enqueue(entry: dict):
    try:
        q: list = []
        if os.path.exists(QUEUE_FILE):
            with open(QUEUE_FILE) as f:
                q = json.load(f)
    except Exception:
        q = []
    q.append({**entry, "qid": uuid.uuid4().hex})
    try:
        tmp = QUEUE_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(q, f)
        os.replace(tmp, QUEUE_FILE)
    except Exception:
        pass


def main():
    import argparse
    p = argparse.ArgumentParser(description="Jarvis Timer App")
    p.add_argument("--add-timer",    nargs=2,  metavar=("LABEL", "SECS"))
    p.add_argument("--add-reminder", nargs=2,  metavar=("SECS", "MSG"))
    p.add_argument("--stopwatch",    choices=["start", "stop", "reset", "lap"])
    args = p.parse_args()

    # Queue any command from CLI args
    if args.add_timer:
        _enqueue({"cmd": "timer",    "label":   args.add_timer[0],
                  "secs": float(args.add_timer[1])})
    elif args.add_reminder:
        _enqueue({"cmd": "reminder", "message": args.add_reminder[1],
                  "secs": float(args.add_reminder[0])})
    elif args.stopwatch:
        _enqueue({"cmd": "stopwatch", "action": args.stopwatch})

    # Check for running instance
    pid = None
    if os.path.exists(PID_FILE):
        try:
            with open(PID_FILE) as f:
                pid = int(f.read().strip())
        except Exception:
            pass

    if pid and _pid_alive(pid):
        # Running instance will consume the queue; ask it to focus
        _enqueue({"cmd": "focus"})
        sys.exit(0)

    # Launch
    TimerApp().run()


if __name__ == "__main__":
    main()
