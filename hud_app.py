#!/usr/bin/env python3
"""
hud_app.py — JARVIS Command Center.

Iron-Man-style HUD. Centre: a rotating 3D neural-network globe (neurons on a
sphere, synapses between them, signals travelling the links) inside a HUD
bezel — it spins faster, fires more and lights its voice ring while JARVIS
speaks. Left: categories, recent commands, CPU/RAM/clock. Right: searchable command list.
Launched only on request — "Jarvis, show commands" or the tray menu — never
by the wake word alone.

Standalone tkinter process (like timer_app.py). Talks to JARVIS through files
in %LOCALAPPDATA%\\JARVIS (paths.data); names must match hud_bridge.py:
  .hud_pid          this process's PID (single instance)
  .hud_signal       one-shot command from JARVIS: "focus" | "close"
  .hud_status.json  live status: speaking, heard, reply, intent, ts
  .hud_card.json    info card (weather…) drawn over the globe for its "ttl" seconds

Opens full screen on the HP monitor (TARGET_MONITOR_IDS below); F11 toggles windowed.
Keys: Ctrl+F or / search · Esc clear search → category filter → close
      ↑ ↓ PgUp PgDn Home End scroll · click a command to copy it.
"""
import ctypes
import json
import math
import os
import random
import re
import sys
import time
import tkinter as tk
from collections import deque
import tkinter.font as tkfont
from functools import lru_cache

_DIR = os.path.dirname(os.path.abspath(__file__))
if _DIR not in sys.path:
    sys.path.insert(0, _DIR)
import command_catalog as catalog  # noqa: E402  (pure data, no side effects)
import command_usage  # noqa: E402  (★ FREQUENT: counts per catalog phrase)

from paths import data  # noqa: E402
PID_FILE    = data(".hud_pid")
SIGNAL_FILE = data(".hud_signal")
STATUS_FILE = data(".hud_status.json")
CARD_FILE   = data(".hud_card.json")
ICON_FILE   = os.path.join(_DIR, "assets", "jarvis.ico")
TITLE       = "JARVIS — Command Center"

# Open full screen on this monitor. Matched against the EDID manufacturer code in
# the monitor's device ID (Windows names every screen "Generic PnP Monitor").
# HP uses both "HPN" and "HWP". If none is connected → full screen on the primary.
FULLSCREEN         = True
TARGET_MONITOR_IDS = ("HPN", "HWP")       # HP E233

# ─────────────────────────────────────────────────────────────────────────────
#  THEME — holographic cyan on deep navy, amber for highlights
# ─────────────────────────────────────────────────────────────────────────────
BG         = "#02070e"
PANEL      = "#050f19"
CARD       = "#071521"
LINE       = "#10293a"
LINE_HI    = "#13607f"
CYAN       = "#00d8ff"
CYAN_HI    = "#8ff3ff"
CYAN_DIM   = "#0a5a78"
CYAN_DEEP  = "#073247"
AMBER      = "#ffb02e"
RED        = "#ff4757"
GREEN      = "#3dffb0"
TEXT       = "#cfefff"
LABEL      = "#6fa3bd"    # small captions — CYAN_DIM is for lines, too dark to read
TEXT_DIM   = "#84a5b7"
TEXT_FAINT = "#5a7d90"
HOVER      = "#0a2030"
WHITE      = "#effdff"

FRAME_MS = 33          # ~30 fps while speaking / listening / a card just arrived
FRAME_IDLE_MS = 83     # ~12 fps standing by — smooth drift; ~+0.4% total CPU over 8 fps
ROTATE_IDLE, ROTATE_ACTIVE = 0.10, 0.60   # globe turn (rad/s) standing by / speaking (was 0.22 / 0.95)
SPIN_IDLE, SPIN_ACTIVE = 0.45, 1.8        # rings and arcs revolving (was 1.0 / 2.6)
FRAME_HIDDEN_MS = 250  # another window covers the HUD's monitor, or the PC is locked
STATUS_POLL_MS = 120
FREQ_KEY = "__frequent__"      # the ★ Frequent entry in the category list
FREQ_TOP_ALL = 6               # shown above the categories in All commands
FREQ_TOP_VIEW = 15             # shown when ★ FREQUENT is picked
SIGNAL_POLL_MS = 200
STALE_SPEAKING_S = 45  # ignore a "speaking" flag this old (JARVIS crashed mid-sentence)
STALE_LISTENING_S = 40 # follow-up window is 10 s; anything older is a stuck flag


# ─────────────────────────────────────────────────────────────────────────────
#  HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def _hex(c: str) -> tuple:
    return int(c[1:3], 16), int(c[3:5], 16), int(c[5:7], 16)


def mix(c1: str, c2: str, t: float) -> str:
    t = 0.0 if t < 0 else 1.0 if t > 1 else t
    a, b = _hex(c1), _hex(c2)
    return "#%02x%02x%02x" % tuple(round(a[i] + (b[i] - a[i]) * t) for i in range(3))


@lru_cache(maxsize=4096)
def _mixq_cached(c1: str, c2: str, step: int) -> str:
    return mix(c1, c2, step / 32)


def mixq(c1: str, c2: str, t: float) -> str:
    """Quantised mix — per-frame colours hit the cache and repeat exactly, so
    unchanged items can skip itemconfigure entirely."""
    t = 0.0 if t < 0 else 1.0 if t > 1 else t
    return _mixq_cached(c1, c2, round(t * 32))


@lru_cache(maxsize=2048)
def _mixf_cached(c1: str, c2: str, step: int) -> str:
    return mix(c1, c2, step / 255)


def mixf(c1: str, c2: str, t: float) -> str:
    """Finer steps than mixq, for the halo: at a low glow 32 steps show as hard discs."""
    return _mixf_cached(c1, c2, round(min(max(t, 0.0), 1.0) * 255))


def lerp(a: float, b: float, t: float) -> float:
    return a + (b - a) * t


def ease_out(t: float) -> float:
    t = min(max(t, 0.0), 1.0)
    return 1 - (1 - t) ** 3


def chamfer(x0, y0, x1, y1, c):
    """Panel outline with the top-left and bottom-right corners cut."""
    return [x0 + c, y0, x1, y0, x1, y1 - c, x1 - c, y1, x0, y1, x0, y0 + c]


def _pid_alive(pid: int) -> bool:
    try:
        h = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)
        if not h:
            return False
        code = ctypes.c_ulong()
        ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(code))
        ctypes.windll.kernel32.CloseHandle(h)
        return code.value == 259  # STILL_ACTIVE
    except Exception:
        return False


def _other_instance_running() -> bool:
    try:
        with open(PID_FILE) as f:
            pid = int(f.read().strip())
        return pid != os.getpid() and _pid_alive(pid)
    except (OSError, ValueError):
        return False


def _write_atomic(path: str, text: str) -> None:
    tmp = f"{path}.{os.getpid()}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(text)
    for attempt in range(5):
        try:
            os.replace(tmp, path)   # readers never see a half-written file
            return
        except PermissionError:     # the other process is reading it right now
            if attempt == 4:
                try:
                    os.remove(tmp)  # don't leave it behind
                except OSError:
                    pass
                raise
            time.sleep(0.01)


def _remove_own_pid_file() -> None:
    """Delete .hud_pid if it's ours. Read and close first — Windows can't
    delete a file that is still open."""
    try:
        with open(PID_FILE) as f:
            pid = int(f.read().strip())
        if pid == os.getpid():
            os.remove(PID_FILE)
    except (OSError, ValueError):
        pass


# ── Monitors / native window styling ──────────────────────────────────────────
def _monitors() -> list:
    """[(device_id, (left, top, right, bottom), is_primary)] in physical pixels."""
    from ctypes import wintypes as W
    u = ctypes.windll.user32

    class _DD(ctypes.Structure):
        _fields_ = [("cb", W.DWORD), ("DeviceName", W.WCHAR * 32),
                    ("DeviceString", W.WCHAR * 128), ("StateFlags", W.DWORD),
                    ("DeviceID", W.WCHAR * 128), ("DeviceKey", W.WCHAR * 128)]

    class _MI(ctypes.Structure):
        _fields_ = [("cbSize", W.DWORD), ("rcMonitor", W.RECT), ("rcWork", W.RECT),
                    ("dwFlags", W.DWORD), ("szDevice", W.WCHAR * 32)]

    out = []
    proto = ctypes.WINFUNCTYPE(ctypes.c_int, W.HMONITOR, W.HDC, ctypes.POINTER(W.RECT), W.LPARAM)

    def _cb(hmon, _hdc, _rc, _lp):
        mi = _MI()
        mi.cbSize = ctypes.sizeof(_MI)
        if u.GetMonitorInfoW(hmon, ctypes.byref(mi)):
            dd = _DD()
            dd.cb = ctypes.sizeof(_DD)
            u.EnumDisplayDevicesW(mi.szDevice, 0, ctypes.byref(dd), 1)  # 1 = interface name
            r = mi.rcMonitor
            out.append((dd.DeviceID, (r.left, r.top, r.right, r.bottom), bool(mi.dwFlags & 1)))
        return 1

    cb = proto(_cb)              # keep a reference for the duration of the call
    u.EnumDisplayMonitors(None, None, cb, 0)
    return out


def target_monitor_rect() -> tuple | None:
    """Rect of the preferred monitor, else the primary, else None."""
    try:
        mons = _monitors()
    except Exception:
        return None
    for dev_id, rect, _ in mons:
        if any(f"#{code}" in dev_id.upper() for code in TARGET_MONITOR_IDS):
            return rect
    return next((rect for _, rect, primary in mons if primary), None)


# Borderless full screen is done natively: Tk 8.6's `-fullscreen` always fills
# the PRIMARY monitor no matter where the window is.
_GWL_STYLE = -16
_WS_FRAME = 0x00C00000 | 0x00040000           # WS_CAPTION | WS_THICKFRAME
_SWP_FRAMECHANGED, _SWP_SHOWWINDOW, _SWP_NOZORDER = 0x0020, 0x0040, 0x0004
_SWP_NOMOVE, _SWP_NOSIZE = 0x0002, 0x0001


def _user32():
    from ctypes import wintypes as W
    u = ctypes.windll.user32
    u.GetWindowLongPtrW.restype = ctypes.c_ssize_t
    u.GetWindowLongPtrW.argtypes = [W.HWND, ctypes.c_int]
    u.SetWindowLongPtrW.restype = ctypes.c_ssize_t
    u.SetWindowLongPtrW.argtypes = [W.HWND, ctypes.c_int, ctypes.c_ssize_t]
    u.SetWindowPos.argtypes = [W.HWND, W.HWND, ctypes.c_int, ctypes.c_int,
                               ctypes.c_int, ctypes.c_int, W.UINT]
    u.GetParent.restype = W.HWND
    return u


def _enable_dpi_awareness() -> None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)      # per-monitor
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _style_titlebar(root: tk.Tk) -> None:
    """Dark Windows 11 title bar tinted to match the HUD (ignored on older Windows)."""
    try:
        root.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(root.winfo_id())
        dwm = ctypes.windll.dwmapi

        def _set(attr, value):
            v = ctypes.c_int(value)
            dwm.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(v), ctypes.sizeof(v))

        def _colorref(c):
            r, g, b = _hex(c)
            return r | (g << 8) | (b << 16)

        _set(20, 1)                    # DWMWA_USE_IMMERSIVE_DARK_MODE
        _set(35, _colorref(BG))        # DWMWA_CAPTION_COLOR
        _set(34, _colorref(CYAN_DIM))  # DWMWA_BORDER_COLOR
        _set(36, _colorref(CYAN))      # DWMWA_TEXT_COLOR
    except Exception:
        pass


# ─────────────────────────────────────────────────────────────────────────────
#  NEURAL GLOBE
# ─────────────────────────────────────────────────────────────────────────────
class NeuralGlobe:
    """3D rotating sphere of neurons + synapses, framed by a HUD bezel.

    Items are created once; animate() projects the 3D points each frame and only
    touches canvas items whose coordinates/colours actually change.
    """

    N_NODES   = 120
    K_NEAREST = 3
    N_LONG    = 10      # long-range synapses (chords through the sphere)
    N_PULSES  = 24      # signal dots travelling along synapses
    N_ORBITS  = 2
    ORBIT_PTS = 64
    N_HALO    = 20
    N_BARS    = 64
    N_TICKS   = 72
    TILT      = math.radians(18)
    PERSPECTIVE = 3.4

    def __init__(self, cv: tk.Canvas, cx: float, cy: float, R: float, px):
        self.cv, self.cx, self.cy, self.R, self.px = cv, cx, cy, R, px
        rng = random.Random(7)           # same "brain" every launch
        self.rot = 0.0
        self.spin = 0.0
        self.phase = 0.0
        self.lphase = 0.0         # listening breath

        # Fibonacci sphere with a little jitter so it reads as organic, not a lattice.
        golden = math.pi * (3 - math.sqrt(5))
        self.nodes = []
        for i in range(self.N_NODES):
            y = 1 - 2 * (i + 0.5) / self.N_NODES
            r = math.sqrt(1 - y * y)
            th = golden * i + rng.uniform(-0.18, 0.18)
            p = (math.cos(th) * r, y + rng.uniform(-0.03, 0.03), math.sin(th) * r)
            n = math.sqrt(sum(c * c for c in p))
            self.nodes.append(tuple(c / n for c in p))

        edges = set()
        for i, a in enumerate(self.nodes):
            near = sorted(range(self.N_NODES),
                          key=lambda j: sum((a[k] - self.nodes[j][k]) ** 2 for k in range(3)))
            for j in near[1:self.K_NEAREST + 1]:
                edges.add((min(i, j), max(i, j)))
        self.n_short = len(edges)
        long_edges = []
        while len(long_edges) < self.N_LONG:
            i, j = rng.sample(range(self.N_NODES), 2)
            d = sum((self.nodes[i][k] - self.nodes[j][k]) ** 2 for k in range(3))
            if d > 1.6 and (min(i, j), max(i, j)) not in edges:
                long_edges.append((min(i, j), max(i, j)))
        self.edges = sorted(edges) + long_edges
        self.adj = {i: [] for i in range(self.N_NODES)}
        for ei, (a, b) in enumerate(self.edges):
            self.adj[a].append(ei)
            self.adj[b].append(ei)

        # Great-circle orbits — unit normals at different inclinations.
        self.orbits = []
        for k in range(self.N_ORBITS):
            inc = math.radians(25 + 35 * k)
            az = math.radians(60 * k)
            nrm = (math.sin(inc) * math.cos(az), math.cos(inc), math.sin(inc) * math.sin(az))
            u = self._perp(nrm)
            v = self._cross(nrm, u)
            self.orbits.append([(math.cos(a) * u[0] + math.sin(a) * v[0],
                                 math.cos(a) * u[1] + math.sin(a) * v[1],
                                 math.cos(a) * u[2] + math.sin(a) * v[2])
                                for a in (2 * math.pi * s / self.ORBIT_PTS
                                          for s in range(self.ORBIT_PTS + 1))])

        self.fire = [0.0] * self.N_NODES
        self.pulses = []                       # [edge_idx, progress, speed, forward]
        self.rng = rng
        self._cache: dict = {}                 # item → last (coords/colour) to skip no-op updates
        self._build_items()

    @staticmethod
    def _cross(a, b):
        return (a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2], a[0] * b[1] - a[1] * b[0])

    def _perp(self, n):
        ref = (0, 0, 1) if abs(n[2]) < 0.9 else (1, 0, 0)
        c = self._cross(n, ref)
        m = math.sqrt(sum(x * x for x in c))
        return tuple(x / m for x in c)

    # ── canvas items ──────────────────────────────────────────────────────────
    def _build_items(self):
        c, px, tag = self.cv, self.px, ("globe",)
        self.ripples = [c.create_oval(0, 0, 0, 0, outline=GREEN, width=max(1, px(2)),
                                      state="hidden", tags=tag) for _ in range(3)]
        self.halo = [c.create_oval(0, 0, 0, 0, fill=BG, outline="", tags=tag)
                     for _ in range(self.N_HALO)]
        self.orbit_items = [c.create_line(0, 0, 0, 0, fill=CYAN_DEEP, width=1, smooth=True,
                                          tags=tag) for _ in range(self.N_ORBITS)]
        self.edge_items = [c.create_line(0, 0, 0, 0, fill=CYAN_DEEP, width=1, tags=tag)
                           for _ in self.edges]
        self.node_items = [c.create_oval(0, 0, 0, 0, fill=CYAN, outline="", tags=tag)
                           for _ in self.nodes]
        self.pulse_items = [c.create_oval(0, 0, 0, 0, fill=WHITE, outline="", state="hidden",
                                          tags=tag) for _ in range(self.N_PULSES)]
        self.rim = c.create_oval(0, 0, 0, 0, outline=CYAN_DIM, width=1, tags=tag)
        self.bars = [c.create_line(0, 0, 0, 0, fill=CYAN, width=max(1, px(2)),
                                   capstyle="round", tags=tag) for _ in range(self.N_BARS)]
        self.arcs = [c.create_arc(0, 0, 0, 0, style="arc", outline=CYAN, width=px(3), tags=tag)
                     for _ in range(3)]
        self.ticks = [c.create_line(0, 0, 0, 0, fill=CYAN_DIM, width=1, tags=tag)
                      for _ in range(self.N_TICKS)]

    def _coords(self, item, *xy):
        key = tuple(round(v) for v in xy)      # Tk draws whole pixels: sub-pixel moves are no-ops
        if self._cache.get(("xy", item)) != key:
            self.cv.coords(item, *xy)
            self._cache[("xy", item)] = key

    def _cfg(self, item, **kw):
        key = tuple(sorted(kw.items()))
        if self._cache.get(("cfg", item)) != key:
            self.cv.itemconfigure(item, **kw)
            self._cache[("cfg", item)] = key

    def _bbox(self, r):
        return self.cx - r, self.cy - r, self.cx + r, self.cy + r

    def _pt(self, r, deg):
        a = math.radians(deg)
        return self.cx + r * math.cos(a), self.cy - r * math.sin(a)

    def _project(self, p, R):
        """Rotate about Y, tilt about X, perspective-project. → (sx, sy, depth 0..1)."""
        x, y, z = p
        ca, sa = math.cos(self.rot), math.sin(self.rot)
        x, z = x * ca + z * sa, -x * sa + z * ca
        ct, st = math.cos(self.TILT), math.sin(self.TILT)
        y, z = y * ct - z * st, y * st + z * ct
        s = self.PERSPECTIVE / (self.PERSPECTIVE - z)
        return self.cx + x * R * s, self.cy - y * R * s, (z + 1) / 2

    # ── per frame ─────────────────────────────────────────────────────────────
    def animate(self, t: float, dt: float, energy: float, boot: float,
                listen: float = 0.0, dim: float = 1.0) -> None:
        """energy 0..1 = speaking; listen 0..1 = waiting for a command (pulses);
        dim < 1 fades the globe back while an info card covers it."""
        px = self.px
        vis = ease_out(boot)
        R = self.R * (0.6 + 0.4 * vis)
        vis *= dim
        period = lerp(2.8, 0.6, energy)
        self.phase += dt * 2 * math.pi / period
        pulse = 0.5 + 0.5 * math.sin(self.phase)
        self.lphase += dt * 2 * math.pi / 1.15
        breath = 0.5 + 0.5 * math.sin(self.lphase)        # listening heartbeat
        lb = listen * breath
        self.rot += dt * lerp(ROTATE_IDLE, ROTATE_ACTIVE, energy)
        self.spin += dt * lerp(SPIN_IDLE, SPIN_ACTIVE, energy)
        Rg = R * (1 + lerp(0.008, 0.035, energy) * (pulse - 0.5) * 2
                  + 0.055 * listen * (breath - 0.5) * 2)            # breathing

        # sonar ripples while listening
        for k, item in enumerate(self.ripples):
            if listen < 0.02:
                self._cfg(item, state="hidden")
                continue
            prog = ((self.lphase / (2 * math.pi)) * 0.75 + k / 3) % 1.0
            rr = R * lerp(1.06, 1.55, ease_out(prog))
            self._coords(item, *self._bbox(rr))
            self._cfg(item, state="normal",
                      outline=mixq(BG, GREEN, listen * (1 - prog) ** 1.3 * 0.8 * vis))

        # halo — faint energy glow behind the sphere
        glow = (lerp(0.10, 0.22, energy) * lerp(0.8, 1.0, pulse) + 0.28 * lb) * vis
        glow_col = mixq(CYAN, GREEN, listen * 0.55)
        for i, item in enumerate(self.halo):
            f = i / (self.N_HALO - 1)
            self._coords(item, *self._bbox(Rg * lerp(1.18, 0.15, f)))
            self._cfg(item, fill=mixf(BG, glow_col, glow * f ** 1.3))

        # neurons fire spontaneously — far more while speaking
        rate = lerp(1.2, 14.0, energy)
        for _ in range(int(rate * dt) + (1 if self.rng.random() < (rate * dt) % 1 else 0)):
            n = self.rng.randrange(self.N_NODES)
            self.fire[n] = 1.0
            if len(self.pulses) < self.N_PULSES and self.adj[n]:
                ei = self.rng.choice(self.adj[n])
                self.pulses.append([ei, 0.0, self.rng.uniform(0.9, 1.8),
                                    self.edges[ei][0] == n])
        decay = dt * 2.2
        self.fire = [max(0.0, f - decay) for f in self.fire]

        proj = [self._project(p, Rg) for p in self.nodes]

        for k, item in enumerate(self.orbit_items):
            pts = []
            depth = 0.0
            for p in self.orbits[k]:
                sx, sy, d = self._project(p, Rg * 1.06)
                pts += (sx, sy)
                depth += d
            self._coords(item, *pts)
            self._cfg(item, fill=mixq(BG, CYAN_DIM, (0.55 + 0.25 * energy) * vis))

        for ei, (a, b) in enumerate(self.edges):
            pa, pb = proj[a], proj[b]
            depth = (pa[2] + pb[2]) / 2
            hot = max(self.fire[a], self.fire[b])
            long_link = ei >= self.n_short
            base = (0.12 + 0.68 * depth ** 1.5) * (0.7 if long_link else 1.0)
            base = max(base, 0.45 * energy)        # stay lighter than the glow behind them
            col = mixq(BG, mixq(CYAN_DIM, CYAN_HI, hot * 0.8 + energy * 0.15), base * vis)
            self._coords(self.edge_items[ei], pa[0], pa[1], pb[0], pb[1])
            self._cfg(self.edge_items[ei], fill=col)

        for i, item in enumerate(self.node_items):
            sx, sy, d = proj[i]
            f = max(self.fire[i], lb * 0.45 * d)
            r = px(1.2 + 2.6 * d) * (1 + 0.9 * f)
            self._coords(item, sx - r, sy - r, sx + r, sy + r)
            col = mixq(mixq(BG, CYAN_DIM, 0.6), mixq(CYAN, WHITE, f), (0.15 + 0.85 * d) * vis)
            self._cfg(item, fill=col)

        # signals travelling along synapses
        alive = []
        for p in self.pulses:
            p[1] += dt * p[2] * lerp(1.0, 1.8, energy)
            if p[1] < 1.0:
                alive.append(p)
            else:
                a, b = self.edges[p[0]]
                self.fire[b if p[3] else a] = 1.0     # arrival fires the target neuron
        self.pulses = alive
        for k, item in enumerate(self.pulse_items):
            if k < len(self.pulses):
                ei, prog, _, fwd = self.pulses[k]
                a, b = self.edges[ei]
                if not fwd:
                    a, b = b, a
                pa, pb = proj[a], proj[b]
                x, y = lerp(pa[0], pb[0], prog), lerp(pa[1], pb[1], prog)
                d = lerp(pa[2], pb[2], prog)
                r = px(1.6 + 1.4 * d)
                self._coords(item, x - r, y - r, x + r, y + r)
                self._cfg(item, state="normal",
                          fill=mixq(BG, mixq(CYAN_HI, WHITE, d), (0.3 + 0.7 * d) * vis))
            else:
                self._cfg(item, state="hidden")

        self._coords(self.rim, *self._bbox(Rg * 1.06))
        self._cfg(self.rim, outline=mixq(BG, mixq(CYAN_DIM, GREEN, lb), vis))

        # voice ring — radial equaliser just outside the globe, only while speaking
        base = R * 1.13
        for i, item in enumerate(self.bars):
            if energy < 0.02:
                self._cfg(item, state="hidden")
                continue
            ang = i * 360 / self.N_BARS + self.spin * 6
            n = 0.5 + 0.5 * math.sin(t * 7.3 + i * 1.71) * math.sin(t * 3.1 + i * 0.63)
            length = R * (0.012 + 0.11 * energy * n + 0.008 * pulse)
            x0, y0 = self._pt(base, ang)
            x1, y1 = self._pt(base + length, ang)
            self.cv.coords(item, x0, y0, x1, y1)
            self._cfg(item, state="normal",
                      fill=mixq(BG, CYAN_HI, (0.3 + 0.7 * n) * min(1.0, energy * 2) * vis))

        # HUD bezel
        for i, item in enumerate(self.arcs):
            self.cv.coords(item, *self._bbox(R * 1.30))
            self.cv.itemconfigure(item, start=i * 120 + self.spin * 20, extent=lerp(10, 70, vis),
                                  outline=mixq(BG, mixq(mix(BG, CYAN, 0.7), CYAN_HI, energy * pulse), vis))

        sweep = (self.spin * 60) % 360
        for i, item in enumerate(self.ticks):
            ang = i * 360 / self.N_TICKS
            major = i % 6 == 0
            x0, y0 = self._pt(R * (1.38 if major else 1.40), ang)
            x1, y1 = self._pt(R * 1.43, ang)
            self._coords(item, x0, y0, x1, y1)
            trail = max(0.0, 1 - ((sweep - ang) % 360) / 70)
            self._cfg(item, width=2 if major else 1,
                      fill=mixq(BG, mixq(LINE_HI if major else LINE, CYAN, trail), vis))


# ─────────────────────────────────────────────────────────────────────────────
#  APP
# ─────────────────────────────────────────────────────────────────────────────
class CommandCenter:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.S = max(1.0, root.winfo_fpixels("1i") / 96.0)
        self._fonts()

        self.commands = list(catalog.iter_commands())
        self.categories = [(name, accent, glyph) for name, accent, glyph, _ in catalog.CATEGORIES]
        self.active_cat: str | None = None
        self.query = ""

        self.status = {"speaking": False, "heard": "", "reply": "", "intent": "", "ts": 0}
        self._status_mtime = 0.0
        self.energy = 0.0
        self.listen = 0.0
        self.dim = 1.0                   # globe brightness: lower while a card is up
        self.ping = 0.0                  # brief flare when a new command is heard
        self.t0 = time.perf_counter()
        self._last = self.t0
        self.boot_start = self.t0
        self.globe: NeuralGlobe | None = None
        self.rows: list = []             # (y0, y1, bg_item, phrase, accent)
        self.hover_row = -1
        self.hover_nav = -1
        self._layout_job = None
        self._toast_job = None
        self.card: dict | None = None    # info card on screen (weather…), see _poll_card
        self._card_mtime = 0.0
        self._card_job = None
        self._card_start = 0.0
        self._card_live: list = []       # its live countdowns as drawn, see _live_texts
        self._card_bar = None            # (line item, x0, x1, y) — shrinking time-left bar
        self._size = (0, 0)
        self._drag_off = None
        self.frame_ms = 0.0              # last globe render time (diagnostics)
        self.history = deque(maxlen=14)  # (clock, heard, intent) — while the HUD is open
        self.by_phrase = {p: (c, a, g, d) for c, a, g, p, d, _ in self.commands}
        self.usage: list = []            # [(phrase, count, last_used)] — command_usage.top()
        self._usage_mtime = 0.0
        self._load_usage()

        try:
            import psutil
            self.psutil = psutil
            psutil.cpu_percent(interval=None)
        except ImportError:
            self.psutil = None

        root.title(TITLE)
        root.configure(bg=BG)
        try:
            if os.path.exists(ICON_FILE):
                root.iconbitmap(ICON_FILE)
        except tk.TclError:
            pass

        self.cv = tk.Canvas(root, bg=BG, highlightthickness=0, bd=0)
        self.cv.pack(fill="both", expand=True)

        self.search = tk.Entry(root, bg=BG, fg=TEXT, insertbackground=CYAN,
                               relief="flat", bd=0, highlightthickness=0,
                               font=self.f_input, selectbackground=CYAN_DIM,
                               selectforeground=WHITE)
        self.search.bind("<KeyRelease>", self._on_search)
        # Embedded widgets always draw above canvas items, so the placeholder has
        # to be a widget stacked over the Entry, not canvas text.
        self.ph_label = tk.Label(root, text="Search commands",
                                 bg=BG, fg=TEXT_FAINT, font=self.f_input, bd=0, padx=0, pady=0,
                                 cursor="xterm")
        self.ph_label.bind("<Button-1>", lambda e: self._focus_search())

        self.list = tk.Canvas(root, bg=PANEL, highlightthickness=0, bd=0,
                              yscrollincrement=self.px(4))
        self.sbar = tk.Canvas(root, bg=PANEL, highlightthickness=0, bd=0, width=self.px(4))

        root.minsize(self.px(900), self.px(600))
        self.fullscreen = False
        self.place_window(fullscreen=FULLSCREEN)

        self._bind_keys()
        self.cv.bind("<Configure>", self._on_configure)
        root.protocol("WM_DELETE_WINDOW", self.close)

        self._poll_status()
        self._poll_signal()
        self._poll_card()
        self._tick_stats()
        self._frame()

    # ── window placement ─────────────────────────────────────────────────────
    def place_window(self, fullscreen: bool) -> None:
        """Full screen on the target monitor, or a centred window on it."""
        r = self.root
        rect = target_monitor_rect()
        if rect is None:
            rect = (0, 0, r.winfo_screenwidth(), r.winfo_screenheight())
        x0, y0, x1, y1 = rect
        mw, mh = x1 - x0, y1 - y0
        w, h = min(self.px(1280), mw - 80), min(self.px(780), mh - 120)
        windowed_geo = f"{w}x{h}+{x0 + (mw - w) // 2}+{y0 + max(20, (mh - h) // 2 - 30)}"
        try:
            u = _user32()
            if not r.winfo_ismapped():
                r.geometry(windowed_geo)
                r.update()                     # the native window must exist first
            hwnd = u.GetParent(r.winfo_id())
            style = u.GetWindowLongPtrW(hwnd, _GWL_STYLE)
            if fullscreen:
                u.SetWindowLongPtrW(hwnd, _GWL_STYLE, style & ~_WS_FRAME)
                u.SetWindowPos(hwnd, None, x0, y0, mw, mh,
                               _SWP_FRAMECHANGED | _SWP_SHOWWINDOW | _SWP_NOZORDER)
            else:
                u.SetWindowLongPtrW(hwnd, _GWL_STYLE, style | _WS_FRAME)
                u.SetWindowPos(hwnd, None, 0, 0, 0, 0, _SWP_FRAMECHANGED | _SWP_NOMOVE
                               | _SWP_NOSIZE | _SWP_NOZORDER)
                r.geometry(windowed_geo)
                _style_titlebar(r)             # re-tint the restored title bar
        except Exception:
            r.geometry(windowed_geo)           # non-Windows / API failure: plain window
            fullscreen = False
        self.fullscreen = fullscreen

    def toggle_fullscreen(self, e=None):
        self.place_window(not self.fullscreen)
        return "break"

    # ── sizing / fonts ────────────────────────────────────────────────────────
    def px(self, v: float) -> int:
        return int(round(v * self.S))

    def _fonts(self):
        fams = set(tkfont.families(self.root))
        hud = "Bahnschrift" if "Bahnschrift" in fams else "Segoe UI"
        cond = "Bahnschrift SemiCondensed" if "Bahnschrift SemiCondensed" in fams else hud
        self.f_title  = tkfont.Font(family=hud, size=24, weight="bold")
        self.f_sub    = tkfont.Font(family=cond, size=10)
        self.f_head   = tkfont.Font(family=hud, size=15, weight="bold")
        self.f_label  = tkfont.Font(family=cond, size=10)
        self.f_body   = tkfont.Font(family=cond, size=12)
        self.f_state  = tkfont.Font(family=hud, size=12, weight="bold")
        self.f_cat    = tkfont.Font(family=hud, size=11, weight="bold")
        self.f_nav    = tkfont.Font(family=hud, size=11)
        self.f_input  = tkfont.Font(family=hud, size=12)
        self.f_phrase = tkfont.Font(family=hud, size=12)
        self.f_desc   = tkfont.Font(family=cond, size=11)
        self.f_gauge  = tkfont.Font(family=hud, size=12, weight="bold")
        self.f_clock  = tkfont.Font(family=hud, size=20, weight="bold")
        self.f_big    = tkfont.Font(family=hud, size=48, weight="bold")

    # ── layout ────────────────────────────────────────────────────────────────
    def _on_configure(self, e):
        if (e.width, e.height) == self._size:
            return
        self._size = (e.width, e.height)
        if self._layout_job:
            self.root.after_cancel(self._layout_job)
        self._layout_job = self.root.after(60, self.layout)

    def _panel(self, x0, y0, x1, y1):
        self.cv.create_polygon(chamfer(x0, y0, x1, y1, self.px(16)), fill=PANEL, outline=LINE)

    def layout(self):
        self._layout_job = None
        cv, px = self.cv, self.px
        W, H = cv.winfo_width(), cv.winfo_height()
        if W < 50 or H < 50:
            return
        cv.delete("all")
        self.hover_nav = -1

        m, foot = px(16), px(30)
        side = int(min(max(W * 0.29, px(270)), px(600)))
        top, bot = m, H - foot - m
        L0, L1 = m, m + side                      # left panel
        R0, R1 = W - m - side, W - m              # right panel

        # ── Centre: title, globe, status ─────────────────────────────────────
        cx = W / 2
        self.center_box = (L1 + m, top, R0 - m, bot)
        cv.create_text(cx, top + px(30), text="J.A.R.V.I.S", fill=CYAN_HI, font=self.f_title)
        cv.create_text(cx, top + px(58), text="Just a rather very intelligent system",
                       fill=TEXT_DIM, font=self.f_sub)
        status_h = px(118)
        g_top, g_bot = top + px(78), bot - status_h
        cw = (R0 - m) - (L1 + m)
        R = max(px(60), min(cw / 2, (g_bot - g_top) / 2) / 1.47)
        gcy = (g_top + g_bot) / 2
        self.globe = NeuralGlobe(cv, cx, gcy, R, px)

        sy = bot - status_h + px(8)
        half = min(cw / 2 - px(10), px(380))
        cv.create_line(cx - half, sy, cx + half, sy, fill=LINE)
        self.st_state = cv.create_text(cx, sy + px(20), text="", font=self.f_state)
        lab_w = px(58)
        self.st_w = 2 * half - lab_w
        for text, ty in (("Heard", sy + px(42)), ("Reply", sy + px(68))):
            cv.create_text(cx - half, ty, text=text, fill=LABEL, font=self.f_body, anchor="nw")
        self.st_heard = cv.create_text(cx - half + lab_w, sy + px(42), text="", fill=TEXT,
                                       font=self.f_body, anchor="nw")
        self.st_reply = cv.create_text(cx - half + lab_w, sy + px(68), text="", fill=TEXT,
                                       font=self.f_body, anchor="nw", width=self.st_w)
        self._st_shown = None
        self.globe_box = (cx, gcy, R, cw)

        # ── Left: modules + telemetry ────────────────────────────────────────
        self._panel(L0, top, L1, bot)
        ix0, ix1 = L0 + px(22), L1 - px(22)
        cv.create_text(ix0, top + px(26), text="CATEGORIES", fill=CYAN_HI,
                       font=self.f_head, anchor="w")
        cv.create_text(ix0, top + px(48), text="Pick one to filter the commands",
                       fill=TEXT_DIM, font=self.f_sub, anchor="w")
        tele_h = px(150)
        n_nav = len(self.categories) + 2            # Frequent, All commands, categories
        nav_top = top + px(68)
        nav_bot = bot - tele_h - px(10)
        self.nav_gap = px(10)                       # between the two views and the categories
        row_h = min(px(36), (nav_bot - nav_top - self.nav_gap) / n_nav)
        self.nav_geom = (ix0, nav_top, ix1, row_h)
        self._draw_nav()
        log_top = nav_top + row_h * n_nav + self.nav_gap + px(14)
        self.log_box = (ix0, log_top, ix1, nav_bot)
        self._draw_log()

        ty = bot - tele_h
        cv.create_line(ix0, ty, ix1, ty, fill=LINE)
        cv.create_text(ix0, ty + px(16), text="System", fill=LABEL,
                       font=self.f_label, anchor="w")
        gy = ty + px(84)
        gw = (ix1 - ix0) / 3
        self.g_cpu = self._gauge(ix0 + gw * 0.5, gy, "CPU")
        self.g_ram = self._gauge(ix0 + gw * 1.5, gy, "RAM")
        self.clock_fmt = "%H:%M:%S" if self.f_clock.measure("00:00:00") <= gw - px(6) else "%H:%M"
        self.clock = cv.create_text(ix0 + gw * 2.5, gy - px(8), text="", fill=CYAN_HI,
                                    font=self.f_clock)
        self.date = cv.create_text(ix0 + gw * 2.5, gy + px(20), text="", fill=TEXT_DIM,
                                   font=self.f_label)

        # ── Right: command database ──────────────────────────────────────────
        self._panel(R0, top, R1, bot)
        jx0, jx1 = R0 + px(22), R1 - px(22)
        cv.create_text(jx0, top + px(26), text="COMMANDS", fill=CYAN_HI,
                       font=self.f_head, anchor="w")
        cv.create_text(jx0, top + px(48), text="Say “Jarvis”, then any of these",
                       fill=TEXT_DIM, font=self.f_sub, anchor="w")
        self.count_txt = cv.create_text(jx1, top + px(26), text="", fill=TEXT_DIM,
                                        font=self.f_label, anchor="e")
        sy0, sy1 = top + px(66), top + px(104)
        cv.create_polygon(chamfer(jx0, sy0, jx1, sy1, px(8)), fill=BG, outline=LINE_HI)
        gx, gy_, gr = jx0 + px(21), (sy0 + sy1) / 2 - px(2), px(5)      # magnifier, drawn: the ⌕ glyph
        cv.create_oval(gx - gr, gy_ - gr, gx + gr, gy_ + gr, outline=LABEL, width=px(2))   # isn't in every font
        cv.create_line(gx + px(4), gy_ + px(4), gx + px(9), gy_ + px(9), fill=LABEL, width=px(2))
        cv.create_window(jx0 + px(42), (sy0 + sy1) / 2, window=self.search, anchor="w",
                         width=jx1 - jx0 - px(110), height=sy1 - sy0 - px(10))
        self.ph_pos = (jx0 + px(44), (sy0 + sy1) / 2)
        if jx1 - jx0 >= px(260):                    # else it runs into the placeholder
            cv.create_text(jx1 - px(14), (sy0 + sy1) / 2, text="Ctrl+F", fill=TEXT_FAINT,
                           font=self.f_label, anchor="e")
        self._update_placeholder()

        ly0 = sy1 + px(14)
        lw, lh = jx1 - jx0 - px(14), max(bot - px(16) - ly0, px(80))
        self.list.configure(width=lw, height=lh)
        cv.create_window(jx0, ly0, window=self.list, anchor="nw", width=lw, height=lh)
        cv.create_window(jx1, ly0, window=self.sbar, anchor="ne", width=px(4), height=lh)
        self.list_w = lw

        # ── Footer ───────────────────────────────────────────────────────────
        fy = H - foot / 2 - px(2)
        cv.create_text(m + px(4), fy, anchor="w", fill=TEXT_FAINT, font=self.f_label,
                       text="Click a command to copy   ·   Ctrl+F search   ·   F11 window   ·   Esc close")
        cv.create_text(W - m - px(4), fy, anchor="e", fill=TEXT_FAINT, font=self.f_label,
                       text="LINKS Mark II")

        self.render_list()
        self._apply_status()
        self._tick_stats(reschedule=False)
        self._draw_card()                 # relayout wiped it; redraw if still showing

    def _gauge(self, x, y, label):
        r, w = self.px(28), self.px(4)
        bb = (x - r, y - r, x + r, y + r)
        self.cv.create_arc(bb, start=-45, extent=270, style="arc", outline=CYAN_DEEP, width=w)
        val = self.cv.create_arc(bb, start=225, extent=0, style="arc", outline=CYAN, width=w)
        txt = self.cv.create_text(x, y - self.px(2), text="--", fill=TEXT, font=self.f_gauge)
        self.cv.create_text(x, y + r - self.px(2), text=label, fill=TEXT_DIM, font=self.f_label)
        return val, txt

    def _set_gauge(self, g, pct):
        val, txt = g
        col = CYAN if pct < 70 else AMBER if pct < 90 else RED
        self.cv.itemconfigure(val, extent=-270 * pct / 100, outline=col)
        self.cv.itemconfigure(txt, text=f"{pct:.0f}%")

    # ── module navigation ─────────────────────────────────────────────────────
    def _draw_nav(self):
        cv, px = self.cv, self.px
        cv.delete("nav")
        x0, y, x1, row_h = self.nav_geom
        counts = {}
        for c, *_ in self.commands:
            counts[c] = counts.get(c, 0) + 1
        items = [("Frequent", FREQ_KEY, AMBER, "★", len(self.usage[:FREQ_TOP_VIEW])),
                 ("All commands", None, CYAN, "◈", len(self.commands))] + \
                [(n, n, a, g, counts.get(n, 0)) for n, a, g in self.categories]
        for i, (label, key, accent, glyph, count) in enumerate(items):
            if i == 2:
                y += self.nav_gap
            on = self.active_cat == key
            tag, mid, h = ("nav", f"nav{i}"), y + row_h / 2, row_h - px(2)
            cv.create_rectangle(x0, y, x1, y + h, width=0, tags=tag + (f"navbg{i}",),
                                fill=mix(PANEL, accent, 0.16) if on
                                else HOVER if i == self.hover_nav else PANEL)
            if on:
                cv.create_rectangle(x0, y, x0 + px(3), y + h, fill=accent, width=0, tags=tag)
            cv.create_text(x0 + px(24), mid, text=glyph, fill=accent, font=self.f_nav, tags=tag)
            cv.create_text(x0 + px(46), mid, text=label, anchor="w", tags=tag,
                           fill=WHITE if on else TEXT, font=self.f_nav)
            cv.create_text(x1 - px(12), mid, text=str(count), anchor="e", tags=tag,
                           fill=TEXT if on else TEXT_FAINT, font=self.f_label)
            cv.tag_bind(f"nav{i}", "<Button-1>", lambda e, k=key: self._set_category(k))
            cv.tag_bind(f"nav{i}", "<Enter>", lambda e, n=i, o=on: self._nav_hover(n, o, True))
            cv.tag_bind(f"nav{i}", "<Leave>", lambda e, n=i, o=on: self._nav_hover(n, o, False))
            y += row_h

    def _nav_hover(self, i, on, inside):
        self.hover_nav = i if inside else -1
        self.cv.configure(cursor="hand2" if inside else "")
        if not on:                                   # the picked row keeps its own fill
            self.cv.itemconfigure(f"navbg{i}", fill=HOVER if inside else PANEL)

    def _draw_log(self):
        cv, px = self.cv, self.px
        cv.delete("log")
        x0, y0, x1, y1 = self.log_box
        if y1 - y0 < px(60):
            return                                  # window too short — skip the log
        cv.create_line(x0, y0, x1, y0, fill=LINE, tags="log")
        cv.create_text(x0, y0 + px(16), text="Recent", fill=LABEL,
                       font=self.f_label, anchor="w", tags="log")
        y = y0 + px(36)
        line_h = px(24)
        if not self.history:
            cv.create_text(x0, y, text="Nothing yet. Say “Jarvis” to begin.",
                           fill=TEXT_FAINT, font=self.f_desc, anchor="nw", tags="log")
            return
        tx = x0 + self.f_label.measure("00:00:00") + px(12)
        for i, (clock, heard, intent) in enumerate(reversed(self.history)):
            if y + line_h > y1:
                break
            fade = max(0.45, 1 - i * 0.09)
            name = "" if intent == "ai" else intent.replace("_", " ")
            room = x1 - tx - (self.f_label.measure(name) + px(14) if name else 0)
            cv.create_text(x0, y, text=clock, fill=mix(PANEL, TEXT_FAINT, fade),
                           font=self.f_label, anchor="nw", tags="log")
            cv.create_text(tx, y, text=self._fit(heard, self.f_desc, room), anchor="nw", tags="log",
                           fill=mix(PANEL, WHITE if i == 0 else TEXT, fade), font=self.f_desc)
            if name:
                cv.create_text(x1, y, text=name, anchor="ne", tags="log",
                               fill=mix(PANEL, LABEL, fade), font=self.f_label)
            y += line_h

    def _set_category(self, key):
        self.active_cat = None if (self.active_cat == key or key is None) else key
        self._draw_nav()
        self.render_list()
        self.list.yview_moveto(0)
        self._draw_scrollbar()

    # ── command list ──────────────────────────────────────────────────────────
    def _matches(self, cat, phrase, desc) -> bool:
        if self.active_cat and self.active_cat != FREQ_KEY and cat != self.active_cat:
            return False
        if not self.query:
            return True
        hay = f"{phrase} {desc} {cat}".lower()
        return all(tok in hay for tok in self.query.lower().split())

    def _section_head(self, y, glyph, name, accent, count) -> float:
        L, px, W = self.list, self.px, self.list_w
        y += px(10)
        L.create_text(px(12), y, text=glyph, fill=accent, font=self.f_cat, anchor="nw")
        L.create_text(px(36), y, text=name, fill=WHITE, font=self.f_cat, anchor="nw")
        tx = px(36) + self.f_cat.measure(name) + px(12)
        ly = y + self.f_cat.metrics("linespace") / 2
        L.create_line(tx, ly, W - px(44), ly, fill=LINE)
        L.create_text(W - px(12), y, text=str(count), fill=TEXT_FAINT, font=self.f_label, anchor="ne")
        return y + self.f_cat.metrics("linespace") + px(8)

    def _command_row(self, y, phrase, desc, accent, meta: str = "") -> float:
        """One clickable command row; `meta` is the ★ FREQUENT use count, on the right."""
        L, px, W = self.list, self.px, self.list_w
        x, right = px(12), W - px(12)
        y0, pad = y, px(6)
        bg = L.create_rectangle(0, 0, 0, 0, fill="", width=0)
        end_x, y = self._draw_phrase(x, y0 + pad, phrase, right)
        meta_below = bool(meta) and end_x + px(16) + self.f_label.measure(meta) > right
        if meta and not meta_below:
            L.create_text(right, y + px(2), text=meta, fill=TEXT_FAINT, font=self.f_label, anchor="ne")
        y += self.f_phrase.metrics("linespace")
        for text, font, fill in ((desc, self.f_desc, TEXT_DIM),
                                 (meta if meta_below else "", self.f_label, TEXT_FAINT)):
            if text:
                bb = L.bbox(L.create_text(x, y + px(1), text=text, fill=fill, font=font, anchor="nw",
                                          width=right - x))
                y = bb[3] if bb else y
        y += pad
        L.coords(bg, 0, y0, W, y)
        L.tag_lower(bg)
        self.rows.append((y0, y, bg, phrase, accent))
        return y + px(1)

    def _freq_rows(self, limit: int) -> list:
        """[(phrase, desc, meta)] of your most-used commands that match the search."""
        out = []
        for phrase, count, last in self.usage:
            if phrase not in self.by_phrase:
                continue
            cat, _, _, desc = self.by_phrase[phrase]
            if not self._matches(cat, phrase, desc):
                continue
            meta = f"{count}×  ·  {command_usage.ago(last)}"
            out.append((phrase, desc, meta))
            if len(out) >= limit:
                break
        return out

    def render_list(self):
        L, px = self.list, self.px
        L.delete("all")
        self.rows, self.hover_row = [], -1
        W = self.list_w
        y, shown = px(6), 0

        freq_view = self.active_cat == FREQ_KEY
        if freq_view or (self.active_cat is None and not self.query):
            freq = self._freq_rows(FREQ_TOP_VIEW if freq_view else FREQ_TOP_ALL)
            if freq:
                y = self._section_head(y, "★", "Frequently used", AMBER, len(freq))
                for phrase, desc, meta in freq:
                    y = self._command_row(y, phrase, desc, AMBER, meta)
                    if freq_view:
                        shown += 1
            elif freq_view:
                L.create_text(W / 2, px(60), text="No history yet", fill=WHITE, font=self.f_cat)
                L.create_text(W / 2, px(86), text="Commands you use show up here, most-used first.",
                              fill=TEXT_DIM, font=self.f_desc)
                y = px(120)

        if not freq_view:
            for name, accent, glyph in self.categories:
                rows = [(p, d) for c, _, _, p, d, _ in self.commands
                        if c == name and self._matches(c, p, d)]
                if not rows:
                    continue
                y = self._section_head(y, glyph, name, accent, len(rows))
                for phrase, desc in rows:
                    y = self._command_row(y, phrase, desc, accent)
                    shown += 1
            if not shown:
                L.create_text(W / 2, px(60), text="No matching commands", fill=WHITE, font=self.f_cat)
                L.create_text(W / 2, px(86), text="Try another word, or press Esc to clear.",
                              fill=TEXT_DIM, font=self.f_desc)
                y = px(120)
        L.configure(scrollregion=(0, 0, W, y + px(10)))
        total = len(self.usage[:FREQ_TOP_VIEW]) if freq_view else len(self.commands)
        self.cv.itemconfigure(self.count_txt, text=str(total) if shown == total else f"{shown} of {total}")
        self._draw_scrollbar()

    # ── ★ FREQUENT ────────────────────────────────────────────────────────────
    def _load_usage(self) -> bool:
        """Re-read command_usage.json if it changed. True when it did."""
        try:
            mt = os.path.getmtime(command_usage.USAGE_FILE)
        except OSError:
            mt = 0.0
        if mt == self._usage_mtime:
            return False
        self._usage_mtime = mt
        try:
            self.usage = command_usage.top(FREQ_TOP_VIEW)
        except Exception:
            self.usage = []
        return True

    def _refresh_usage(self):
        """A command was just counted: update the counts without losing your scroll place."""
        if not self._load_usage() or not hasattr(self, "nav_geom"):
            return
        top = self.list.yview()[0]
        self._draw_nav()
        self.render_list()
        self.list.yview_moveto(top)
        self._draw_scrollbar()

    def _draw_phrase(self, x, y, phrase, right) -> tuple:
        """Phrase with [slots] highlighted amber, wrapped at `right`. Returns (end x, last line y)."""
        L, x0, font = self.list, x, self.f_phrase
        for part in re.findall(r"\[[^\]]+\]\S*\s*|[^\s\[]+\s*", phrase):
            if x > x0 and x + font.measure(part.rstrip()) > right:
                x, y = x0, y + font.metrics("linespace")
            slot = re.match(r"\[[^\]]+\]", part)
            for text, fill in ((slot.group(), AMBER), (part[slot.end():], CYAN_HI)) if slot \
                    else ((part, CYAN_HI),):
                if text:
                    L.create_text(x, y, text=text, fill=fill, font=font, anchor="nw")
                    x += font.measure(text)
        return x, y

    def _row_at(self, y_widget) -> int:
        y = self.list.canvasy(y_widget)
        for i, (y0, y1, *_rest) in enumerate(self.rows):
            if y0 <= y <= y1:
                return i
        return -1

    def _on_list_motion(self, e):
        i = self._row_at(e.y)
        if i == self.hover_row:
            return
        self._clear_hover()
        if i >= 0:
            bg = self.rows[i][2]
            self.list.itemconfigure(bg, fill=HOVER)
            self.list.configure(cursor="hand2")
        self.hover_row = i

    def _clear_hover(self):
        if 0 <= self.hover_row < len(self.rows):
            self.list.itemconfigure(self.rows[self.hover_row][2], fill="")
        self.hover_row = -1
        self.list.configure(cursor="")

    def _on_list_click(self, e):
        i = self._row_at(e.y)
        if i < 0:
            return
        _, _, bg, phrase, accent = self.rows[i]
        self._copy(phrase)
        self.list.itemconfigure(bg, fill=mix(PANEL, accent, 0.35))
        self.root.after(220, lambda: self.list.itemconfigure(
            bg, fill=HOVER if self.hover_row == i else ""))
        self.show_toast(f"Copied “{phrase}”")
        self.ping = max(self.ping, 0.5)

    def _copy(self, text):
        try:
            import pyperclip           # survives this window closing; tk's clipboard doesn't
            pyperclip.copy(text)
        except Exception:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)

    # ── scrolling ─────────────────────────────────────────────────────────────
    def _scroll(self, units):
        self.list.yview_scroll(units, "units")
        self._draw_scrollbar()

    def _draw_scrollbar(self):
        sb = self.sbar
        sb.delete("all")
        top, bot = self.list.yview()
        if bot - top >= 0.999:
            return
        h = sb.winfo_height() or int(self.list.cget("height"))
        w = int(sb.cget("width"))
        y0, y1 = top * h, max(bot * h, top * h + self.px(24))
        sb.create_rectangle(0, y0, w, y1, fill=CYAN_DIM, width=0)

    def _sb_press(self, e):
        top, bot = self.list.yview()
        h = self.sbar.winfo_height() or 1
        frac = e.y / h
        self._drag_off = frac - top if top <= frac <= bot else (bot - top) / 2
        self._sb_drag(e)

    def _sb_drag(self, e):
        if self._drag_off is None:
            return
        h = self.sbar.winfo_height() or 1
        self.list.yview_moveto(max(0.0, e.y / h - self._drag_off))
        self._draw_scrollbar()

    # ── search ────────────────────────────────────────────────────────────────
    def _on_search(self, e=None):
        q = self.search.get().strip()
        self._update_placeholder()
        if q != self.query:
            self.query = q
            self.render_list()
            self.list.yview_moveto(0)
            self._draw_scrollbar()

    def _update_placeholder(self):
        if not hasattr(self, "ph_pos"):
            return
        if self.search.get():
            self.ph_label.place_forget()
        else:
            x, y = self.ph_pos
            self.ph_label.place(x=x, y=y, anchor="w")
            self.ph_label.lift()

    # ── keys ──────────────────────────────────────────────────────────────────
    def _bind_keys(self):
        r = self.root
        r.bind("<Control-f>", lambda e: self._focus_search())
        r.bind("<F11>", self.toggle_fullscreen)
        r.bind("<Escape>", self._on_escape)
        r.bind("<Key>", self._on_any_key)
        L = self.list
        L.bind("<Motion>", self._on_list_motion)
        L.bind("<Leave>", lambda e: self._clear_hover())
        L.bind("<Button-1>", self._on_list_click)
        wheel = lambda e: self._scroll(-15 * int(e.delta / 120))   # noqa: E731
        for w in (L, self.sbar, self.cv):
            w.bind("<MouseWheel>", wheel)
        self.sbar.bind("<Button-1>", self._sb_press)
        self.sbar.bind("<B1-Motion>", self._sb_drag)
        self.sbar.bind("<ButtonRelease-1>", lambda e: setattr(self, "_drag_off", None))
        self.sbar.bind("<Configure>", lambda e: self._draw_scrollbar())

    def _focus_search(self):
        self.search.focus_set()
        self.search.select_range(0, "end")
        return "break"

    def _on_escape(self, e=None):
        if self.card:                         # first Esc dismisses the card, not the HUD
            self.hide_card()
        elif self.search.get():
            self.search.delete(0, "end")
            self._on_search()
        elif self.active_cat:
            self._set_category(None)
        else:
            self.close()

    def _on_any_key(self, e):
        if self.root.focus_get() is self.search:
            return
        k = e.keysym
        nav = {"Up": -10, "Down": 10, "Prior": -80, "Next": 80}
        if k in nav:
            self._scroll(nav[k])
        elif k == "Home":
            self.list.yview_moveto(0)
            self._draw_scrollbar()
        elif k == "End":
            self.list.yview_moveto(1)
            self._draw_scrollbar()
        elif k == "slash":
            self._focus_search()
        elif e.char and e.char.isprintable() and not (e.state & 0x4):
            # Start typing anywhere → goes to search.
            self.search.focus_set()
            self.search.insert("end", e.char)
            self._on_search()

    # ── toast ─────────────────────────────────────────────────────────────────
    def show_toast(self, text):
        cv, px = self.cv, self.px
        cv.delete("toast")
        x0, y0, x1, y1 = self.center_box
        tw = self.f_label.measure(text) + px(40)
        cx, cy = (x0 + x1) / 2, y0 + px(96)
        cv.create_polygon(chamfer(cx - tw / 2, cy - px(15), cx + tw / 2, cy + px(15), px(8)),
                          fill=CARD, outline=CYAN_DIM, tags="toast")
        cv.create_text(cx, cy, text=text, fill=WHITE, font=self.f_label, tags="toast")
        if self._toast_job:
            self.root.after_cancel(self._toast_job)
        self._toast_job = self.root.after(1600, lambda: cv.delete("toast"))

    # ── info card ─────────────────────────────────────────────────────────────
    def _poll_card(self):
        """JARVIS owns .hud_card.json: a new "id" = new card, same id rewritten = update
        (e.g. pinned), file gone = hide. The HUD deletes it when the card times out or
        is dismissed, so JARVIS can tell whether a card is still up."""
        try:
            mt = os.path.getmtime(CARD_FILE)
            if mt != self._card_mtime:
                with open(CARD_FILE, encoding="utf-8") as f:
                    card = json.load(f)
                self._card_mtime = mt                # only once read, so a failed read is retried
                ttl = float(card.get("ttl") or 10)
                age = time.time() - float(card.get("id") or 0)
                same = self.card is not None and self.card.get("id") == card.get("id")
                if same or card.get("pinned") or age < ttl:
                    if not same:
                        self.ping = 1.0
                        self._card_start = time.time() - max(0.0, age)
                    self.card = card
                    self._draw_card()
                    if self._card_job:
                        self.root.after_cancel(self._card_job)
                        self._card_job = None
                    if not card.get("pinned"):
                        left = ttl - (time.time() - self._card_start)
                        self._card_job = self.root.after(max(200, int(left * 1000)), self.hide_card)
                else:
                    self._remove_card_file(card.get("id"))     # stale card from earlier
        except FileNotFoundError:
            if self.card is not None:
                self.hide_card(remove=False)                   # JARVIS took it down
        except (OSError, ValueError):
            pass
        self.root.after(STATUS_POLL_MS, self._poll_card)

    @staticmethod
    def _remove_card_file(card_id) -> None:
        try:
            with open(CARD_FILE, encoding="utf-8") as f:
                if json.load(f).get("id") != card_id:
                    return                                     # a newer card arrived
            os.remove(CARD_FILE)
        except (OSError, ValueError):
            pass

    def hide_card(self, e=None, remove=True):
        if self._card_job:
            self.root.after_cancel(self._card_job)
        self._card_job = None
        if remove and self.card is not None:
            self._remove_card_file(self.card.get("id"))
        self.card = None
        self._card_bar = None
        self.cv.delete("card")

    # Cell formats: "text" | {"t": "text", "color": "red"} | {"until": epoch} (live countdown)
    _CARD_COLORS = None

    def _card_color(self, key, default):
        if self._CARD_COLORS is None:
            CommandCenter._CARD_COLORS = {"red": RED, "amber": AMBER, "green": GREEN,
                                          "dim": TEXT_FAINT, "cyan": CYAN, "white": WHITE}
        return self._CARD_COLORS.get(key, default)

    @staticmethod
    def _countdown(until: float) -> str:
        s = until - time.time()
        if s < 30:
            return "NOW"
        m = int(round(s / 60))
        if m < 60:
            return f"{m} MIN"
        h, m = divmod(m, 60)
        if h < 48:
            return f"{h}H {m:02d}M"
        return f"{h // 24}D {h % 24}H"

    def _cell_text(self, cell):
        if isinstance(cell, dict):
            if "until" in cell:
                return self._countdown(float(cell["until"])), cell.get("color")
            return str(cell.get("t", "")), cell.get("color")
        return str(cell), None

    def _fit(self, text, font, width):
        if width <= 0 or font.measure(text) <= width:
            return text
        while text and font.measure(text + "…") > width:
            text = text[:-1]
        return text.rstrip() + "…"

    def _live_texts(self) -> list:
        """What the card's live countdowns say now: it's only redrawn when one changes."""
        c = self.card or {}
        tables = ([c.get("rows") or [], [[v for _, v in c.get("details") or []]]]
                  + [s.get("rows") or [] for s in c.get("sections") or []])
        return [self._cell_text(cell)[0] for rows in tables for row in rows for cell in row
                if isinstance(cell, dict) and "until" in cell]

    def _draw_card(self):
        cv, px = self.cv, self.px
        cv.delete("card")
        self._card_bar = None
        c = self.card
        if not c or not hasattr(self, "globe_box"):
            return
        T = "card"
        cx, cy, R, cw = self.globe_box
        bx0, by0, bx1, by1 = self.center_box
        area_top, area_bot = by0 + px(72), by1 - px(122)       # keep title + status strip visible
        w = min(cw - px(20), px(660))
        x0, x1 = cx - w / 2, cx + w / 2
        ix0, ix1 = x0 + px(26), x1 - px(26)
        IW = ix1 - ix0
        limit = area_bot - area_top - px(26)                   # usable content height
        row_h = px(26)
        y = px(24)                                             # drawn from y=0, moved into place

        def heading(text, right=""):
            nonlocal y
            cv.create_text(ix0, y, text=text, fill=LABEL, font=self.f_label, anchor="w", tags=T)
            if right:
                cv.create_text(ix1, y, text=right, fill=TEXT_DIM, font=self.f_label, anchor="e", tags=T)
            y += px(12)
            cv.create_line(ix0, y, ix1, y, fill=LINE, tags=T)
            y += px(8)

        def body(text, font=None, fill=TEXT):
            nonlocal y
            font = font or self.f_body
            item = cv.create_text(ix0, y, text=text, fill=fill, font=font, anchor="nw",
                                  width=IW, tags=T)
            bb = cv.bbox(item)
            while bb and bb[3] > limit and len(text) > 40:   # too long for the screen
                text = text[:int(len(text) * 0.85)].rsplit(" ", 1)[0] + "…"
                cv.itemconfigure(item, text=text)
                bb = cv.bbox(item)
            y = (bb[3] if bb else y) + px(10)

        def table(rows, cols=None, colors=None):
            nonlocal y
            if not rows:
                return
            n = max(len(r) for r in rows)
            if cols is None:
                cols = [(0.0, "w")]
                if n >= 2:
                    rights = [(1.0 - 0.15 * k, "e") for k in range(n - 2 if n >= 3 else n - 1)][::-1]
                    cols = cols + ([(0.15, "w")] if n >= 3 else []) + rights
            # A first column followed by left-aligned text is a label (WED, 10:00, 86); followed
            # by numbers it's the content itself (a bus destination, a team).
            labelled = len(cols) > 1 and cols[1][1] == "w"
            for r_i, row in enumerate(rows):
                if y + row_h > limit and r_i < len(rows):
                    cv.create_text(ix0, y + row_h / 2, text=f"+ {len(rows) - r_i} more", anchor="w",
                                   fill=TEXT_FAINT, font=self.f_label, tags=T)
                    y += row_h
                    return
                row_color = (colors or [None] * len(rows))[r_i] if colors and r_i < len(colors) else None
                for k, cell in enumerate(row[:len(cols)]):
                    frac, anchor = cols[k]
                    text, cc = self._cell_text(cell)
                    x = ix0 + IW * frac
                    font = self.f_label if k == 0 and labelled else self.f_phrase
                    if anchor == "w":
                        nxt = cols[k + 1] if k + 1 < len(cols) else (1.0, "e")
                        room = IW * (nxt[0] - frac) - (px(80) if nxt[1] == "e" else px(12))
                        text = self._fit(text, font, room)
                    base = LABEL if k == 0 and labelled else TEXT
                    fill = self._card_color(cc or row_color, base)
                    cv.create_text(x, y + row_h / 2, text=text, fill=fill, anchor=anchor,
                                   font=font, tags=T)
                y += row_h
            y += px(6)

        # header
        title = c.get("title", "")
        cv.create_text(ix0, y, text=title, fill=CYAN_HI, font=self.f_head, anchor="w", tags=T)
        if c.get("pinned"):
            cv.create_text(ix0 + self.f_head.measure(title) + px(14), y, text="●  PINNED",
                           fill=AMBER, font=self.f_label, anchor="w", tags=T)
        cv.create_text(ix1, y, text=c.get("subtitle", ""), fill=TEXT_DIM, font=self.f_label,
                       anchor="e", tags=T)
        y += px(18)
        cv.create_line(ix0, y, ix1, y, fill=LINE_HI, tags=T)
        y += px(14)

        # hero: big number + caption
        if c.get("big"):
            bw = self.f_big.measure(c["big"])
            cv.create_text(ix0, y + px(38), text=c["big"], fill=WHITE, font=self.f_big,
                           anchor="w", tags=T)
            cap, room = c.get("caption", ""), IW - bw - px(18)
            if cap and room >= min(px(160), self.f_head.measure(cap)):
                cv.create_text(ix0 + bw + px(18), y + px(38), text=cap, fill=TEXT,
                               font=self.f_head, anchor="w", width=room, tags=T)
                cap = ""
            y += px(84)
            if cap:                                    # no room beside a long price: below it
                body(cap, self.f_head)
        elif c.get("caption"):
            body(c["caption"], self.f_head if len(c["caption"]) < 60 else self.f_body)

        if c.get("body"):
            body(c["body"])

        details = c.get("details") or []
        if details:
            cw_ = IW / len(details)
            for k, (label, value) in enumerate(details):
                dx = ix0 + cw_ * k
                cv.create_text(dx, y, text=label, fill=LABEL, font=self.f_label,
                               anchor="nw", tags=T)
                vt, vc = self._cell_text(value)
                cv.create_text(dx, y + px(16), text=self._fit(vt, self.f_gauge, cw_ - px(6)),
                               fill=self._card_color(vc, TEXT), font=self.f_gauge, anchor="nw", tags=T)
            y += px(56)

        if c.get("rows"):
            if c.get("rows_title"):
                heading(c["rows_title"])
            else:
                cv.create_line(ix0, y, ix1, y, fill=LINE, tags=T)
                y += px(8)
            table(c["rows"], c.get("cols"), c.get("row_colors"))

        for sec in c.get("sections") or []:
            if y + px(40) > limit:
                break
            y += px(14 if len(c["sections"]) <= 4 else 7)      # a full briefing needs the height
            heading(sec.get("heading", ""), sec.get("right", ""))
            if sec.get("body"):
                body(sec["body"])
            if sec.get("rows"):
                table(sec["rows"], sec.get("cols"), sec.get("row_colors"))

        # time-left bar (static when pinned)
        y += px(6)
        bar_y = y
        y += px(14)
        h = y
        top = min(max(cy - h / 2, area_top), max(area_top, area_bot - h))
        cv.move(T, 0, top)
        bar = cv.create_line(ix0, top + bar_y, ix1, top + bar_y, fill=AMBER if c.get("pinned") else CYAN,
                             width=max(1, px(2)), tags=T)
        if not c.get("pinned"):
            self._card_bar = (bar, ix0, ix1, top + bar_y)
        bg = cv.create_polygon(chamfer(x0, top, x1, top + h, px(16)), fill=CARD, outline=CYAN_DIM, tags=T)
        first = cv.find_withtag(T)[0]
        cv.tag_lower(bg, first)
        cv.tag_bind(T, "<Button-1>", self.hide_card)
        self._card_live = self._live_texts()
        self._update_card_bar()           # drawn full width: without this it flashed full on every redraw

    def _update_card_bar(self):
        if not self._card_bar or not self.card:
            return
        item, bx0, bx1, by = self._card_bar
        ttl = float(self.card.get("ttl") or 10)
        frac = max(0.0, 1.0 - (time.time() - self._card_start) / ttl)
        try:
            self.cv.coords(item, bx0, by, bx0 + (bx1 - bx0) * frac, by)
        except tk.TclError:
            pass

    # ── JARVIS link ───────────────────────────────────────────────────────────
    def _poll_status(self):
        try:
            mt = os.path.getmtime(STATUS_FILE)
            if mt != self._status_mtime:
                with open(STATUS_FILE, encoding="utf-8") as f:
                    new = json.load(f)
                self._status_mtime = mt              # only once read, so a failed read is retried
                heard = (new.get("heard") or "").strip()
                if heard and heard != self.status.get("heard"):
                    self.ping = 1.0
                    stamp = time.strftime("%H:%M:%S", time.localtime(float(new.get("ts") or time.time())))
                    self.history.append((stamp, heard, new.get("intent") or ""))
                    if hasattr(self, "log_box"):
                        self._draw_log()
                self.status.update(new)
                self._apply_status()
                self.root.after(400, self._refresh_usage)      # JARVIS counts it just after
        except (OSError, ValueError):
            pass
        self.root.after(STATUS_POLL_MS, self._poll_status)

    def _speaking(self) -> bool:
        s = self.status
        return bool(s.get("speaking")) and time.time() - float(s.get("ts") or 0) < STALE_SPEAKING_S

    def _listening(self) -> bool:
        s = self.status
        return (bool(s.get("listening")) and not self._speaking()
                and time.time() - float(s.get("ts") or 0) < STALE_LISTENING_S)

    def _apply_status(self):
        if not hasattr(self, "st_state"):
            return
        s, cv = self.status, self.cv
        speaking = self._speaking()
        if speaking:
            cv.itemconfigure(self.st_state, text="●  Speaking", fill=AMBER)
        elif self._listening():
            cv.itemconfigure(self.st_state, text="●  Listening", fill=GREEN)
        elif s.get("thinking") and time.time() - float(s.get("ts") or 0) < STALE_SPEAKING_S:
            cv.itemconfigure(self.st_state, text="●  Thinking", fill=AMBER)
        else:
            cv.itemconfigure(self.st_state, text="●  Standing by", fill=CYAN)
        heard = (s.get("heard") or "").strip()
        reply = " ".join((s.get("reply") or "").split())
        if (heard, reply) == self._st_shown:
            return                                     # runs every second: skip the measuring
        self._st_shown = (heard, reply)
        cv.itemconfigure(self.st_heard, text=self._fit(heard, self.f_body, self.st_w) or "—")
        reply = reply[:300]
        cv.itemconfigure(self.st_reply, text=reply or "—")
        two_lines = 2 * self.f_body.metrics("linespace") + 4
        while len(reply) > 20:                         # at most two lines
            bb = cv.bbox(self.st_reply)
            if not bb or bb[3] - bb[1] <= two_lines:
                break
            reply = reply[:int(len(reply) * 0.92)].rsplit(" ", 1)[0].rstrip(" ,.;…") + "…"
            cv.itemconfigure(self.st_reply, text=reply)

    def _poll_signal(self):
        try:
            if os.path.exists(SIGNAL_FILE):
                with open(SIGNAL_FILE, encoding="utf-8") as f:
                    cmd = f.read().strip()
                os.remove(SIGNAL_FILE)
                if cmd == "close":
                    self.close()
                    return
                if cmd == "focus":
                    self.bring_to_front()
        except OSError:
            pass
        self.root.after(SIGNAL_POLL_MS, self._poll_signal)

    def bring_to_front(self, flare: bool = True):
        r = self.root
        r.deiconify()
        if FULLSCREEN and flare:
            self.place_window(fullscreen=True)
        r.lift()
        r.attributes("-topmost", True)
        r.after(400, lambda: r.attributes("-topmost", False))
        r.focus_force()
        if flare:                                      # re-summoned while open
            self.boot_start = time.perf_counter() - 0.5
            self.ping = 1.0

    # ── periodic ──────────────────────────────────────────────────────────────
    def _tick_stats(self, reschedule=True):
        if hasattr(self, "clock"):
            now = time.localtime()
            self.cv.itemconfigure(self.clock, text=time.strftime(self.clock_fmt, now))
            self.cv.itemconfigure(self.date, text=time.strftime("%a %d %b", now).upper())
            if self.psutil:
                self._set_gauge(self.g_cpu, self.psutil.cpu_percent(interval=None))
                self._set_gauge(self.g_ram, self.psutil.virtual_memory().percent)
            self._apply_status()       # lets a stale "speaking" flag fall back to standby
            if self.card and self._live_texts() != self._card_live:
                self._draw_card()      # live countdowns (bus, deadlines)
        if reschedule:
            self.root.after(1000, self._tick_stats)

    def _hidden(self) -> bool:
        """Nobody can see the globe: PC locked, or the foreground window covers the
        HUD's whole monitor (a game, a maximised app on the same screen). Checked once
        a second — the Win32 calls are cheap but not free."""
        now = time.monotonic()
        if now - getattr(self, "_hid_at", 0.0) < 1.0:
            return self._hid
        self._hid_at, self._hid = now, False
        try:
            u = ctypes.windll.user32
            desk = u.OpenInputDesktop(0, False, 0x0100)          # DESKTOP_SWITCHDESKTOP
            if not desk:
                self._hid = True                                  # locked / secure desktop
                return True
            u.CloseDesktop(desk)
            me = u.GetParent(self.root.winfo_id())
            fg = u.GetForegroundWindow()
            if not fg or fg == me:
                return False
            if u.MonitorFromWindow(fg, 2) != u.MonitorFromWindow(me, 2):
                return False                                      # other screen: still visible
            from ctypes import wintypes as W
            mine, theirs = W.RECT(), W.RECT()
            u.GetWindowRect(me, ctypes.byref(mine))
            u.GetWindowRect(fg, ctypes.byref(theirs))
            self._hid = (theirs.left <= mine.left and theirs.top <= mine.top
                         and theirs.right >= mine.right and theirs.bottom >= mine.bottom)
        except Exception:
            self._hid = False
        return self._hid

    def _frame(self):
        now = time.perf_counter()
        dt, self._last = min(now - self._last, 0.1), now
        if self.root.state() == "iconic" or self._hidden():
            self.root.after(FRAME_HIDDEN_MS, self._frame)
            return
        target = 1.0 if self._speaking() else 0.0
        rate = 4.0 if target > self.energy else 1.6          # snap up, ease down
        self.energy += (target - self.energy) * min(1.0, dt * rate)
        self.ping = max(0.0, self.ping - dt * 1.4)
        energy = min(1.0, self.energy + self.ping * 0.6)
        ltarget = 1.0 if self._listening() else 0.0
        self.listen += (ltarget - self.listen) * min(1.0, dt * (5.0 if ltarget else 2.5))
        self.dim += ((0.35 if self.card else 1.0) - self.dim) * min(1.0, dt * 5.0)
        self._update_card_bar()
        if self.globe:
            try:
                t0 = time.perf_counter()
                self.globe.animate(now - self.t0, dt, energy, (now - self.boot_start) / 1.2,
                                   self.listen, self.dim)
                self.frame_ms = (time.perf_counter() - t0) * 1000
            except tk.TclError:
                pass   # mid-relayout
        spent = int((time.perf_counter() - now) * 1000)
        busy = (energy > 0.02 or self.listen > 0.02 or now - self.boot_start < 1.5
                or (self.card is not None and time.time() - getattr(self, "_card_start", 0) < 1.5))
        self.root.after(max(5, (FRAME_MS if busy else FRAME_IDLE_MS) - spent), self._frame)

    def close(self):
        _remove_own_pid_file()
        self.root.destroy()


def main():
    if _other_instance_running():
        _write_atomic(SIGNAL_FILE, "focus")      # bring the open one forward instead
        return
    _enable_dpi_awareness()
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Jarvis.CommandCenter")
    except Exception:
        pass
    _write_atomic(PID_FILE, str(os.getpid()))
    try:
        if os.path.exists(SIGNAL_FILE):
            os.remove(SIGNAL_FILE)                # stale signal from a previous run
    except OSError:
        pass

    root = tk.Tk()
    _style_titlebar(root)
    app = CommandCenter(root)
    root.after(50, lambda: app.bring_to_front(flare=False))
    try:
        root.mainloop()
    finally:
        _remove_own_pid_file()


if __name__ == "__main__":
    main()
