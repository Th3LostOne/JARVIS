"""Screen text and page summaries — all local except fetching the page itself.

OCR: Windows' built-in text recognition (Windows.Media.Ocr through the winrt
packages), on a capture of the focused window or its monitor.
"Read this window", "copy the text from my screen", "explain the error on my screen".

Summaries: the address of the active Brave tab is read through UI Automation
(no focus change). YouTube → the video's captions; any other page → its text.
Pages that need a login (Brightspace…) can't be fetched, so the visible part of
the Brave window is read with OCR instead. Ollama writes the summary.
"""
import asyncio
import ctypes
import html
import logging
import re
import time
import urllib.parse
from ctypes import wintypes as W
from html.parser import HTMLParser

import requests

import state
from tts import speak

log = logging.getLogger("JARVIS")

_SPEAK_CHARS = 450               # longer text is cut short when read aloud
_AI_CHARS = 8000                 # ~2,000 tokens: fits Ollama's default context with room to answer
_UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36"

_u32 = ctypes.windll.user32


# ── Capture ───────────────────────────────────────────────────────────────────
class _RECT(ctypes.Structure):
    _fields_ = [("left", W.LONG), ("top", W.LONG), ("right", W.LONG), ("bottom", W.LONG)]


class _MONITORINFO(ctypes.Structure):
    _fields_ = [("cbSize", W.DWORD), ("rcMonitor", _RECT), ("rcWork", _RECT), ("dwFlags", W.DWORD)]


def _per_monitor_dpi():
    """Thread-level per-monitor DPI awareness, so rectangles are real pixels on scaled screens."""
    try:
        return _u32.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
    except Exception:
        return None


def _window_rect(hwnd) -> tuple | None:
    r = _RECT()
    # DWMWA_EXTENDED_FRAME_BOUNDS: the visible frame (GetWindowRect includes invisible borders)
    if ctypes.windll.dwmapi.DwmGetWindowAttribute(W.HWND(hwnd), 9, ctypes.byref(r), ctypes.sizeof(r)) != 0:
        if not _u32.GetWindowRect(W.HWND(hwnd), ctypes.byref(r)):
            return None
    if r.right - r.left < 20 or r.bottom - r.top < 20:
        return None
    return r.left, r.top, r.right, r.bottom


def _monitor_rect(hwnd) -> tuple:
    mon = _u32.MonitorFromWindow(W.HWND(hwnd), 2)          # MONITOR_DEFAULTTONEAREST
    mi = _MONITORINFO()
    mi.cbSize = ctypes.sizeof(mi)
    _u32.GetMonitorInfoW(mon, ctypes.byref(mi))
    m = mi.rcMonitor
    return m.left, m.top, m.right, m.bottom


def capture(target: str = "window", hwnd=None):
    """PIL image of the focused window ("window") or the monitor it's on ("screen")."""
    from PIL import ImageGrab
    old = _per_monitor_dpi()
    try:
        hwnd = hwnd or _u32.GetForegroundWindow()
        if not hwnd:
            return None
        if _u32.IsIconic(W.HWND(hwnd)):
            return None
        box = _monitor_rect(hwnd) if target == "screen" else _window_rect(hwnd)
        if not box:
            return None
        return ImageGrab.grab(bbox=box, all_screens=True)
    finally:
        if old:
            _u32.SetThreadDpiAwarenessContext(old)


def _window_title(hwnd) -> str:
    buf = ctypes.create_unicode_buffer(512)
    _u32.GetWindowTextW(W.HWND(hwnd), buf, 512)
    return buf.value


# ── OCR ───────────────────────────────────────────────────────────────────────
def ocr_available() -> bool:
    try:
        from winrt.windows.media.ocr import OcrEngine
        return OcrEngine.try_create_from_user_profile_languages() is not None
    except Exception:
        return False


async def _ocr_async(img) -> str:
    from winrt.windows.graphics.imaging import BitmapPixelFormat, SoftwareBitmap
    from winrt.windows.media.ocr import OcrEngine
    from winrt.windows.storage.streams import DataWriter
    limit = OcrEngine.max_image_dimension
    if max(img.size) > limit:
        img.thumbnail((limit, limit))
    if min(img.size) < 600:                               # small text reads better scaled up
        img = img.resize((img.width * 2, img.height * 2))
    w = DataWriter()
    w.write_bytes(img.convert("RGBA").tobytes("raw", "BGRA"))
    bmp = SoftwareBitmap.create_copy_from_buffer(w.detach_buffer(), BitmapPixelFormat.BGRA8,
                                                 img.width, img.height)
    engine = OcrEngine.try_create_from_user_profile_languages()
    if engine is None:
        raise RuntimeError("no OCR language installed")
    res = await engine.recognize_async(bmp)
    return "\n".join(line.text for line in res.lines)


def ocr(img) -> str:
    return asyncio.run(_ocr_async(img)).strip()


def _tidy(text: str) -> str:
    return re.sub(r"[ \t]+", " ", text).strip()


def _ask(prompt: str) -> str | None:
    from handlers.ai_handler import ask_ai              # lazy: keeps handlers decoupled at import
    state.ai_processing = True
    try:
        return ask_ai(prompt)
    finally:
        state.ai_processing = False


_SCREEN_PROMPTS = {
    "summarize": "Summarise this text from my screen in two or three short spoken sentences. "
                 "Plain text, no lists:\n\n",
    "explain":   "This text is from my screen. If it shows an error, say in plain words what went "
                 "wrong and the most likely fix. Otherwise explain what it says. Keep it short, "
                 "spoken style, no lists:\n\n",
}


def handle_screen_text(action: str = "read", target: str = "window") -> None:
    """action: read | copy | summarize | explain. target: window | screen."""
    try:
        img = capture(target)
        if img is None:
            speak("I can't see a window to read.")
            return
        text = _tidy(ocr(img))
    except ImportError:
        speak("Screen reading needs the Windows OCR packages. Run the installer again.")
        return
    except Exception as e:
        log.warning(f"OCR failed: {type(e).__name__}: {e}")
        speak("I couldn't read the screen.")
        return
    where = "on your screen" if target == "screen" else "in that window"
    if not text:
        speak(f"I don't see any text {where}.")
        return
    log.info(f"OCR {target}: {len(text)} chars")
    if action == "copy":
        import pyperclip
        pyperclip.copy(text)
        speak(f"Copied {len(text.split())} words {where}.")
    elif action in _SCREEN_PROMPTS:
        speak("Reading it." if action == "summarize" else "Let me look.")
        reply = _ask(_SCREEN_PROMPTS[action] + text[:_AI_CHARS])
        speak(reply or "I couldn't get an answer from the AI.")
    else:
        flat = " ".join(text.split("\n"))
        if len(flat) > _SPEAK_CHARS:
            cut = flat[:_SPEAK_CHARS].rsplit(" ", 1)[0]
            src = "from my screen" if target == "screen" else "from this window"
            speak(f"{cut}… That's the start. Say copy the text {src} for all of it.")
        else:
            speak(flat)


# ── Brave tab → summary ───────────────────────────────────────────────────────
def brave_tab() -> tuple | None:
    """(url, title, hwnd) of the front-most Brave window's active tab, or None."""
    import uiautomation as auto
    with auto.UIAutomationInitializerInThread():
        for w in auto.GetRootControl().GetChildren():      # top of the z-order first
            if w.ClassName != "Chrome_WidgetWin_1" or not w.Name.endswith("Brave"):
                continue
            bar = w.EditControl(searchDepth=12, Name="Address and search bar")
            if not bar.Exists(1, 0.1):
                continue
            url = (bar.GetValuePattern().Value or "").strip()
            if not url:
                continue
            if not re.match(r"[a-z]+://", url):
                url = "https://" + url
            title = re.sub(r"\s+-\s+Brave$", "", w.Name)
            return url, title, w.NativeWindowHandle
    return None


def youtube_id(url: str) -> str | None:
    p = urllib.parse.urlparse(url)
    host = p.netloc.lower().removeprefix("www.").removeprefix("m.")
    if host == "youtu.be":
        return p.path.strip("/").split("/")[0] or None
    if host.endswith("youtube.com"):
        if p.path == "/watch":
            return (urllib.parse.parse_qs(p.query).get("v") or [None])[0]
        m = re.match(r"/(?:shorts|live|embed)/([\w-]{6,})", p.path)
        if m:
            return m.group(1)
    return None


def _transcript(video_id: str) -> str | None:
    from youtube_transcript_api import YouTubeTranscriptApi
    api = YouTubeTranscriptApi()
    try:
        fetched = api.fetch(video_id, languages=["en", "en-US", "en-GB", "en-CA"])
    except Exception:
        # No English captions: take whatever there is, translated to English if YouTube can.
        tl = api.list(video_id)
        t = next(iter(tl))
        fetched = (t.translate("en") if t.is_translatable and t.language_code != "en" else t).fetch()
    return " ".join(s.text.replace("\n", " ") for s in fetched).strip() or None


class _TextOnly(HTMLParser):
    # Only tags that always close — an unclosed <nav> would hide the rest of the page.
    _SKIP = {"script", "style", "noscript", "svg", "template", "title"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts, self._skip = [], 0

    def handle_starttag(self, tag, attrs):
        if tag in self._SKIP:
            self._skip += 1

    def handle_endtag(self, tag):
        if tag in self._SKIP and self._skip:
            self._skip -= 1

    def handle_data(self, data):
        if not self._skip and data.strip():
            self.parts.append(data.strip())


def page_text(url: str) -> str | None:
    r = requests.get(url, headers={"User-Agent": _UA}, timeout=10)
    if r.status_code in (403, 429):        # some sites (Wikipedia) refuse browser look-alikes
        r = requests.get(url, headers={"User-Agent": "JARVIS/2.0 (personal voice assistant)"}, timeout=10)
    if r.status_code != 200 or "html" not in r.headers.get("Content-Type", ""):
        return None
    p = _TextOnly()
    p.feed(r.text)
    # keep sentence-like runs; menus and buttons are short fragments
    text = " ".join(x for x in p.parts if len(x) > 40 or x.endswith((".", "!", "?")))
    return html.unescape(text) if len(text) > 400 else None


def _sample(text: str, limit: int = _AI_CHARS) -> str:
    """Start, middle and end of a long text — a long video's point is rarely all in minute one."""
    if len(text) <= limit:
        return text
    third = limit // 3
    mid = len(text) // 2
    return f"{text[:third]} … {text[mid - third // 2: mid + third // 2]} … {text[-third:]}"


def handle_summarize_tab(kind: str = "auto") -> None:
    try:
        tab = brave_tab()
    except Exception as e:
        log.warning(f"Brave tab lookup failed: {type(e).__name__}: {e}")
        tab = None
    if not tab:
        speak("I can't find an open Brave tab.")
        return
    url, title, hwnd = tab
    vid = youtube_id(url)
    log.info(f"Summarise tab: {title!r} ({urllib.parse.urlparse(url).netloc})")
    text, what = None, "page"
    try:
        if vid:
            what = "video"
            speak("Getting the video's captions.")
            text = _transcript(vid)
        else:
            speak("Reading the page.")
            text = page_text(url)
    except Exception as e:
        log.info(f"Fetch for summary failed ({type(e).__name__}: {e}) — trying the screen.")
        text = None
    if not text:
        if vid:
            speak("That video has no captions I can read.")
            return
        try:                                              # login pages: read what's visible
            img = capture("window", hwnd)
            text = _tidy(ocr(img)) if img else None
        except Exception as e:
            log.warning(f"OCR fallback failed: {e}")
        if not text or len(text) < 100:
            speak("I couldn't read that page.")
            return
        what = "visible part of the page"
    prompt = (f"Summarise this {'YouTube video transcript' if vid else what} titled \"{title}\" "
              "in three to five short spoken sentences: what it's about and the key points. "
              "Plain text, no lists, no intro like 'this video'.\n\n" + _sample(text))
    reply = _ask(prompt)
    speak(reply or "I couldn't get a summary from the AI.")
