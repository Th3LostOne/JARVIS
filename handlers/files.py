"""Find files by name ("find my subnetting assignment") and summarise documents with
Ollama ("summarise my latest download", "summarise it" after a find).

Search: FILE_SEARCH_DIRS (Desktop, Documents, Downloads, OneDrive…), names only, a few
seconds at most. Text: PDF (pypdf), Word/PowerPoint (their XML, no extra package),
plain text and code. Everything stays on this PC.
"""
import difflib
import os
import re
import subprocess
import time
import zipfile

import state
from config import FILE_SEARCH_DIRS
from logging_config import log
from tts import speak, show_or_say

_SKIP_DIRS = {"node_modules", ".git", "__pycache__", "appdata", "site-packages", "venv", ".venv",
              "$recycle.bin", ".cache", "cache", "temp", "tmp", ".vs", ".idea", "bin", "obj", "build", "dist"}
_STOP = {"my", "the", "a", "an", "file", "files", "document", "doc", "for", "of", "on", "in", "called", "named",
         "that", "this", "from"}
_TEXT_EXT = {".txt", ".md", ".py", ".java", ".c", ".cpp", ".cs", ".js", ".ts", ".html", ".css", ".json",
             ".csv", ".log", ".ini", ".cfg", ".xml", ".yml", ".yaml", ".sql", ".ps1", ".bat", ".sh", ".rtf"}
_KIND_WORDS = {"pdf": (".pdf",), "word": (".docx", ".doc"), "powerpoint": (".pptx", ".ppt"),
               "slides": (".pptx", ".ppt"), "presentation": (".pptx", ".ppt"), "spreadsheet": (".xlsx", ".xls", ".csv"),
               "excel": (".xlsx", ".xls"), "picture": (".png", ".jpg", ".jpeg", ".heic"),
               "photo": (".png", ".jpg", ".jpeg", ".heic"), "screenshot": (".png", ".jpg"),
               "video": (".mp4", ".mkv", ".mov"), "packet tracer": (".pkt",), "capture": (".pcap", ".pcapng")}
_CHUNK = 7000          # Ollama's default context: keep each prompt under ~8,000 chars
_MAX_CHUNKS = 6

last_found: str | None = None


# ── Search ────────────────────────────────────────────────────────────────────
def _roots() -> list:
    seen, out = set(), []
    for d in FILE_SEARCH_DIRS:
        real = os.path.normcase(os.path.realpath(d))
        if os.path.isdir(d) and real not in seen:
            seen.add(real)
            out.append(d)
    return out


def _words(text: str) -> list:
    return [w for w in re.findall(r"[a-z0-9]+", text.lower()) if w not in _STOP]


def _score(query_words: list, name: str) -> float:
    stem = os.path.splitext(name)[0].lower()
    name_words = re.findall(r"[a-z0-9]+", re.sub(r"([a-z])([A-Z0-9])", r"\1 \2", os.path.splitext(name)[0]).lower())
    if not name_words:
        return 0.0
    hits = 0.0
    for q in query_words:
        if q in name_words:
            hits += 1
        elif any(w.startswith(q) or q.startswith(w) and len(w) >= 3 for w in name_words):
            hits += 0.8
        elif difflib.get_close_matches(q, name_words, n=1, cutoff=0.8):
            hits += 0.6
        elif len(q) >= 4 and q in stem:
            hits += 0.5
    return hits / len(query_words)


def find_files(query: str, limit: int = 8, budget_s: float = 4.0) -> list:
    """[(score, mtime, path)] best first. Names only; stops after budget_s."""
    words = _words(query)
    exts = ()
    for kw, e in _KIND_WORDS.items():
        if re.search(rf"\b{kw}s?\b", query.lower()):
            exts = e
            words = [w for w in words if w not in kw.split() and w.rstrip("s") not in kw.split()]
    if not words and not exts:
        return []
    found, t0 = [], time.time()
    for root in _roots():
        for dirpath, dirnames, filenames in os.walk(root):
            dirnames[:] = [d for d in dirnames if d.lower() not in _SKIP_DIRS and not d.startswith(".")]
            if dirpath[len(root):].count(os.sep) >= 6:
                dirnames[:] = []
            for fn in filenames:
                if exts and not fn.lower().endswith(exts):
                    continue
                s = _score(words, fn) if words else 1.0
                if s >= 0.6:
                    p = os.path.join(dirpath, fn)
                    try:
                        found.append((s, os.path.getmtime(p), p))
                    except OSError:
                        pass
            if time.time() - t0 > budget_s:
                break
    best = {}
    for s, m, p in found:
        best.setdefault(os.path.normcase(p), (s, m, p))
    # Score first; among equal scores the newest file wins.
    return sorted(best.values(), key=lambda x: (round(x[0], 1), x[1]), reverse=True)[:limit]


def _spoken_name(path: str) -> str:
    return os.path.splitext(os.path.basename(path))[0].replace("_", " ").replace("-", " ")


def _where(path: str) -> str:
    parent = os.path.basename(os.path.dirname(path))
    return parent or os.path.dirname(path)


def _ago(mtime: float) -> str:
    days = int((time.time() - mtime) // 86400)
    return "today" if days == 0 else "yesterday" if days == 1 else f"{days} days ago" if days < 60 \
        else time.strftime("%b %Y", time.localtime(mtime))


def handle_find_file(query: str) -> None:
    global last_found
    hits = find_files(query)
    if not hits:
        speak(f"I couldn't find a file matching {query}.")
        return
    last_found = hits[0][2]
    top = hits[0][2]
    msg = f"Found {_spoken_name(top)} in {_where(top)}, changed {_ago(hits[0][1])}."
    if len(hits) > 1:
        msg += f" And {len(hits) - 1} other match{'es' * (len(hits) > 2)}."
    msg += " Say open it, or summarise it."
    rows = [[os.path.basename(p), _where(p), _ago(m)] for s, m, p in hits]
    show_or_say(msg, {"title": "FILES", "subtitle": query.upper()[:40], "rows": rows,
                      "row_colors": ["amber"], "cols": [[0, "w"], [0.62, "w"], [1.0, "e"]], "text": msg})
    log.info(f"find {query!r}: {[p for _, _, p in hits]}")


def handle_open_found(action: str = "open") -> None:
    if not last_found or not os.path.exists(last_found):
        speak("Find a file first. Say find my, then its name.")
        return
    if action == "folder":
        subprocess.Popen(["explorer", "/select,", last_found])
        return
    if last_found.lower().endswith((".exe", ".msi", ".bat", ".cmd", ".ps1", ".vbs", ".scr")):
        speak("That's a program. I'll show it rather than run it.")
        subprocess.Popen(["explorer", "/select,", last_found])
        return
    speak(f"Opening {_spoken_name(last_found)}.")
    os.startfile(last_found)


# ── Text extraction ───────────────────────────────────────────────────────────
def _xml_text(z: zipfile.ZipFile, names: list) -> str:
    out = []
    for n in names:
        xml = z.read(n).decode("utf-8", errors="replace")
        xml = re.sub(r"</w:p>|</a:p>", "\n", xml)
        out.append(re.sub(r"<[^>]+>", "", xml))
    import html
    return html.unescape("\n".join(out))


def extract_text(path: str, max_chars: int = _CHUNK * _MAX_CHUNKS) -> str:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        from pypdf import PdfReader
        reader = PdfReader(path)
        out = []
        for page in reader.pages:
            out.append(page.extract_text() or "")
            if sum(map(len, out)) > max_chars:
                break
        text = "\n".join(out)
    elif ext == ".docx":
        with zipfile.ZipFile(path) as z:
            text = _xml_text(z, ["word/document.xml"])
    elif ext == ".pptx":
        with zipfile.ZipFile(path) as z:
            slides = sorted((n for n in z.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                            key=lambda n: int(re.search(r"\d+", n.rsplit("/", 1)[1]).group()))
            text = _xml_text(z, slides)
    elif ext in _TEXT_EXT:
        with open(path, encoding="utf-8", errors="replace") as f:
            text = f.read(max_chars + 1)
    else:
        raise ValueError(ext or "no extension")
    return re.sub(r"[ \t]+", " ", re.sub(r"\n{3,}", "\n\n", text)).strip()[:max_chars]


# ── Summaries ─────────────────────────────────────────────────────────────────
def summarize_text(text: str, what: str = "document", spoken: bool = True) -> str | None:
    """Map-reduce over ≤_CHUNK pieces so long texts fit Ollama's default context."""
    from handlers.ai_handler import ask_ai          # lazy: handlers don't import each other at load
    style = ("in three or four short spoken sentences. Plain text, no lists, no markdown"
             if spoken else "as a few short bullet points with the key ideas, terms and anything to remember")
    chunks = [text[i:i + _CHUNK] for i in range(0, len(text), _CHUNK)][:_MAX_CHUNKS]
    state.ai_processing = True
    try:
        if len(chunks) == 1:
            return ask_ai(f"Summarise this {what} {style}:\n\n{chunks[0]}")
        notes = []
        for i, c in enumerate(chunks, 1):
            r = ask_ai(f"Part {i} of {len(chunks)} of a {what}. List its key points in a few short lines:\n\n{c}")
            if not r or r.startswith("AI is offline"):
                return r
            notes.append(r)
        return ask_ai(f"These are notes on each part of a {what}. Summarise the whole thing {style}:\n\n"
                      + "\n\n".join(notes)[:_CHUNK])
    finally:
        state.ai_processing = False


def handle_summarize_file(which: str = "latest") -> None:
    if which == "latest":
        from handlers.apps import latest_download     # lazy, like routines.py
        path = latest_download()
        if not path:
            speak("Your downloads folder is empty.")
            return
    elif which == "last":
        path = last_found
        if not path:
            speak("Find a file first. Say find my, then its name.")
            return
    else:
        hits = find_files(which, limit=1)
        if not hits:
            speak(f"I couldn't find a file matching {which}.")
            return
        path = hits[0][2]
    name = _spoken_name(path)
    try:
        text = extract_text(path)
    except ValueError as e:
        speak(f"I can't read {e} files. PDFs, Word, PowerPoint and text files work.")
        return
    except Exception as e:
        log.error(f"Couldn't read {path}: {e}", exc_info=True)
        speak(f"I couldn't read {name}.")
        return
    if len(text) < 40:
        speak(f"{name} has almost no text in it. If it's a scan, I can't read that.")
        return
    speak(f"Reading {name}.")
    summary = summarize_text(text)
    if not summary or state.superseded():
        return
    show_or_say(summary, {"title": "SUMMARY", "subtitle": os.path.splitext(path)[1].upper().lstrip("."),
                          "caption": os.path.basename(path), "body": summary, "text": summary})
