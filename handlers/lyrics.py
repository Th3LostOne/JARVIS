"""Synced lyrics on the Command Center, following Spotify. Words come from LRCLIB (free, no key)."""
import logging
import re
import textwrap
import threading
import time

import requests

from tts import speak
import state

log = logging.getLogger("JARVIS")
_API = "https://lrclib.net/api"
_UA = {"User-Agent": "JARVIS/2.0"}
_RESYNC = 5                # seconds between looks at where Spotify is
_LEAD_MS = 250             # show a line this early: the screen takes a moment to draw
_WRAP = 52
_gen = 0
_gen_lock = threading.Lock()


def parse_lrc(text: str) -> list:
    """[(ms, line)] from LRC text, in order. A line may carry several times."""
    out = []
    for raw in (text or "").splitlines():
        times = re.findall(r"\[(\d+):(\d{1,2}(?:\.\d+)?)\]", raw)
        line = re.sub(r"\[[^\]]*\]", "", raw).strip()
        out += [(int((int(m) * 60 + float(s)) * 1000), line) for m, s in times]
    return sorted(out, key=lambda x: x[0])


def line_at(lines: list, ms: float) -> int:
    """Index of the line being sung at `ms` (-1 before the first)."""
    idx = -1
    for i, (t, _) in enumerate(lines):
        if t > ms:
            break
        idx = i
    return idx


def lyrics_card(track: dict, lines: list, idx: int) -> dict:
    rows, colors = [], []

    def add(i: int, color: str | None) -> None:
        text = (lines[i][1] or "♪") if 0 <= i < len(lines) else ""
        for part in textwrap.wrap(text, _WRAP) or [" "]:
            rows.append([part])
            colors.append(color)

    for i in range(idx - 2, idx + 5):
        add(i, "cyan" if i == idx else "dim" if i < idx else None)
    return {"title": track["title"][:34].upper(), "subtitle": track["artist"][:30].upper(), "rows": rows[:10],
            "row_colors": colors[:10], "cols": [[0.0, "w"]], "text": f"Lyrics for {track['title']}."}


def _now(sp) -> dict | None:
    """What Spotify is playing: {id, title, artist, album, secs, ms, playing, at}."""
    pb = sp.current_playback()
    item = (pb or {}).get("item")
    if not item or not item.get("artists"):          # nothing, or a podcast
        return None
    return {"id": item.get("uri"), "title": item["name"], "artist": item["artists"][0]["name"],
            "album": item["album"]["name"], "secs": round(item["duration_ms"] / 1000),
            "ms": pb.get("progress_ms") or 0, "playing": bool(pb.get("is_playing")), "at": time.time()}


def find_lyrics(track: dict) -> dict | None:
    """{"synced": [...], "plain": str} or None. An exact match first, then a search that
    only accepts a recording of the same length (a live version is timed differently)."""
    q = {"artist_name": track["artist"], "track_name": track["title"]}
    r = requests.get(f"{_API}/get", headers=_UA, timeout=10,
                     params={**q, "album_name": track["album"], "duration": track["secs"]})
    hits = [r.json()] if r.status_code == 200 else []
    if not hits or not hits[0].get("syncedLyrics"):
        name = re.sub(r"\s*[-(\[].*$", "", track["title"]) or track["title"]       # "(feat. …)", "- Remastered"
        r = requests.get(f"{_API}/search", headers=_UA, timeout=10, params={**q, "track_name": name})
        r.raise_for_status()
        near = [h for h in r.json() if abs((h.get("duration") or 0) - track["secs"]) <= 3]
        hits = [h for h in near if h.get("syncedLyrics")] or hits or near
    if not hits:
        return None
    h = hits[0]
    if h.get("instrumental"):
        return {"synced": [], "plain": "", "instrumental": True}
    return {"synced": parse_lrc(h.get("syncedLyrics") or ""), "plain": h.get("plainLyrics") or ""}


def _missing_text(track: dict, found: dict | None) -> str:
    if found and found.get("instrumental"):
        return f"{track['title']} is an instrumental."
    return f"I couldn't find timed lyrics for {track['title']}."


def _follow(gen: int, sp, track: dict, lines: list, card_id: float, hud_opened: float | None) -> None:
    """Keep the card in step with Spotify until it's dismissed, replaced, or a game starts."""
    import hud_bridge
    shown, drawn = None, time.time()
    paused_since = None
    while gen == _gen:
        time.sleep(0.12)
        if state.game_active:
            hud_bridge.hide_card()
            break
        if time.time() - track["at"] > _RESYNC:
            try:
                cur = _now(sp)
            except Exception as e:
                log.debug(f"Lyrics: Spotify check failed: {type(e).__name__}")
                track["at"], track["ms"] = time.time(), track["ms"] + (
                    (time.time() - track["at"]) * 1000 if track["playing"] else 0)
                cur = track
            if cur is None:
                hud_bridge.hide_card()
                break
            if cur["id"] != track["id"]:
                try:
                    found = find_lyrics(cur)
                except Exception as e:
                    log.warning(f"Lyrics lookup failed: {type(e).__name__}")
                    found = None
                lines = (found or {}).get("synced") or [(0, _missing_text(cur, found))]
                shown = None
            track = cur
        paused_since = None if track["playing"] else paused_since or time.time()
        if paused_since and time.time() - paused_since > 60:
            hud_bridge.hide_card()
            break
        ms = track["ms"] + ((time.time() - track["at"]) * 1000 if track["playing"] else 0)
        idx = line_at(lines, ms + _LEAD_MS)
        if idx == shown and time.time() - drawn < 15:
            continue
        cur_card = hud_bridge.card_on_screen()
        if not cur_card or cur_card.get("id") != card_id:
            break                                    # dismissed, or something else is up
        if not hud_bridge.update_card(lyrics_card(track, lines, idx), 40):
            break
        shown, drawn = idx, time.time()
    if gen == _gen and hud_opened is not None and hud_opened == hud_bridge.opened_at \
            and hud_bridge.card_on_screen() is None:
        hud_bridge.close_hud()                       # we opened it and nothing else needs it
    log.info("Lyrics: done")


def handle_lyrics(action: str = "show") -> None:
    global _gen
    import hud_bridge
    if action == "stop":
        with _gen_lock:
            running, _gen = any(t.name == "lyrics" for t in threading.enumerate()), _gen + 1
        if running:
            hud_bridge.hide_card()
        speak("Lyrics off." if running else "No lyrics are showing.")
        return
    if state.game_active:
        speak("I won't put lyrics over your game.")
        return
    from handlers.media import _get_spotify_client, _spotify_needs_reauth     # lazy
    from handlers.transit import _open_hud_visible
    sp = _get_spotify_client()
    if sp is None or _spotify_needs_reauth(sp):
        speak("Spotify isn't connected. Say connect Spotify first.")
        return
    try:
        track = _now(sp)
    except Exception as e:
        log.warning(f"Lyrics: Spotify failed: {type(e).__name__}: {e}")
        speak("I couldn't ask Spotify what's playing.")
        return
    if not track:
        speak("Nothing's playing on Spotify.")
        return
    try:
        found = find_lyrics(track)
    except Exception as e:
        log.warning(f"Lyrics lookup failed: {type(e).__name__}: {e}")
        speak("I couldn't reach the lyrics service.")
        return
    if not found or not (found["synced"] or found["plain"]):
        speak(_missing_text(track, found))
        return
    was_open = hud_bridge.hud_running()
    if not _open_hud_visible():
        speak("I couldn't open the Command Center for the lyrics.")
        return
    opened = None if was_open else hud_bridge.opened_at
    if not found["synced"]:                          # words without times: just show them
        hud_bridge.show_card({"title": track["title"][:34].upper(), "subtitle": track["artist"][:30].upper(),
                              "body": found["plain"], "text": "These lyrics aren't timed."},
                             seconds=max(60, track["secs"]), force=True)
        return
    ms = track["ms"] + (time.time() - track["at"]) * 1000
    if not hud_bridge.show_card(lyrics_card(track, found["synced"], line_at(found["synced"], ms)),
                                seconds=40, force=True):
        speak("I couldn't show the lyrics.")
        return
    with _gen_lock:
        _gen += 1
        gen = _gen
    log.info(f"\U0001f3a4 Lyrics: {track['title']}, {len(found['synced'])} timed lines")
    threading.Thread(target=_follow, args=(gen, sp, track, found["synced"], hud_bridge.last_card()["id"], opened),
                     daemon=True, name="lyrics").start()
