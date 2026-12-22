"""Quick lookups on free APIs: is a service down, next episode of a show, movies (TMDB key),
and security holes being used in attacks (CISA's list, details from NVD)."""
import datetime
import json
import logging
import os
import re
import time

import requests

from config import STATUS_PAGES, TMDB_API_KEY, HOME_COUNTRY
from paths import data, write_atomic
from tts import speak, show_or_say
from wording import join_and

log = logging.getLogger("JARVIS")
_UA = {"User-Agent": "JARVIS/2.0"}


def _get(url: str, **kw):
    r = requests.get(url, headers={**_UA, **kw.pop("headers", {})}, timeout=kw.pop("timeout", 12), **kw)
    r.raise_for_status()
    return r.json()


# ── "Is Discord down?" ────────────────────────────────────────────────────────
def status_text(name: str, page: dict) -> str:
    """A status page's summary in a sentence."""
    level = (page.get("status") or {}).get("indicator", "none")
    broken = [c["name"] for c in page.get("components") or []
              if c.get("status") not in ("operational", "under_maintenance", None) and not c.get("group")]
    open_now = [i["name"] for i in page.get("incidents") or []
                if i.get("status") not in ("resolved", "postmortem", "completed")]
    if level in ("none", "") and not open_now and not broken:
        return f"{name} looks fine. Their status page says everything's working."
    how = {"minor": "having minor problems", "major": "having a major outage",
           "critical": "down", "maintenance": "under maintenance"}.get(level, "having some problems")
    text = f"{name} is {how}."
    if open_now:
        text += f" They're reporting: {open_now[0].rstrip('.')}."
    elif broken:
        text += f" Affected: {join_and(broken[:3])}{' and more' if len(broken) > 3 else ''}."
    return text


def handle_service_status(name: str) -> None:
    label, host = STATUS_PAGES[name]
    try:
        page = _get(f"https://{host}/api/v2/summary.json")
    except Exception as e:
        log.warning(f"Status page {host} failed: {type(e).__name__}: {e}")
        speak(f"I couldn't reach {label}'s status page.")
        return
    text = status_text(label, page)
    show_or_say(text, {"title": label.upper(), "subtitle": "SERVICE STATUS", "body": text, "text": text})


# ── "When's the next episode of …" (TVmaze) ───────────────────────────────────
def episode_text(show: dict, now: datetime.datetime) -> str:
    name = show["name"]
    emb = show.get("_embedded") or {}
    ep = emb.get("nextepisode")
    where = (show.get("webChannel") or show.get("network") or {}).get("name")
    on = f" on {where}" if where else ""
    if ep:
        num = f"season {ep['season']}" + (f" episode {ep['number']}" if ep.get("number") else " special")
        stamp = ep.get("airstamp")
        if stamp:
            at = datetime.datetime.fromisoformat(stamp.replace("Z", "+00:00")).astimezone()
            days = (at.date() - now.date()).days
            when = ("today" if days <= 0 else "tomorrow" if days == 1 else f"{at:%A}" if days < 7
                    else f"{at:%A, %B} {at.day}" + (f", {at.year}" if at.year != now.year else ""))
            if ep.get("airtime"):                     # no airtime = only the date is known
                when += f" at {at.strftime('%I:%M %p').lstrip('0').replace(':00', '')}"
        else:
            when = "soon, with no date yet"
        return f"The next episode of {name} is {num}, {when}{on}."
    if show.get("status") == "Ended":
        return f"{name} has ended, so there won't be another episode."
    last = emb.get("previousepisode")
    tail = f" The last one out was season {last['season']} episode {last['number']}." if last and last.get("number") else ""
    return f"There's no date yet for the next episode of {name}{on}.{tail}"


def handle_next_episode(name: str) -> None:
    try:
        r = requests.get("https://api.tvmaze.com/singlesearch/shows", headers=_UA, timeout=12,
                         params={"q": name, "embed[]": ["nextepisode", "previousepisode"]})
        if r.status_code == 404:
            speak(f"I couldn't find a show called {name}.")
            return
        r.raise_for_status()
        show = r.json()
    except Exception as e:
        log.warning(f"TVmaze failed: {type(e).__name__}: {e}")
        speak("I couldn't reach the TV listings.")
        return
    text = episode_text(show, datetime.datetime.now().astimezone())
    show_or_say(text, {"title": show["name"].upper()[:34], "subtitle": "TVMAZE", "body": text, "text": text})


# ── Movies (TMDB, free personal key) ──────────────────────────────────────────
_TMDB = "https://api.themoviedb.org/3"
# TMDB's terms ask for this wording wherever its data is shown.
_TMDB_CREDIT = "This product uses the TMDB API but is not endorsed or certified by TMDB."


def _tmdb(path: str, **params) -> dict:
    # A v4 "read access token" is a long JWT sent as a bearer; a v3 key is a parameter.
    if TMDB_API_KEY.count(".") == 2:
        return _get(_TMDB + path, params=params, headers={"Authorization": f"Bearer {TMDB_API_KEY}"})
    return _get(_TMDB + path, params={**params, "api_key": TMDB_API_KEY})


def movie_text(m: dict, today: datetime.date) -> str:
    text = m["title"]
    try:
        out = datetime.date.fromisoformat(m.get("release_date") or "")
    except ValueError:
        out = None
    if out and out > today:
        text += f" comes out {out:%B} {out.day}, {out.year}."
    elif out:
        text += f" came out in {out.year}."
    else:
        text += " has no release date yet."
    if m.get("vote_count", 0) >= 20:
        text += f" It's rated {m['vote_average']:.1f} out of 10."
    story = (m.get("overview") or "").strip()
    if story:
        text += " " + " ".join(re.split(r"(?<=[.!?])\s+", story)[:2])
    return text


def handle_movie(what: str, title: str | None = None) -> None:
    if not TMDB_API_KEY:
        speak("Movies need a free TMDB key. Put it in local secrets as TMDB API key, then restart me.")
        return
    try:
        if what == "info":
            found = _tmdb("/search/movie", query=title, include_adult="false").get("results") or []
            if not found:
                speak(f"I couldn't find a movie called {title}.")
                return
            m = found[0]
            text = movie_text(m, datetime.date.today())
            show_or_say(text, {"title": m["title"].upper()[:34], "subtitle": (m.get("release_date") or "")[:4],
                               "body": text, "text": text,
                               "sections": [{"heading": "SOURCE", "body": _TMDB_CREDIT}]})
            return
        path = "/movie/now_playing" if what == "playing" else "/movie/popular"
        found = _tmdb(path, region=HOME_COUNTRY).get("results") or []
    except Exception as e:
        # never log the exception text: a failed request's URL holds the key
        code = getattr(getattr(e, "response", None), "status_code", None)
        log.warning(f"TMDB failed: {type(e).__name__} {code or ''}")
        speak("TMDB didn't accept the key." if code == 401 else "I couldn't reach the movie database.")
        return
    if not found:
        speak("I couldn't find any movies.")
        return
    names = join_and([m["title"] for m in found[:5]])
    text = f"In theatres now: {names}." if what == "playing" else f"Popular right now: {names}."
    show_or_say(text, {"title": "IN THEATRES" if what == "playing" else "POPULAR MOVIES", "subtitle": "TMDB", "text": text,
                       "rows": [[m["title"], f"{m.get('vote_average', 0):.1f}"] for m in found[:10]],
                       "sections": [{"heading": "SOURCE", "body": _TMDB_CREDIT}]})


# ── Security holes (CISA's "known exploited" list, scores from NVD) ───────────
_KEV = "https://www.cisa.gov/sites/default/files/feeds/known_exploited_vulnerabilities.json"
_NVD = "https://services.nvd.nist.gov/rest/json/cves/2.0"
KEV_FILE = data("kev.json")
_KEV_MAX_AGE = 3 * 3600
# What's on a home PC or phone comes before server gear nobody here runs.
_AT_HOME = re.compile(r"windows|microsoft|office|chrom|android|iphone|ios\b|apple|firefox|mozilla|brave|7-zip|winrar"
                      r"|discord|whatsapp|steam|amd|nvidia|intel|router|tp-link|netgear|asus|d-link|adobe|vlc|wireshark", re.I)


def _kev() -> list:
    """The list, from a copy kept for a few hours (it's 2 MB)."""
    try:
        if time.time() - os.path.getmtime(KEV_FILE) < _KEV_MAX_AGE:
            with open(KEV_FILE, encoding="utf-8") as f:
                return json.load(f)
    except (OSError, ValueError):
        pass
    keep = ("cveID", "vendorProject", "product", "vulnerabilityName", "dateAdded", "shortDescription")
    vulns = [{k: v.get(k, "") for k in keep} for v in _get(_KEV, timeout=25)["vulnerabilities"]]
    vulns.sort(key=lambda v: v["dateAdded"], reverse=True)
    vulns = vulns[:400]
    write_atomic(KEV_FILE, json.dumps(vulns))
    return vulns


def recent_holes(vulns: list, today: datetime.date, days: int) -> list:
    """Added in the last `days` days, what you're likely to own first, newest first."""
    since = (today - datetime.timedelta(days=days - 1)).isoformat()
    new = sorted((v for v in vulns if v["dateAdded"] >= since), key=lambda v: v["dateAdded"], reverse=True)
    return sorted(new, key=lambda v: not _AT_HOME.search(f"{v['vendorProject']} {v['product']}"))


def _hole_name(v: dict) -> str:
    maker, product = v["vendorProject"].strip(), v["product"].strip()
    if product.lower() in ("multiple products", ""):
        return f"several {maker} products"
    return product if product.lower().startswith(maker.lower()) else f"{maker} {product}"


def _score(cve: str, timeout: float = 15) -> tuple:
    """(score, "CRITICAL", description) from NVD; the score is None until they've rated it."""
    c = _get(_NVD, params={"cveId": cve}, timeout=timeout)["vulnerabilities"][0]["cve"]
    text = next((d["value"] for d in c.get("descriptions", []) if d.get("lang") == "en"), "")
    for k in ("cvssMetricV40", "cvssMetricV31", "cvssMetricV30"):
        for m in c.get("metrics", {}).get(k) or []:
            return m["cvssData"]["baseScore"], m["cvssData"]["baseSeverity"], text
    return None, "", text


def handle_security(what: str = "today", cve: str | None = None) -> None:
    if what == "cve":
        try:
            score, level, text = _score(cve)
        except (LookupError, requests.HTTPError):
            speak("I couldn't find that CVE.")
            return
        except Exception as e:
            log.warning(f"NVD failed: {type(e).__name__}: {e}")
            speak("I couldn't reach the vulnerability database.")
            return
        first = re.split(r"(?<=[.!?])\s+", text)[0]
        say = (f"It's rated {score} out of 10, {level.lower()}. " if score else "It hasn't been rated yet. ") + first
        show_or_say(say, {"title": cve.upper(), "subtitle": "NVD", "big": str(score) if score else "",
                          "caption": level.title() if score else "Not rated yet", "body": text[:700], "text": say})
        return
    try:
        vulns = _kev()
    except Exception as e:
        log.warning(f"CISA list failed: {type(e).__name__}: {e}")
        speak("I couldn't reach the security list.")
        return
    today = datetime.date.today()
    new = recent_holes(vulns, today, 7 if what == "week" else 1)
    span = "this week" if what == "week" else "today"
    if not new and what != "week":
        new, span = recent_holes(vulns, today, 7), "this week"
        lead = "Nothing new today. " if new else ""
    else:
        lead = ""
    if not new:
        speak("No new holes under attack this week.")
        return
    n = len(new)
    names = join_and(list(dict.fromkeys(_hole_name(v) for v in new))[:3])
    mine = sum(bool(_AT_HOME.search(f"{v['vendorProject']} {v['product']}")) for v in new)
    text = (f"{lead}{n} security hole{'s' * (n != 1)} being used in attacks {'was' if n == 1 else 'were'} added {span}"
            f"{', including' if n > 3 else ':'} {names}.")
    if mine:
        text += " If you use one of those, install its updates."
    products: dict = {}
    for v in new:
        products.setdefault(_hole_name(v), []).append(v["cveID"])
    rows, started = [], time.time()
    for i, (name, cves) in enumerate(list(products.items())[:10]):
        tag = f"{len(cves)} holes" if len(cves) > 1 else ""
        # NVD allows 5 requests per 30 s without a key, and slows down near that: don't wait long
        if len(cves) == 1 and i < 4 and time.time() - started < 3:
            try:
                score = _score(cves[0], timeout=3)[0]
                tag = f"{score} / 10" if score else ""
            except Exception as e:
                log.debug(f"NVD score failed: {type(e).__name__}")
        rows.append([name[0].upper() + name[1:], {"t": tag, "color": "red"}, {"t": cves[0], "color": "dim"}])
    show_or_say(text, {"title": "SECURITY HOLES", "subtitle": f"UNDER ATTACK, ADDED {span.upper()}", "text": text,
                       "rows": rows, "cols": [[0.0, "w"], [0.68, "e"], [1.0, "e"]]})
