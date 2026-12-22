"""'Track my package': spot a tracking number, name the carrier, open its tracking page.

Carriers' tracking APIs all need business accounts, so the status page opens in the
browser. The number comes from what was said, the clipboard, or the last one tracked
(packages.json in DATA_DIR: number + carrier only).
"""
import json
import logging
import re
import time

from tts import speak

log = logging.getLogger("JARVIS")

_MAX_SAVED = 10

# (carrier, pattern, tracking URL). Order matters: specific formats first.
CARRIERS = [(name, re.compile(pattern), url) for name, pattern, url in (
    ("UPS", r"1Z[0-9A-Z]{16}", "https://www.ups.com/track?tracknum={n}"),
    ("Amazon", r"TBA\d{12}", "https://www.amazon.ca/progress-tracker/package?trackingId={n}"),
    ("Canada Post", r"[A-Z]{2}\d{9}CA", "https://www.canadapost-postescanada.ca/track-reperage/en#/search?searchFor={n}"),
    ("USPS", r"(?:94|93|92|95)\d{20}", "https://tools.usps.com/go/TrackConfirmAction?tLabels={n}"),
    ("Canada Post", r"\d{16}", "https://www.canadapost-postescanada.ca/track-reperage/en#/search?searchFor={n}"),
    ("FedEx", r"\d{15}", "https://www.fedex.com/fedextrack/?trknbr={n}"),
    ("Purolator or FedEx", r"\d{12}", "https://parcelsapp.com/en/tracking/{n}"),
    ("DHL", r"\d{10}", "https://www.dhl.com/ca-en/home/tracking/tracking-express.html?submit=1&tracking-id={n}"),
)]


def find_number(text: str) -> tuple | None:
    """(number, carrier, url) for the first tracking number in text, else None.
    Spaces and dashes inside a number are ignored ("1Z 999 AA1…")."""
    if not text:
        return None
    text = text[:5000]                      # the clipboard can hold a whole document
    for chunk in re.findall(r"[0-9A-Za-z][0-9A-Za-z \-]{8,}[0-9A-Za-z]", text):
        squashed = re.sub(r"[ \-]", "", chunk).upper()
        for start in range(len(squashed)):
            for carrier, pat, url in CARRIERS:
                if carrier == "DHL" and "dhl" not in text.lower():
                    continue            # 10 digits alone is a phone number far more often
                m = pat.match(squashed, start)
                if m and (start == 0 or not squashed[start - 1].isdigit()):
                    end = m.end()
                    if end == len(squashed) or not squashed[end].isdigit():
                        n = m.group(0)
                        return n, carrier, url.format(n=n)
    return None


def _path() -> str:
    from paths import data
    return data("packages.json")


def _load() -> list:
    try:
        with open(_path(), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return []


def _save(items: list) -> None:
    with open(_path(), "w", encoding="utf-8") as f:
        json.dump(items[-_MAX_SAVED:], f)


def _remember(number: str, carrier: str) -> None:
    items = [i for i in _load() if i.get("n") != number]
    items.append({"n": number, "carrier": carrier, "t": time.time()})
    _save(items)


def _clipboard() -> str:
    try:
        import pyperclip
        return pyperclip.paste() or ""
    except Exception:
        return ""


def _spoken(number: str) -> str:
    """The last four, read one by one."""
    return " ".join(number[-4:])


def handle_track_package(spoken: str | None = None) -> None:
    from handlers.apps import open_in_brave      # lazy: handlers don't import each other at load
    hit = find_number(spoken or "") or find_number(_clipboard())
    if hit:
        n, carrier, url = hit
        _remember(n, carrier)
        open_in_brave(url)
        speak(f"That's a {carrier} number ending in {_spoken(n)}. Opening the tracking page.")
        return
    saved = _load()
    if not saved:
        speak("Copy the tracking number first, then say track my package.")
        return
    last = saved[-1]
    url = next(u for c, p, u in CARRIERS if re.fullmatch(p, last["n"]))
    open_in_brave(url.format(n=last["n"]))
    speak(f"Opening your last {last['carrier']} package, ending in {_spoken(last['n'])}.")


def handle_forget_packages() -> None:
    _save([])
    speak("Forgot your tracking numbers.")
