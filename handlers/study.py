"""Networking study helpers: subnet maths, binary/hex, and a spoken subnetting quiz.

All answers are computed locally with the ipaddress module — never by the AI —
so they're exact. Conceptual questions ("explain OSPF areas") still go to Ollama.
"""
import ipaddress
import logging
import random
import re
import time

import state
from tts import speak

log = logging.getLogger("JARVIS")

QUIZ_TIMEOUT = 180          # seconds without an answer before the quiz quietly ends


# ── Subnet maths ──────────────────────────────────────────────────────────────
def mask_of(prefix: int) -> str:
    return str(ipaddress.IPv4Network(f"0.0.0.0/{prefix}").netmask)


def usable_hosts(prefix: int) -> int:
    total = 2 ** (32 - prefix)
    return total if prefix >= 31 else total - 2          # /31 point-to-point, /32 host


def prefix_of(mask: str) -> int | None:
    try:
        return ipaddress.IPv4Network(f"0.0.0.0/{mask}").prefixlen
    except ValueError:
        return None                                       # not a contiguous mask


def _say_ip(ip: str) -> str:
    return ip.replace(".", " dot ")


def handle_subnet(kind: str, value) -> None:
    try:
        if kind == "mask":
            p = int(value)
            if not 0 <= p <= 32:
                speak("A prefix has to be between 0 and 32.")
                return
            speak(f"Slash {p} is {_say_ip(mask_of(p))}. {2 ** (32 - p):,} addresses, "
                  f"{usable_hosts(p):,} usable hosts.")
        elif kind == "cidr":
            p = prefix_of(value)
            if p is None:
                speak(f"{_say_ip(value)} isn't a valid subnet mask.")
            else:
                speak(f"{_say_ip(value)} is slash {p}, with {usable_hosts(p):,} usable hosts.")
        elif kind == "net":
            iface = ipaddress.IPv4Interface(value)
            net = iface.network
            p = net.prefixlen
            if p >= 31:
                speak(f"That's a slash {p}: network {_say_ip(str(net.network_address))}, "
                      f"{usable_hosts(p)} address{'es' * (p == 31)}.")
            else:
                first, last = net.network_address + 1, net.broadcast_address - 1
                speak(f"Network {_say_ip(str(net.network_address))} slash {p}. "
                      f"Broadcast {_say_ip(str(net.broadcast_address))}. "
                      f"Usable {_say_ip(str(first))} to {_say_ip(str(last))}, "
                      f"{usable_hosts(p):,} hosts.")
        log.info(f"Subnet {kind}: {value}")
    except ValueError:
        speak("That doesn't look like a valid address.")


def handle_base_convert(number: str, target: str) -> None:
    try:
        n = (int(number, 2) if target == "dec_from_bin" else
             int(number, 16) if target == "dec_from_hex" else int(number))
    except ValueError:
        speak("I couldn't read that number.")
        return
    if target == "bin":
        b = format(n, "b")
        b = b.zfill(8) if n < 256 else b                  # octets read best as 8 bits
        speak(f"{n} in binary is {' '.join(b)}.")
    elif target == "hex":
        speak(f"{n} in hex is {' '.join(format(n, 'X'))}.")
    else:
        speak(f"That's {n} in decimal.")
    log.info(f"Base convert {number} → {target}")


# ── Quiz ──────────────────────────────────────────────────────────────────────
def _question(topic: str) -> dict:
    kinds = (["bin2dec", "dec2bin"] if topic == "binary" else
             ["mask", "hosts", "cidr", "network", "broadcast"])
    k = random.choice(kinds)
    if k in ("bin2dec", "dec2bin"):
        n = random.choice([128, 192, 224, 240, 248, 252, 254, 255] + random.sample(range(1, 255), 4))
        if k == "bin2dec":
            return {"q": f"What is {' '.join(format(n, '08b'))} in decimal?", "a": str(n), "say": str(n)}
        return {"q": f"What is {n} in binary?", "a": format(n, "08b"), "say": " ".join(format(n, "08b"))}
    p = random.randint(17, 30)
    if k == "mask":
        return {"q": f"What's the subnet mask for a slash {p}?", "a": mask_of(p), "say": _say_ip(mask_of(p))}
    if k == "hosts":
        return {"q": f"How many usable hosts in a slash {p}?", "a": str(usable_hosts(p)),
                "say": f"{usable_hosts(p):,}"}
    if k == "cidr":
        return {"q": f"What prefix is {_say_ip(mask_of(p))}?", "a": str(p), "say": f"slash {p}"}
    ip = ipaddress.IPv4Address(random.choice([0x0A000000, 0xAC100000, 0xC0A80000])
                               + random.randint(0, 0xFFFF))
    net = ipaddress.IPv4Interface(f"{ip}/{p}").network
    if k == "network":
        return {"q": f"What's the network address of {_say_ip(str(ip))} slash {p}?",
                "a": str(net.network_address), "say": _say_ip(str(net.network_address))}
    return {"q": f"What's the broadcast address of {_say_ip(str(ip))} slash {p}?",
            "a": str(net.broadcast_address), "say": _say_ip(str(net.broadcast_address))}


_WORD_NUM = {w: i for i, w in enumerate(
    "zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen "
    "fifteen sixteen seventeen eighteen nineteen".split())}
_TENS = {"twenty": 20, "thirty": 30, "forty": 40, "fifty": 50, "sixty": 60, "seventy": 70,
         "eighty": 80, "ninety": 90}


def _words_to_digits(t: str) -> str:
    """Number words → digits ("two hundred fifty five" / "two fifty five" → "255"),
    so a spoken answer compares the same way as STT's digits."""
    out, cur, prev_unit = [], None, False
    for x in t.replace("-", " ").split():
        if x in _WORD_NUM:
            v = _WORD_NUM[x]
            cur = v if cur is None else cur + v
            prev_unit = v < 10
        elif x in _TENS:
            v = _TENS[x]
            if cur is not None and prev_unit and cur < 10:    # "two fifty" → 250
                cur = cur * 100 + v
            else:
                cur = v if cur is None else cur + v
            prev_unit = False
        elif x == "hundred" and cur is not None:
            cur, prev_unit = cur * 100, False
        elif x == "and" and cur is not None:
            continue
        else:
            if cur is not None:
                out.append(str(cur))
                cur = None
            prev_unit = False
            out.append(x)
    if cur is not None:
        out.append(str(cur))
    return " ".join(out)


def _normalise(answer: str, expected: str) -> str:
    t = answer.lower().replace(",", "").replace("/", " slash ")
    if re.fullmatch(r"[01]{8}", expected):                # "one one zero…" is bits, not a sum
        t = re.sub(r"\bone\b", "1", re.sub(r"\b(?:zero|oh|o)\b", "0", t))
    t = _words_to_digits(t)
    t = t.replace(" dot ", ".").replace(" point ", ".")
    if re.fullmatch(r"[01]{8}", expected):                # binary: keep only 0/1 digits
        bits = re.sub(r"[^01]", "", t)
        return bits[-8:] if len(bits) >= 8 else bits
    if "." in expected:                                   # dotted quad, or four numbers in a row
        m = re.search(r"\d{1,3}(?:\.\d{1,3}){3}", t)
        if m:
            return m.group(0)
        nums = re.findall(r"\d{1,3}", t)
        return ".".join(nums[:4]) if len(nums) >= 4 else ""
    nums = re.findall(r"\d+", t)
    return nums[-1] if nums else ""


_STOP_RX = re.compile(r"(?:stop|end|quit|finish|cancel|exit)(?:\s+(?:the|this))?\s+quiz"
                      r"|i'?m\s+done(?:\s+with\s+the\s+quiz)?|that'?s\s+enough|no\s+more")
_SKIP_RX = re.compile(r"(?:skip|pass|next(?:\s+one)?|i\s+don'?t\s+know|no\s+idea|give\s+up|tell\s+me)")


_ANSWER_FILLER = set("""it its it's is the answer i think maybe um uh er erm that's thats
    slash dot point oh hosts host usable bits bit prefix mask subnet network address a an
    would be so ok okay well hmm guess""".split())


def quiz_active() -> bool:
    q = state.quiz
    if q and time.time() - q["at"] > QUIZ_TIMEOUT:
        state.quiz = None
        log.info("Quiz expired.")
    return state.quiz is not None


def is_quiz_reply(text: str) -> bool:
    """True when the quiz is waiting and `text` reads as an answer, skip or stop."""
    if not quiz_active():
        return False
    t = text.lower().strip().rstrip(".!?")
    if _STOP_RX.fullmatch(t) or _SKIP_RX.fullmatch(t):
        return True
    expected = state.quiz["current"]["a"]
    if not _normalise(t, expected):
        return False
    # "set a timer for 5 minutes" has a number in it but isn't an answer: allow only
    # answer-ish filler around the numbers ("I think it's slash 24", "62 hosts").
    words = _words_to_digits(re.sub(r"[^a-z0-9./ ]", " ", t.replace("/", " / "))).split()
    extra = [w for w in words if not re.fullmatch(r"[\d./]+", w) and w not in _ANSWER_FILLER]
    return len(extra) <= 1


def _ask_next() -> None:
    q = state.quiz
    q["current"] = _question(q["topic"])
    q["at"] = time.time()
    speak(q["current"]["q"])


def handle_quiz(action: str, topic: str | None = None) -> None:
    if action == "stop":
        q, state.quiz = state.quiz, None
        if q and q["asked"]:
            speak(f"Quiz over. {q['right']} out of {q['asked']}.")
        else:
            speak("No quiz running.")
        return
    topic = "binary" if topic and "binary" in topic else "subnetting"
    state.quiz = {"topic": topic, "right": 0, "asked": 0, "current": None, "at": time.time()}
    speak(f"{topic.capitalize()} quiz. Say skip to pass, or stop the quiz when you're done.")
    _ask_next()
    log.info(f"Quiz started: {topic}")


def handle_quiz_reply(text: str) -> None:
    q = state.quiz
    t = text.lower().strip().rstrip(".!?")
    if _STOP_RX.fullmatch(t):
        handle_quiz("stop")
        return
    cur = q["current"]
    q["asked"] += 1
    if _SKIP_RX.fullmatch(t):
        speak(f"It's {cur['say']}.")
    elif _normalise(t, cur["a"]) == cur["a"]:
        q["right"] += 1
        speak(random.choice(["Correct.", "Right.", "Yes.", "Spot on."]))
    else:
        speak(f"Not quite. It's {cur['say']}.")
    log.info(f"Quiz answer {t!r} vs {cur['a']!r} — {q['right']}/{q['asked']}")
    _ask_next()
