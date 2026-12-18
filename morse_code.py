"""Morse code: text ↔ morse, spoken "dot dash" → morse, and beep timing.

Pure functions, no JARVIS imports — used by morse_app.py (the pop-out window),
handlers/morse.py and the tests. International (ITU) Morse.
Written form: letters separated by one space, words by " / ".
"""
import re

CODE = {
    "a": ".-", "b": "-...", "c": "-.-.", "d": "-..", "e": ".", "f": "..-.", "g": "--.",
    "h": "....", "i": "..", "j": ".---", "k": "-.-", "l": ".-..", "m": "--", "n": "-.",
    "o": "---", "p": ".--.", "q": "--.-", "r": ".-.", "s": "...", "t": "-", "u": "..-",
    "v": "...-", "w": ".--", "x": "-..-", "y": "-.--", "z": "--..",
    "0": "-----", "1": ".----", "2": "..---", "3": "...--", "4": "....-", "5": ".....",
    "6": "-....", "7": "--...", "8": "---..", "9": "----.",
    ".": ".-.-.-", ",": "--..--", "?": "..--..", "'": ".----.", "!": "-.-.--", "/": "-..-.",
    "(": "-.--.", ")": "-.--.-", "&": ".-...", ":": "---...", ";": "-.-.-.", "=": "-...-",
    "+": ".-.-.", "-": "-....-", "_": "..--.-", '"': ".-..-.", "$": "...-..-", "@": ".--.-.",
}
DECODE = {v: k for k, v in CODE.items()}

# What speech-to-text writes for the symbols when you read morse out loud.
_SPOKEN_DOT = {"dot", "dots", "dit", "dits", "di", "dut", "point", "period"}
_SPOKEN_DASH = {"dash", "dashes", "dah", "dahs", "da", "line", "hyphen", "minus"}
_SPOKEN_LETTER_GAP = {"space", "next", "break", "letter", "comma", "pause", "then"}
_SPOKEN_WORD_GAP = {"slash", "stop", "word", "new"}


def encode(text: str) -> str:
    """'SOS help' → '... --- ... / .... . .-.. .--.' — unknown characters are skipped."""
    words = []
    for word in (text or "").lower().split():
        letters = [CODE[ch] for ch in word if ch in CODE]
        if letters:
            words.append(" ".join(letters))
    return " / ".join(words)


def normalise(morse: str) -> str:
    """Pasted morse in any common style → '.-' symbols, ' ' letters, ' / ' words."""
    m = (morse or "").replace("•", ".").replace("·", ".").replace("–", "-").replace("—", "-")
    m = m.replace("_", "-").replace("|", "/")
    m = re.sub(r"\s{3,}", " / ", m.strip())
    words = [" ".join(w.split()) for w in m.split("/")]
    return " / ".join(w for w in words if w)


def decode(morse: str) -> str:
    """'... --- ...' → 'SOS'. Accepts • · and – — _ for dot/dash, '/' or 3+ spaces between words.
    An unknown letter becomes '?'."""
    m = normalise(morse)
    out = []
    for word in m.split("/"):
        letters = [DECODE.get(sym, "?") for sym in word.split() if sym]
        if letters:
            out.append("".join(letters))
    return " ".join(out).upper()


def looks_like_morse(text: str) -> bool:
    """Mostly dots, dashes, spaces and slashes — the window decodes instead of encoding."""
    t = (text or "").strip()
    if not t:
        return False
    sym = sum(ch in ".-•·–—_/| " for ch in t)
    return sym / len(t) >= 0.9 and any(ch in ".-•·–—_" for ch in t)


def from_speech(words: str) -> str:
    """'dot dot dot space dash dash dash' → '... ---'. A gap word between letters is
    needed — speech has no reliable pauses. Repeats like 'three dots' are understood."""
    nums = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "1": 1, "2": 2, "3": 3, "4": 4, "5": 5}
    letters, cur, count = [], "", 1
    for w in re.findall(r"[a-z0-9]+", (words or "").lower()):
        if w in nums:
            count = nums[w]
            continue
        if w in _SPOKEN_DOT:
            cur += "." * count
        elif w in _SPOKEN_DASH:
            cur += "-" * count
        elif w in _SPOKEN_LETTER_GAP:
            if cur:
                letters.append(cur)
            cur = ""
        elif w in _SPOKEN_WORD_GAP:
            if cur:
                letters.append(cur)
            cur = ""
            if letters and letters[-1] != "/":
                letters.append("/")
        count = 1
    if cur:
        letters.append(cur)
    while letters and letters[-1] == "/":
        letters.pop()
    return " ".join(letters)


def spoken_symbols(text: str) -> bool:
    """The phrase is morse read aloud ("dot dash dot …") rather than words to encode."""
    ws = re.findall(r"[a-z]+", (text or "").lower())
    sym = [w for w in ws if w in _SPOKEN_DOT | _SPOKEN_DASH]
    return len(sym) >= 2 and len(sym) / max(1, len(ws)) >= 0.5


def timeline(morse: str, wpm: int = 18) -> list:
    """[(on, seconds)] for playback. PARIS timing: dot = 1.2 / wpm s; dash 3, gaps 1 / 3 / 7."""
    unit = 1.2 / max(5, min(40, wpm))
    out = []
    for wi, word in enumerate((morse or "").split("/")):
        if wi:
            out.append((False, unit * 7))
        for li, letter in enumerate(word.split()):
            if li:
                out.append((False, unit * 3))
            for si, sym in enumerate(letter):
                if si:
                    out.append((False, unit))
                if sym in ".-":
                    out.append((True, unit * (1 if sym == "." else 3)))
    return out
