"""Intent parser — maps raw voice text to (intent, *args) tuples."""
import re
import difflib

import modes
from config import (
    APP_NAMES, APP_MAP, SITE_MAP, FOLDER_MAP, DISCORD_VOICE_CHANNELS,
    TRANSLATE_LANGS, CURRENCY_NAMES, CRYPTO_IDS, MARKET_INDEXES, STEAM_GAMES, SPORTS_TEAMS, SPORTS_ALIASES, SPORTS_LEAGUE_WORDS,
    WHATSAPP_CONTACTS, STATUS_PAGES,
)

# parse_intent uses ~750 patterns; Python keeps 512, so every phrase recompiled them (28 ms, now 1).
re._MAXCACHE = max(re._MAXCACHE, 4096)

# ── Action-verb synonym groups ────────────────────────────────────────────────
# Used in multiple checks below so we define them once here.

_OPEN_VERBS = (
    "open", "launch", "start", "run",
    "fire up", "pull up", "bring up", "boot up", "load up", "open up",
    "start up", "load", "get", "show me", "bring me", "get me",
    "kick off", "spin up",
)

_CLOSE_VERBS = (
    "close", "kill", "quit", "exit", "stop",
    "shut", "terminate", "end", "force quit", "shut down",
)

# ── Spotify "play <something>" ───────────────────────────────────────────────
# Bare/generic objects keep meaning "resume" (handled by the media block).
_PLAY_GENERIC = re.compile(
    r"(?:some\s+|my\s+|the\s+)?(?:music|songs?|tunes|something|anything|it|that|this|"
    r"pause|spotify|a song|something else|it again|that again|music again)")
_PLAY_NOT_MUSIC = re.compile(r"(?:a\s+game|(?:some\s+|a\s+few\s+|a\s+couple\s+of\s+)?(?:video\s+)?games?(?:\s+.+)?|chess|cards|with\s+.+|along|dead|nice|fair|"
                             r"a\s+video|the\s+video|video|youtube|the\s+next\b.*|next\b.*|"
                             r"(?:the\s+)?(?:previous|last)\s+(?:song|track|one))")


# ── Steam games by spoken name ───────────────────────────────────────────────
_NUM_WORDS = {"one": "1", "two": "2", "three": "3", "four": "4", "five": "5", "six": "6",
              "seven": "7", "eight": "8", "nine": "9", "ten": "10",
              "ii": "2", "iii": "3", "iv": "4", "v": "5"}


def _game_norm(text: str) -> list:
    words = re.findall(r"[a-z0-9]+", text.lower().replace("'", ""))
    return [_NUM_WORDS.get(w, w) for w in words if w not in ("the", "a")]


def match_steam_game(query: str):
    """(name, appid) of the installed Steam game the user means, or None.
    Strict on purpose — "play numb" must never launch a game."""
    q = _game_norm(query)
    if not q or not STEAM_GAMES:
        return None
    qs = " ".join(q)
    best = None
    for name, appid in STEAM_GAMES.items():
        n = _game_norm(name)
        ns = " ".join(n)
        if qs == ns or qs.replace(" ", "") == ns.replace(" ", ""):
            return (name, appid)
        if ns.startswith(qs + " ") and len(q) >= 2:              # "monster hunter", not "monster" (a song)
            best = best or (name, appid)
        elif len(q) >= 2 and all(w in n for w in q):               # "hunter wilds"
            best = best or (name, appid)
        elif difflib.SequenceMatcher(None, qs, ns).ratio() >= 0.88:  # STT misspellings
            best = best or (name, appid)
    return best


_GAME_VERBS = r"(?:open|launch|start|run|boot(?:\s+up)?|fire\s+up|load(?:\s+up)?|play|hop\s+on|get\s+on)"


def _steam_request(t: str):
    m = re.fullmatch(_GAME_VERBS + r"\s+(?:up\s+)?(?:the\s+game\s+|a\s+game\s+of\s+|some\s+)?(.+?)"
                     r"(?:\s+(?:on|from|in)\s+steam)?(?:\s+please)?", t)
    if not m:
        return None
    hit = match_steam_game(m.group(1))
    return ("steam_game", hit[0], hit[1]) if hit else None


# ── Percentages / tips / bill splitting ──────────────────────────────────────
_N = r"\$?(\d+(?:\.\d+)?)"
_PEOPLE = r"(\d+|two|three|four|five|six|seven|eight|nine|ten)"


def _people(w: str | None) -> int | None:
    return int(_NUM_WORDS.get(w, w)) if w else None


def _percent_request(t: str):
    t = t.replace(",", "")
    m = re.fullmatch(rf"(?:what(?:'s|\s+is)\s+|calculate\s+|work\s+out\s+)?{_N}\s*(?:%|percent)\s+of\s+{_N}(?:\s+dollars)?", t)
    if m:
        return ("percent", "of", float(m.group(1)), float(m.group(2)), None)
    m = re.fullmatch(rf"(?:what(?:'s|\s+is)\s+|calculate\s+|how\s+much\s+(?:is|should\s+i\s+tip\s+on)\s+)?(?:an?\s+|the\s+)?"
                     rf"(?:{_N}\s*(?:%|percent)\s+)?tip\s+(?:on|for)\s+(?:an?\s+|my\s+)?{_N}(?:\s+dollars?)?(?:\s+(?:bill|check|meal))?"
                     rf"(?:\s+(?:split\s+)?(?:for|between|among|by)\s+{_PEOPLE}(?:\s+(?:ways|people))?)?", t)
    if m:
        return ("percent", "tip", float(m.group(1) or 0), float(m.group(2)), _people(m.group(3)))
    m = re.fullmatch(rf"split\s+(?:the\s+bill\s+of\s+|a\s+bill\s+of\s+)?{_N}(?:\s+dollars?)?\s+(?:(?:between|among|by|in)\s+)?{_PEOPLE}(?:\s+(?:ways|people))?", t)
    if m:
        return ("percent", "split", float(m.group(1)), None, _people(m.group(2)))
    m = re.fullmatch(rf"what\s+percent(?:age)?\s+(?:is\s+{_N}\s+(?:of|out\s+of)\s+{_N}|of\s+{_N}\s+is\s+{_N})", t)
    if m:
        a, b = (m.group(1), m.group(2)) if m.group(1) else (m.group(4), m.group(3))
        if float(b):
            return ("percent", "change", float(a), float(b), None)
    return None


_HOLIDAY_NAMES = (r"christmas(?:\s+eve|\s+day)?|easter(?:\s+sunday|\s+monday)?|good\s+friday|thanksgiving|halloween"
                  r"|new\s+year'?s?(?:\s+eve|\s+day)?|valentine'?s?(?:\s+day)?|mother'?s\s+day|father'?s\s+day"
                  r"|canada\s+day|independence\s+day|labou?r\s+day|victoria\s+day|boxing\s+day|remembrance\s+day"
                  r"|memorial\s+day|veterans\s+day|st\.?\s+patrick'?s(?:\s+day)?|saint\s+patrick'?s(?:\s+day)?"
                  r"|family\s+day|civic\s+holiday|black\s+friday|juneteenth|presidents'?\s+day|columbus\s+day"
                  r"|martin\s+luther\s+king(?:\s+jr\.?)?(?:\s+day)?|april\s+fools?'?(?:\s+day)?|super\s+bowl")

# ── Sports teams by spoken name ──────────────────────────────────────────────
_TEAM_NAMES = ({full.lower() for _, _, full, _ in SPORTS_TEAMS}
               | {nick for _, _, _, nick in SPORTS_TEAMS} | set(SPORTS_ALIASES))


def _team_phrase(text: str):
    """'the ottawa senators' / 'sens' / 'leafs hockey' → (team words, league or None)."""
    words = re.sub(r"^(?:the|my)\s+", "", text.strip())
    league = None
    m = re.search(r"\s+(nhl|hockey|nba|basketball|nfl|football|mlb|baseball)(?:\s+team)?$", words)
    if m:
        league, words = SPORTS_LEAGUE_WORDS[m.group(1)], words[:m.start()]
    words = re.sub(r"\s+(?:game|team)$", "", words)
    return (words, league) if words in _TEAM_NAMES else None


def _sports_request(t: str):
    t = re.sub(r"\s+(?:last night|tonight|today|yesterday)$", "", t)
    for rx, kind in (
            (r"(?:did|do)\s+(?:the\s+)?(.+?)\s+(?:win|lose)(?:\s+.*)?", "result"),
            (r"how\s+(?:did|are|is|were)\s+(?:the\s+)?(.+?)\s+(?:do|doing|playing|did)", "result"),
            (r"what(?:'s|\s+is|\s+was)\s+the\s+(?:score\s+(?:of|in|for)\s+(?:the\s+)?(.+?)|(.+?)\s+score)", "result"),
            (r"(?:the\s+)?(.+?)\s+score", "result"),
            (r"when\s+(?:do|does|is|are)\s+(?:the\s+)?(.+?)\s+(?:play(?:ing)?|on)(?:\s+next)?", "next"),
            (r"when(?:'s|\s+is)\s+the\s+next\s+(.+?)\s+game", "next"),
            (r"when(?:'s|\s+is)\s+the\s+(.+?)\s+(?:next\s+)?game", "next"),
            (r"(?:the\s+)?(.+?)\s+next\s+game", "next")):
        m = re.fullmatch(rx, t)
        if m:
            team = _team_phrase(next(g for g in m.groups() if g))
            if team:
                return ("sports", kind, team[0], team[1])
    m = re.fullmatch(r"(?:what\s+are\s+the\s+|give me the\s+|tonight's\s+|today's\s+)?"
                     r"(nhl|hockey|nba|basketball|nfl|football|mlb|baseball)\s+scores(?:\s+tonight|\s+today)?", t)
    if m:
        return ("sports", "scoreboard", None, SPORTS_LEAGUE_WORDS[m.group(1)])
    return None


# Apps whose volume can be set on their own ("turn down discord").
_AUDIO_APP_WORDS = ("chrome", "edge", "firefox", "browser", "youtube", "music", "game",
                    "the game", "netflix", "twitch")


def _app_volume_request(t: str):
    """'turn down discord' / 'set spotify to 30 percent' / 'mute chrome' →
    ('app_volume', app, action, level)."""
    def ok(app: str) -> bool:
        app = re.sub(r"^(?:the|my)\s+", "", app)
        return app in APP_NAMES or app in _AUDIO_APP_WORDS

    def clean(app: str) -> str:
        return re.sub(r"^(?:the|my)\s+", "", app.strip())

    for rx, act in ((r"turn\s+(up|down)\s+(.+?)(?:'s)?(?:\s+volume)?", None),
                    (r"turn\s+(.+?)(?:'s)?(?:\s+volume)?\s+(up|down)", None),
                    (r"(?:make|set)\s+(.+?)\s+(louder|quieter|softer)", None)):
        m = re.fullmatch(rx, t)
        if m:
            g1, g2 = m.groups()
            direction, app = (g1, g2) if g1 in ("up", "down") else (g2, g1)
            direction = {"louder": "up", "quieter": "down", "softer": "down"}.get(direction, direction)
            if ok(app):
                return ("app_volume", clean(app), direction, None)
    m = re.fullmatch(r"(?:set|put|turn)\s+(?:the\s+)?(?:volume\s+(?:of|for|on)\s+)?(.+?)(?:'s)?"
                     r"(?:\s+volume)?\s+(?:to|at)\s+(\d{1,3})\s*(?:percent|%)?", t)
    if m and ok(m.group(1)):
        return ("app_volume", clean(m.group(1)), "set", min(int(m.group(2)), 100))
    m = re.fullmatch(r"(mute|unmute|silence)\s+(.+)", t)
    if m and ok(m.group(2)):
        return ("app_volume", clean(m.group(2)), "unmute" if m.group(1) == "unmute" else "mute", None)
    return None


def _spotify_control(t: str):
    """Like / repeat / shuffle toggles for what's playing on Spotify."""
    if re.fullmatch(r"(?:un-?like|unsave|unheart)\s+(?:this|that|the)(?:\s+(?:song|track))?"
                    r"|remove\s+(?:this|that)(?:\s+(?:song|track))?\s+from\s+(?:my\s+)?liked\s+songs", t):
        return ("spotify_ctl", "unlike")
    # Bare "save that" is a game clip; saving a song needs the word song/track.
    # "save/add/keep this song": into Liked Songs unless it's already in a playlist of yours.
    if re.fullmatch(r"(?:save|add|keep)\s+(?:this|that|the)\s+(?:song|track|tune)"
                    r"(?:\s+(?:on spotify|if it's new|if it is new|if it's not saved|if i don't have it))?"
                    r"|is\s+(?:this|that)\s+(?:song|track)\s+(?:saved|in my (?:playlists?|library))", t):
        return ("spotify_ctl", "save")
    if (re.fullmatch(r"(?:like|love|heart)\s+(?:this|that|the)(?:\s+(?:song|track|tune))?(?:\s+on spotify)?"
                     r"|(?:add|save|put)\s+(?:this|that)(?:\s+(?:song|track))?\s+(?:to|in)\s+"
                     r"(?:my\s+)?(?:liked songs|likes|favorites|favourites|library)", t)
            or t in ("i like this song", "i love this song", "i love this", "i like this")):
        return ("spotify_ctl", "like")
    if re.search(r"\b(?:turn\s+off\s+repeat|repeat\s+off|stop\s+repeating|no\s+repeat|"
                 r"stop\s+looping|loop\s+off|turn\s+off\s+loop)\b", t):
        return ("spotify_ctl", "repeat_off")
    # "repeat that" / "repeat this" = say it again (repeat_last), so a song word is required.
    if re.fullmatch(r"(?:put\s+)?(?:this|that)(?:\s+song)?\s+on\s+repeat|(?:repeat|loop)\s+(?:this|that)"
                    r"\s+(?:song|track|one)|loop\s+(?:this|that)|(?:repeat|loop)\s+(?:the\s+)?(?:song|track)"
                    r"|turn on repeat|repeat on", t):
        return ("spotify_ctl", "repeat_track")
    if re.fullmatch(r"(?:repeat|loop)\s+(?:this|the)\s+(?:playlist|album)", t):
        return ("spotify_ctl", "repeat_context")
    # Smart Shuffle (Spotify's recommended songs mixed in) — before plain shuffle.
    if re.fullmatch(r"(?:turn\s+)?smart\s+shuffle\s+(?:on|off)|turn\s+(?:on|off)\s+(?:the\s+)?smart\s+shuffle"
                    r"|(?:enable|disable|stop|start|use)\s+(?:the\s+)?smart\s+shuffle|smart\s+shuffle(?:\s+(?:this|it))?", t):
        off = re.search(r"\b(?:off|disable|stop)\b", t) is not None
        return ("spotify_ctl", "smart_off" if off else "smart_on")
    if re.fullmatch(r"(?:turn\s+)?shuffle\s+(on|off)|turn\s+(on|off)\s+shuffle|stop\s+shuffling|"
                    r"(?:enable|disable)\s+shuffle", t):
        on = ("on" in t.split() and "off" not in t.split()) or t.startswith("enable")
        return ("spotify_ctl", "shuffle_on" if on else "shuffle_off")
    return None


_CLOCK = (r"(?:noon|midday|midnight|\d{1,2}(?::\d{2})?\s*(?:a\.?m\.?|p\.?m\.?|o'?clock)?)"
          r"(?:\s+(?:tomorrow|tonight|today|in the morning|in the afternoon|in the evening|at night))?")


def _reminder_request(t: str):
    """Alarms and reminders. Parsed early: the reminder text can hold any command
    ("remind me to open discord in 5 minutes" used to open Discord right away)."""
    t = re.sub(r"^(?:please\s+)?(?:set|create|make|add|put)\s+(?:a\s+|me\s+a\s+)?reminder\s+(?:to|for)\s+",
               "remind me to ", t)
    t = re.sub(r"^(?:can|could|would)\s+you\s+remind me", "remind me", t)
    # ── Alarm / clock-time reminders (before duration reminders & timers) ────
    _alarm = re.fullmatch(r"(?:(?:please\s+)?(?:set|make|create|put)\s+(?:an?\s+|my\s+)?alarm"
                          r"|alarm|wake me(?:\s+up)?)\s+(?:for|at)\s+(" + _CLOCK + r")(?:\s+please)?", t)
    if _alarm:
        return ("alarm", _alarm.group(1))
    _rat = (re.fullmatch(r"remind me\s+(?:at|by)\s+(" + _CLOCK + r")\s+to\s+(.+)", t)
            or re.fullmatch(r"remind me\s+to\s+(.+?)\s+(?:at|by)\s+(" + _CLOCK + r")", t))
    if _rat:
        a, b = _rat.group(1), _rat.group(2)
        return ("reminder_at", a, b) if t.startswith(("remind me at", "remind me by")) \
            else ("reminder_at", b, a)

    # ── Reminder (before timers — "remind me in 10 minutes" has a duration) ──
    _remind = re.search(r"remind me\s+in\s+(.+?)\s+to\s+(.+)", t)
    if _remind:
        return ("reminder", _remind.group(1), _remind.group(2))
    _remind = re.fullmatch(r"remind me\s+to\s+(.+?)\s+in\s+((?:\d+|an?|half an?|a quarter of an?)\s+"
                           r"(?:and a half\s+)?(?:hours?|minutes?|mins?|seconds?|secs?)"
                           r"(?:\s+(?:and\s+)?\d+\s+(?:minutes?|mins?|seconds?|secs?))?)", t)
    if _remind:
        return ("reminder", _remind.group(2), _remind.group(1))
    _later = re.fullmatch(r"remind me\s+(?:to|about)\s+(.+)", t)
    if _later:                     # no time we can read: ask, never run the text as a command
        return ("reminder_at", None, _later.group(1))
    return None


_MORSE = r"(?:morse|mores|moss|morris|horse)(?:\s+code)?"      # STT hears "morse" many ways


def _morse_request(t: str):
    """"open the morse code translator", "translate hello to morse", "decode dot dot dash"."""
    if not re.search(r"\b(?:morse|mores|morris)\b|\b(?:moss|horse)\s+code\b", t):
        m = re.fullmatch(r"(?:decode|translate|what\s+(?:does|is))\s+(?:this\s+)?(.+?)(?:\s+(?:say|mean|spell))?", t)
        if m:
            import morse_code
            if morse_code.spoken_symbols(m.group(1)):
                return ("morse", "decode", m.group(1))
        return None
    if re.fullmatch(rf"(?:(?:open|show|launch|start|bring\s+up|pull\s+up|give\s+me)\s+)?(?:me\s+)?(?:the\s+|a\s+|my\s+)?"
                    rf"{_MORSE}(?:\s+(?:translator|translation|converter|decoder|encoder|window|app|tool|pad))?", t):
        return ("morse", "open", None)
    m = (re.fullmatch(rf"(?:decode|translate|read|what\s+(?:does|is))\s+(?:this\s+|the\s+)?(?:{_MORSE}\s+)?(.+?)"
                      rf"(?:\s+(?:in|from)\s+{_MORSE})?(?:\s+(?:say|mean|spell))?", t))
    if m:
        import morse_code
        if morse_code.spoken_symbols(m.group(1)):
            return ("morse", "decode", m.group(1))
    m = (re.fullmatch(rf"(?:translate|convert|turn|put|change|write|spell|say|type)\s+(.+?)\s+(?:to|into|in|as)\s+{_MORSE}", t)
         or re.fullmatch(rf"(?:what(?:'s|s|\s+is)|how\s+(?:do\s+(?:you|i)|would\s+(?:you|i))\s+(?:say|write|spell|do))"
                         rf"\s+(.+?)\s+in\s+{_MORSE}", t)
         or re.fullmatch(rf"{_MORSE}\s+(?:for|of)\s+(.+)", t))
    if m:
        return ("morse", "encode", m.group(1).strip(" '\""))
    return None


def _spotify_request(t: str):
    """'play X' / 'shuffle my racing playlist' / 'queue X' → ('spotify_play', kind, query, mode)."""
    t = re.sub(r"^(?:can you|could you|would you|please)\s+", "", t)
    t = re.sub(r"\s+(?:please|for me)$", "", t)
    m = (re.fullmatch(r"(?:queue(?:\s+up)?|add)\s+(.+?)\s+(?:to|on|in)\s+(?:the|my)\s+queue", t)
         or re.fullmatch(r"queue(?:\s+up)?\s+(.+)", t))
    if m:
        return ("spotify_play", "track", m.group(1).strip(), "queue")
    # "play my hype playlist on smart shuffle" / "smart shuffle my hnc playlist"
    sm = re.fullmatch(r"(.+?)\s+(?:on|with|in|using)\s+smart\s+shuffle(?:\s+mode)?", t)
    smart = bool(sm)
    if sm:
        t = sm.group(1)
    m = re.fullmatch(r"(play|shuffle|smart\s+shuffle|blast|throw on)\s+(.+?)(?:\s+(?:on|from|in|using)\s+spotify)?", t)
    if not m:
        return None
    smart = smart or m.group(1).startswith("smart")
    if re.fullmatch(r"(?:my|the)\s+(?:liked|saved|favou?rite)\s+(?:songs|tracks|music)|my\s+(?:likes|favou?rites)"
                    r"|(?:my\s+)?liked\s+songs(?:\s+playlist)?", m.group(2)):
        return ("spotify_play", "liked", None,
                "smart" if smart else "shuffle" if m.group(1) == "shuffle" else "play")
    verb, q = m.group(1), m.group(2).strip()
    if re.fullmatch(r"(?:the\s+)?next(?:\s+(?:song|track|one))?", q):
        return ("media", "next")
    if re.fullmatch(r"(?:the\s+)?(?:previous|last)(?:\s+(?:song|track|one))?", q):
        return ("media", "prev")
    if _PLAY_GENERIC.fullmatch(q) or _PLAY_NOT_MUSIC.fullmatch(q):
        return None
    if q in APP_NAMES and q != "spotify":                  # "play rocket league" → the game
        return ("open_app", q, APP_MAP.get(q))
    mode = "smart" if smart else "shuffle" if verb == "shuffle" else "play"
    for rx, kind in (
            (r"my\s+(.+?)\s+playlist", "my_playlist"),        # must be one of yours
            (r"(?:the)\s+(.+?)\s+playlist", "playlist"),
            (r"(?:the\s+)?playlist\s+(?:called\s+)?(.+)", "playlist"),
            (r"(.+?)\s+playlist", "playlist"),
            (r"(?:the\s+)?album\s+(.+)", "album"),
            (r"(?:the\s+)?(.+?)\s+album", "album"),
            (r"(?:some\s+)?(?:songs|music|tracks|stuff)\s+(?:by|from)\s+(.+)", "artist"),
            (r"(?:the\s+)?artist\s+(.+)", "artist"),
            (r"(?:some\s+)?(.+?)\s+(?:songs|music|tracks)", "artist"),
            (r"(?:some\s+)?(.+?)\s+radio", "artist")):
        mk = re.fullmatch(rx, q)
        if mk:
            return ("spotify_play", kind, mk.group(1).strip(), mode)
    mine = re.fullmatch(r"my\s+(.+)", q)
    if mine:                                                # "shuffle my hype": a playlist of yours, if close
        return ("spotify_play", "mine", mine.group(1).strip(), mode)
    if mode in ("shuffle", "smart"):                        # "shuffle drake" → the artist
        return ("spotify_play", "artist", q, mode)
    return ("spotify_play", "track", q, mode)


_SITE_OPEN_VERBS = ("open", "go to", "launch", "show", "load", "take me to",
                    "navigate to", "pull up", "bring up")

# Unambiguous verbs for the fuzzy app fallback — the full lists above include
# words like "get"/"show me"/"end" that appear in ordinary sentences.
_STRONG_OPEN_VERBS  = ("open", "launch", "start", "run", "boot up", "fire up")
_STRONG_CLOSE_VERBS = ("close", "kill", "quit", "exit", "terminate", "force quit")


def _has_any(t: str, phrases) -> bool:
    """Whole-word phrase match — "edge" must not hit "knowledge", "end" not "recommend"."""
    return any(re.search(rf"\b{re.escape(p)}\b", t) for p in phrases)


def _verb_then_app(t: str, verbs, app: str) -> bool:
    """True if a verb is directly followed by the app name, allowing a few filler
    words: "open spotify", "fire up the iracing", "shut down my discord"."""
    alt = "|".join(re.escape(v) for v in sorted(verbs, key=len, reverse=True))
    return re.search(
        rf"\b(?:{alt})\s+(?:(?:up|the|my|me)\s+)*{re.escape(app)}\b", t
    ) is not None


_CURRENCY_CODES = frozenset(CURRENCY_NAMES.values())


def _resolve_currency(name: str) -> str | None:
    name = re.sub(r"^(?:the|my|a|an)\s+", "", name.strip(" .")).strip()
    if name in CURRENCY_NAMES:
        return CURRENCY_NAMES[name]
    return name.upper() if name.upper() in _CURRENCY_CODES else None


_AMOUNT = r"(\d[\d,]*(?:\.\d+)?)"
_SEARCH_SITES = ("youtube", "github", "reddit", "amazon", "wikipedia", "spotify",
                 "maps", "images", "twitch", "steam")
_SITE_ALT = "|".join(_SEARCH_SITES)
_SITE_SEARCH_RES = (  # (regex, query group, site group)
    (re.compile(rf"(?:search|look\s+up|find)\s+(?:on\s+)?({_SITE_ALT})\s+for\s+(.+)"), 2, 1),
    (re.compile(rf"({_SITE_ALT})\s+search\s+(?:for\s+)?(.+)"), 2, 1),
    (re.compile(rf"(?:search\s+for|search|look\s+up|find)\s+(.+?)\s+on\s+({_SITE_ALT})"), 1, 2),
)
_STOCK_FILLER_RE = re.compile(
    r"\b(?:what(?:'s|\s+is)|how(?:'s|\s+is|\s+are)|how\s+much\s+(?:is|are)|check|tell\s+me"
    r"|give\s+me|the|current|price|prices|of|for|stocks?|shares?|share|doing|trading|at"
    r"|today|right\s+now|now|please|on|ticker)\b"
)


# Power actions must be the whole utterance — "shut down discord" closes Discord,
# "restart the timer" / "i can't sleep" must never power-cycle the PC.
_POWER_PRE  = r"(?:(?:please|can you|could you)\s+)?"
_POWER_PC   = r"(?:(?:\s+(?:the|my))?\s+(?:computer|pc|system|machine))?"      # "shut down the…" is half a sentence
_POWER_POST = r"(?:\s+(?:please|now))?"
_SHUTDOWN_RE = re.compile(
    rf"{_POWER_PRE}(?:shut\s?down{_POWER_PC}"
    rf"|(?:power|turn)\s+off(?:\s+(?:the|my))?\s+(?:computer|pc|system|machine)){_POWER_POST}"
)
_RESTART_RE = re.compile(rf"{_POWER_PRE}(?:restart|reboot){_POWER_PC}{_POWER_POST}")
_SLEEP_RE   = re.compile(
    rf"{_POWER_PRE}(?:(?:go\s+to\s+)?sleep(?:\s+mode)?{_POWER_PC}|hibernate{_POWER_PC}"
    rf"|put\s+(?:the|my)\s+(?:computer|pc|system)\s+to\s+sleep){_POWER_POST}"
)
# Never reached by a near match: "start" is 0.83 from "restart" and restarted the PC,
# "sheep" put it to sleep. These need the real words.
_FUZZY_BLOCKED = {"shutdown", "restart", "sleep", "restart_jarvis", "recycle_bin", "clear_notes",
                  "goodnight", "monitors_off", "lock"}
_ABORT_RE   = re.compile(
    r"(?:abort|cancel|stop|don't|do not)(?:\s+(?:it|that|the))?"
    r"(?:\s+(?:shutdown|shut\s+down|restart|reboot|sleep))?(?:\s+please)?"
)

# Spoken arithmetic: "15 times 4" → "15 * 4" (only between numbers).
_SPOKEN_OPS = (
    (r"multiplied\s+by|times", "*"), (r"divided\s+by|over", "/"),
    (r"plus", "+"), (r"minus", "-"),
)

# Phrases that strongly signal an info-seeking question rather than a command.
# Used by the fuzzy fallback to avoid stealing legitimate AI queries.
_QUESTION_RE = re.compile(
    r"^(?:"
    r"what\s+(?:is|are|was|were|does|do|did|would|will)\b(?!\s+(?:playing|on\b))|"
    r"how\s+(?:do|does|did|is|are|can|could|would|to)\b|"
    r"why\s+(?:is|are|did|do|does|would|would)\b|"
    r"who\s+(?:is|was|are|were)\b|"
    r"explain\b|"
    r"describe\b|"
    r"tell\s+me\s+(?:about|how|why|what|when|where)\b|"
    r"can\s+you\s+(?:tell|explain|describe|help)\b|"
    r"could\s+you\s+(?:tell|explain|describe|help)\b|"
    r"what(?:'s| is)\s+the\s+(?:best|difference|meaning|purpose|point|use)\b"
    r")"
)

# One representative, clean trigger phrase per fixed-phrase intent above —
# used only by the fuzzy recovery step at the end of parse_intent. Not derived
# from the checks above (they're inline literals), so if a new fixed-phrase
# intent is added, add its clearest phrase here too.
_FUZZY_CANONICAL_COMMANDS = (
    "what's playing", "play music", "next song", "previous song", "stop music",
    "volume up", "volume down", "mute",
    "what time is it", "what's the date",
    "shutdown", "restart jarvis", "restart", "sleep", "lock screen",
    "screenshot", "what's the weather",
    "read my notes", "clear my notes", "system status",
    "what's in my clipboard",
    "open timer", "cancel timer",
    "close this tab", "pop this tab", "close other tabs",
    "minimize window", "maximize window", "close window",
    "empty recycle bin", "what's my public ip", "what's my ip",
    "check my internet", "battery", "brightness up", "brightness down",
    "dark mode", "light theme", "toggle theme", "open settings",
    "night light on", "night light off",
    "party mode on", "party mode off",
    "flip a coin", "roll a dice", "random number",
    "f1 news", "world news", "news update",
    "switch audio", "shazam this", "what's the ost",
    "set up spotify", "list timers",
    "start stopwatch", "stop stopwatch", "reset stopwatch", "check stopwatch",
    "tell me a joke", "repeat that",
    "good morning", "daily briefing", "next race", "f1 standings",
    "who won the last race", "unmute", "show commands", "close commands",
    "run diagnostics", "repair jarvis", "when is sunset", "air quality",
    "next holiday", "top processes", "summarize my clipboard",
    "play my hype playlist", "shuffle my racing playlist",
    "like this song", "speed test", "what's my ping", "how much storage",
    "clip that", "open my clips", "goodnight", "turn off my monitors",
    "start recording", "stop recording", "play my liked songs", "open my latest download",
    "nhl scores", "pause the timer", "resume the timer", "what's on my calendar today",
    "what do you know about me", "start a pomodoro", "moon phase", "uptime",
    "when's the next bus",
)


# ── Bus / email / WhatsApp ───────────────────────────────────────────────────
_ROUTE = r"(\d{1,3}[a-z]?)"
_ROUTE_NAMED = _ROUTE.replace("(", "(?P<route>", 1)
_POLITE = r"(?:please\s+)?(?:(?:can|could|would)\s+you\s+)?"
_BUS_ASK = re.compile(r"\b(?:when|what\s+time|how\s+long|next|times?|schedule|coming|arriving|leaving|due)\b")
_BUS_VERBS = r"(?:coming|arriving|getting\s+here|here|come|arrive|get\s+here|leaving|leave|due)"


_BUS_NTH = {"first": 1, "1st": 1, "second": 2, "2nd": 2, "third": 3, "3rd": 3, "fourth": 4, "4th": 4}
_BUS_LEAVE_RE = re.compile(
    _POLITE + r"(?:"
    r"(?P<ask>(?:(?:set|create|make|add|put|start|give|i\s+(?:want|need))\s+(?:me\s+)?)?(?:an?\s+|the\s+)?"
    r"(?:reminder|alert|alarm|timer)(?:\s+for\s+me)?\s+(?:(?:to|for\s+when\s+(?:to|i\s+(?:should|need\s+to|have\s+to)))\s+"
    r"(?:leave|go|head\s+out)\s+(?:for|to\s+(?:catch|get|take))|to\s+(?:catch|take)|for)"
    r"|(?:remind|tell|alert|notify|let)\s+me\s+(?:know\s+)?(?:(?:when\s+)?(?:to|i\s+(?:should|need\s+to|have\s+to)))\s+"
    r"(?:(?:leave|go|head\s+out)\s+(?:for|to\s+(?:catch|get|take))|catch|take))"
    r"|(?P<take>(?:i\s+(?:want|wanna|need|have|got)\s+to|i\s+wanna|i(?:'ll|\s+will)|i'm\s+(?:going\s+to|gonna)"
    r"|i\s+am\s+(?:going\s+to|gonna)|let\s+me|let's)\s+(?:take|catch|get)))"
    r"\s+(?P<the>the\s+|my\s+)?(?:(?P<nth>next|" + "|".join(_BUS_NTH) + r")\s+)?"
    r"(?:(?:bus\s+)?" + _ROUTE_NAMED + r"(?P<bus>\s+bus)?|bus)"
    r"(?:\s+(?:to|towards|for|going\s+to)\s+(?P<dest>[a-z' ]+?))?"
    r"(?:\s+(?P<that>(?:that(?:'s|s|\s+is|\s+will\s+be)?|which\s+is|the\s+one)\s+)?"
    r"(?:(?P<verb>coming|comes|arriving|arrives|leaving|leaves|due|here)\s+)?in\s+(?:about\s+|around\s+|like\s+)?"
    r"(?P<mins>\d{1,3}|half\s+an\s+hour|an\s+hour)(?:\s*(?:minutes?|mins?))?(?:\s+from\s+now)?)?")


# "remind me when the 86 comes": an alert, not a question about the time
_BUS_COMES_RE = re.compile(
    _POLITE + r"(?:(?:remind|alert|notify)\s+me|let\s+me\s+know)\s+when\s+"
    r"(?:the\s+|my\s+)(?:(?P<nth>next|" + "|".join(_BUS_NTH) + r")\s+)?"
    r"(?:(?:bus\s+)?" + _ROUTE_NAMED + r"(?:\s+bus)?|bus)"
    r"(?:\s+(?:to|towards|for|going\s+to)\s+(?P<dest>[a-z' ]+?))?\s+"
    r"(?:(?:is|'s)\s+)?(?:about\s+to\s+)?(?:comes?|coming|arrives?|arriving|here|gets\s+here|due|close|near(?:by)?)(?:\s+please)?")


# "remind me for the 86": no direction, handlers/transit.py suggests one
_BUS_FOR_RE = re.compile(
    _POLITE + r"(?:remind|alert|notify)\s+me\s+(?:for|about|of)\s+(?:the|my)\s+(?:next\s+)?"
    r"(?:bus\s+)?" + _ROUTE_NAMED + r"(?:\s+bus)?(?:\s+(?:to|towards|going\s+to)\s+(?P<dest>[a-z' ]+?))?(?:\s+please)?")


def _bus_leave_request(t: str):
    """"set a reminder to leave for the second 86 that is in 30 minutes" → a leave alert for
    that bus. Parsed before reminders: the minutes say when the *bus* comes, not when to ring."""
    if not re.search(r"\d|\bbus\b", t):
        return None
    m = _BUS_FOR_RE.fullmatch(t)
    if m:
        return ("bus_leave", "start", m.group("route")) + ((m.group("dest").strip(),) if m.group("dest") else ())
    m = _BUS_COMES_RE.fullmatch(t)
    if m:
        nth, dest = _BUS_NTH.get(m.group("nth") or "", 1), (m.group("dest") or "").strip() or None
        if nth > 1:
            return ("bus_leave", "start", m.group("route"), dest, nth, None)
        return ("bus_leave", "start", m.group("route")) + ((dest,) if dest else ())
    t = re.sub(r"\bin\s+(about\s+|around\s+|like\s+)?([a-z][a-z -]*?)\s+(minutes?|mins?)\b",
               lambda m: f"in {m.group(1) or ''}{_digits(m.group(2))} {m.group(3)}", t)
    m = _BUS_LEAVE_RE.fullmatch(t)
    if not m:
        return None
    route, nth, mins = m.group("route"), _BUS_NTH.get(m.group("nth") or ""), m.group("mins")
    if route and not (m.group("the") or m.group("nth") or "bus" in t.split()):
        return None                                  # "set an alarm for 8"
    if mins and not route and not (nth or m.group("that") or m.group("verb")):
        return None                                  # "remind me to leave for the bus in 30 minutes": a plain reminder
    if nth == 1:
        nth = None                                   # "the first" = the first one you can make
    if m.group("take") and not (nth or mins):
        return None                                  # "i'll take the 88" is handled in _bus_request
    minutes = None
    if mins:
        minutes = 30 if mins.startswith("half") else 60 if mins.startswith("an") else int(mins)
    dest = (m.group("dest") or "").strip() or None
    if nth or minutes is not None:
        return ("bus_leave", "start", route, dest, nth, minutes)
    return ("bus_leave", "start", route) + ((dest,) if dest else ())


_BUS_WHEN_RE = re.compile(
    r"(?:when(?:'s|s|\s+(?:is|does|will|do))|what\s+time(?:'s|\s+(?:is|does|will))|how\s+long\s+(?:until|till|til|before|for)"
    r"|how\s+(?:far|long)\s+(?:away\s+)?is|where(?:'s|\s+is))\s+(?P<the>the\s+|my\s+)?(?:next\s+)?"
    r"(?:(?P<nth>" + "|".join(_BUS_NTH) + r")\s+)?(?:(?:(?P<b1>bus)\s+|route\s+)?" + _ROUTE_NAMED
    + r"(?P<b2>\s+bus)?|bus)(?:\s+(?:to|towards|for|going\s+to)\s+(?P<dest>[a-z' ]+?))?(?:\s+" + _BUS_VERBS + r")?")


def _bus_when_request(t: str):
    """"when's the second 86", "how long till the 86 to fairmont", "when is the third bus for X"."""
    m = _BUS_WHEN_RE.fullmatch(t)
    if not m or not (m.group("nth") or m.group("route")):
        return None
    if not (m.group("the") or m.group("nth") or m.group("b1") or m.group("b2")):
        return None                                  # "how long till 5"
    nth, dest = _BUS_NTH.get(m.group("nth") or ""), (m.group("dest") or "").strip() or None
    return ("bus", m.group("route"), dest) + ((nth,) if nth and nth > 1 else ())


_ASK_SET = (r"(?:(?:check|tell\s+me|see)\s+(?:if\s+)?)?(?:(?:do\s+i|did\s+i|have\s+i|do\s+you|did\s+you|have\s+you)\s+(?:still\s+)?(?:have|got|set|make|add)"
            r"|(?:is|are)\s+there|there\s+is|there's|i\s+have|is|any|what(?:'s|\s+is|\s+are)?|when(?:'s|\s+is)|show(?:\s+me)?|list|check|read(?:\s+me)?)"
            r"(?:\s+(?:still|currently))?(?:\s+(?:an?|any|my|the|all))*")
_SET_TAIL = r"(?:\s+(?:do\s+i\s+have|did\s+i\s+set|are\s+(?:there|set)))?(?:\s+(?:set|on|still\s+on|active|right\s+now|now|today|coming\s+up|please))*"
_REM = r"(?:reminder|alert|alarm)s?"


# When to ring: "9:50", "950", "9:50 am", "5 minutes earlier", "10 minutes before the bus", "in 5 minutes"
BUS_MOVE_WHEN = (r"(?:\d{1,2}(?::?\d{2})?(?:\s*[ap]\.?m\b\.?)?|\d{1,3}\s+(?:minutes?|mins?)\s+(?:earlier|sooner|later)"
                 r"|\d{1,3}\s+(?:minutes?|mins?)\s+before(?:\s+(?:the\s+bus|it|that))?(?:\s+(?:comes|arrives|gets\s+here|leaves))?"
                 r"|in\s+\d{1,3}\s+(?:minutes?|mins?))")


def _bus_move(t: str):
    """"move the bus reminder to 9:50" — the short forms ("remind me at 950 instead") only mean
    this while an alert is set, so handlers/transit.py move_request turns them into it."""
    m = re.fullmatch(_POLITE + r"(?:move|change|set|switch|push|make)\s+(?:the\s+|my\s+)?bus\s+"
                     rf"(?:reminder|alert|alarm)\s+(?:(?:to|for|at)\s+)?({BUS_MOVE_WHEN})(?:\s+instead)?(?:\s+please)?", _digits(t))
    return ("bus_leave", "move", m.group(1)) if m else None


def _bus_status(t: str) -> bool:
    """"is there a bus reminder", "do i have a reminder for the 86", "are you going to remind me about the bus"."""
    the_bus = rf"(?:the\s+|my\s+|an?\s+)?(?:next\s+)?(?:bus\s+)?(?:{_ROUTE}(?:\s+bus)?|bus)(?:\s+to\s+[a-z' ]+?)?"
    return bool(re.fullmatch(rf"{_ASK_SET}\s+bus\s+{_REM}{_SET_TAIL}", t)
                or re.fullmatch(rf"{_ASK_SET}\s+{_REM}(?:\s+set)?\s+(?:for|about|to\s+(?:leave\s+for|catch|take))\s+{the_bus}{_SET_TAIL}", t)
                or re.fullmatch(rf"(?:are\s+you\s+(?:going\s+to|gonna)|will\s+you)\s+(?:remind|tell|alert|notify)\s+me\s+(?:about|for|when\s+to\s+leave\s+for)\s+{the_bus}", t))


def _bus_request(t: str):
    """("bus", route|None, destination|None) — "when's the next bus", "when's the 88 coming"."""
    if re.fullmatch(r"(?:hide|close|dismiss|clear|remove|get\s+rid\s+of|take\s+(?:down|off))\s+(?:the\s+|my\s+)?"
                    r"bus(?:es)?(?:\s+(?:times?|board|schedule|hud|screen|card))?(?:\s+(?:down|off(?:\s+the\s+screen)?))?", t):
        return ("card", "hide")
    if (re.fullmatch(r"(?:cancel|stop|delete|remove|clear|forget|turn\s+off)\s+(?:the\s+|my\s+)?(?:reminder|alert|alarm)\s+"
                     rf"(?:for|about|to\s+leave\s+for)\s+(?:the\s+|my\s+)?(?:.*\bbus\b.*|{_ROUTE}(?:\s+to\s+.+)?)", t)
            or re.fullmatch(r"(?:stop|don't|do\s+not)\s+(?:remind(?:ing)?|alert(?:ing)?|tell(?:ing)?)\s+me\s+(?:about|for|when\s+to\s+leave\s+for)"
                            rf"\s+(?:the\s+|my\s+)?(?:.*\bbus\b.*|{_ROUTE})", t)):
        return ("bus_leave", "cancel", None)
    move = _bus_move(t)
    if move:
        return move
    if _bus_status(t):
        return ("bus_leave", "status", None)
    when = _bus_when_request(t)
    if when:
        return when
    if re.fullmatch(r"(?:show|display)\s+(?:me\s+)?(?:all\s+(?:of\s+)?(?:the\s+|my\s+)?|more\s+)bus(?:es)?(?:\s+times)?", t):
        return ("bus_screen", None)
    # "I'll take this bus" / "I want to take the 88 to downtown" → leave alert for that bus
    take = (r"(?:i\s+(?:want|wanna|need|have|got)\s+to|i(?:'ll|\s+will)|i'm\s+(?:going\s+to|gonna)|i\s+am\s+(?:going\s+to|gonna)"
            r"|let\s+me|let's)\s+(?:take|catch|get)")
    leave = r"(?:\s+(?:and\s+)?(?:notify|tell|let|remind|alert)\s+me\s+(?:know\s+)?when\s+(?:to|i\s+should|i\s+need\s+to)\s+leave)?"
    if re.fullmatch(rf"{take}\s+(?:this|that|the\s+first|the\s+next)\s+bus{leave}|(?:this|that)\s+bus\s+please", t):
        return ("bus_leave", "this", None)
    m = re.fullmatch(rf"{take}\s+(?:the\s+)?(?:bus\s+)?{_ROUTE}(?:\s+bus)?(?:\s+(?:to|towards|going\s+to)\s+([a-z' ]+?))?{leave}", t)
    if m:
        return ("bus_leave", "start", m.group(1)) + ((m.group(2).strip(),) if m.group(2) else ())
    # "show me the bus times" → bus board on the Command Center
    m = re.fullmatch(rf"(?:show|display|put\s+up|pull\s+up|bring\s+up|open)\s+(?:me\s+)?(?:the\s+|my\s+)?(?:next\s+)?"
                     rf"(?:(?:{_ROUTE}\s+)?bus(?:es)?(?:\s+{_ROUTE})?(?:\s+(?:times|schedule|departures|board))?"
                     rf"|{_ROUTE}\s+(?:times|schedule|departures))(?:\s+on\s+(?:the\s+)?screen)?", t) \
        or re.fullmatch(rf"(?:put\s+)?(?:the\s+)?(?:{_ROUTE}\s+)?bus\s+(?:times|schedule|board)\s+on\s+(?:the\s+)?screen", t)
    if m:
        groups = [g for g in m.groups() if g]
        return ("bus_screen", groups[0] if groups else None)
    # "show 86", "show me just the 86", "only show the 86 bus" → that route alone
    m = re.fullmatch(rf"(?:(?:just|only)\s+)?(?:show|display|put\s+up|pull\s+up|bring\s+up)\s+(?:me\s+)?(?:(?:just|only)\s+)?"
                     rf"(?:the\s+|my\s+)?(?:next\s+)?(?:(?:bus|route|number)\s+)*{_ROUTE}(?:\s+(?:bus(?:es)?|one|times?|only|again|please))*(?:\s+(?:to|towards)\s+[a-z' ]+)?", t)
    if m:
        return ("bus_screen", m.group(1))
    if re.search(r"\b(?:cancel|stop|turn\s+off|clear)\s+(?:the\s+|my\s+)?bus\s+(?:alert|reminder|alarm)\b", t):
        return ("bus_leave", "cancel", None)
    m = re.fullmatch(r"(?:(?:tell|let)\s+me\s+(?:know\s+)?|remind\s+me\s+|alert\s+me\s+)?when\s+"
                     r"(?:to|i\s+should|should\s+i|do\s+i\s+(?:need|have)\s+to|i\s+(?:need|have)\s+to)\s+leave"
                     rf"\s+(?:for|to\s+catch)\s+(?:the\s+)?(?:next\s+)?(?:(?:bus\s+)?{_ROUTE}(?:\s+bus)?|bus)", t)
    if m or re.fullmatch(r"(?:set\s+(?:a|the)\s+)?bus\s+(?:alert|reminder)", t):
        return ("bus_leave", "start", m.group(1) if m else None)
    if re.search(r"\bbus(?:es)?\b", t) and _BUS_ASK.search(t) and not re.search(r"\bschool\s+bus\b|\bbus\s+driver\b", t):
        m = (re.search(rf"\b{_ROUTE}\s+bus\b", t)
             or re.search(rf"\bbus\s+(?:route\s+|number\s+)?{_ROUTE}\b", t))
        route = m.group(1) if m else None
        d = re.search(r"\bbus(?:es)?\b.*?\b(?:to|for)\s+(?!be\b|come\b|get\b|arrive\b|leave\b|me\b)(.+)$", t)
        dest = None
        if d:
            dest = re.sub(rf"\s+(?:{_BUS_VERBS}|today|tonight|now|right\s+now)$", "", d.group(1)).strip() or None
        return ("bus", route, dest)
    m = re.fullmatch(rf"when(?:'s|\s+is|\s+does|\s+will)\s+(?:the\s+)?(?:next\s+)?(?:route\s+)?{_ROUTE}\s+{_BUS_VERBS}"
                     r"(?:\s+(?:to|for)\s+(.+))?", t)
    if m:
        return ("bus", m.group(1), m.group(2))
    return None



_WA = r"(?:whatsapp|whats\s*app|what'?s\s+app)"
_NAME = r"(?:my\s+)?([a-z][a-z' ]{0,28}?)"
_SAY = r"(?:\s*,?\s+(?:saying|that\s+says|to\s+say|and\s+say|telling\s+(?:him|her|them)|that)\s+(.+))?"


def _split_contact(words: str) -> tuple:
    """"mom i'll be late" → ("mom", "i'll be late"): a known contact prefix, else the first word."""
    parts = words.split()
    for n in range(min(3, len(parts) - 1), 0, -1):
        if " ".join(parts[:n]) in WHATSAPP_CONTACTS:
            return " ".join(parts[:n]), " ".join(parts[n:])
    return parts[0], " ".join(parts[1:])


def _whatsapp_request(t: str):
    if re.fullmatch(r"(?:yes\s+|yeah\s+|ok(?:ay)?\s+)?(?:send\s+it|send\s+that|send\s+(?:the\s+)?message|send|yes\s+send(?:\s+it)?)", t):
        return ("send_pending", True)
    if re.fullmatch(r"(?:no\s+)?(?:don't|do\s+not)\s+send(?:\s+it|\s+that|\s+the\s+message)?|cancel\s+(?:the\s+)?(?:message|text)", t):
        return ("send_pending", False)
    if not re.search(rf"\b{_WA}\b", t):
        return None
    m = (re.fullmatch(rf"(?:send\s+(?:a\s+)?{_WA}(?:\s+message)?\s+to|(?:send\s+a\s+)?(?:message|text)|{_WA})\s+"
                      rf"{_NAME}(?:\s+on\s+{_WA})?{_SAY}", t)
         or re.fullmatch(rf"(?:send\s+a\s+)?(?:message|text)\s+(?:to\s+)?{_NAME}\s+on\s+{_WA}{_SAY}", t)
         or re.fullmatch(rf"{_WA}\s+(?:message\s+)?(?:to\s+)?{_NAME}{_SAY}", t)
         or re.fullmatch(rf"send\s+{_NAME}\s+a\s+{_WA}(?:\s+message)?{_SAY}", t))
    if m:
        name, text = m.group(1).strip(), (m.group(2) or "").strip() or None
        if not text and " " in name:
            name, text = _split_contact(name)
        return ("whatsapp", name, text)
    m = re.fullmatch(rf"(?:open|show|pull\s+up)\s+(?:my\s+)?(?:{_WA}\s+)?(?:chat|messages|conversation)\s+with\s+"
                     rf"{_NAME}(?:\s+on\s+{_WA})?", t)
    if m:
        return ("whatsapp", m.group(1).strip(), None)
    return None


_DC = r"(?:discord|this\s+cord|the\s+cord)"          # common STT mishearings


_MSGS = r"(?:messages?|dms?|texts?|pms?|direct\s+messages)"


def _new_messages_request(t: str):
    """"any new messages", "what's new on whatsapp", "who messaged me on discord"."""
    app = r"(?:\s+(?:on|in|from)\s+(?:my\s+)?(?:(?P<wa>" + _WA + r")|(?P<dc>" + _DC + r")))?"
    sent = r"(?:\s+(?:that\s+)?(?:were|was|got|have\s+been|been)?\s*sent\s+to\s+me|\s+(?:did|have|do)\s+i\s+(?:get|got|have))?"
    pats = (
        rf"(?:do\s+i\s+have|have\s+i\s+got|did\s+i\s+get|did\s+i\s+miss|i\s+got|got|any|are\s+there)\s+(?:any\s+)?"
        rf"(?:new\s+|unread\s+)?{_MSGS}{sent}{app}",
        rf"(?:what(?:'s|s|\s+is|\s+are)?\s+)?(?:my\s+)?(?:new|unread|latest)\s+{_MSGS}{sent}{app}",
        rf"(?:read|check|show|tell\s+me|read\s+me|go\s+through)\s+(?:me\s+)?(?:my\s+)?(?:new\s+|unread\s+|latest\s+)?{_MSGS}{app}",
        rf"(?:what(?:'s|s|\s+is)|anything)\s+new\s+(?:on|in)\s+(?:my\s+)?(?:(?P<wa>{_WA})|(?P<dc>{_DC}))",
        rf"(?:did|has)\s+(?:anyone|anybody|someone|somebody)\s+(?:message|messaged|text|texted|dm|dmed|dm'd|pm|write\s+to|written\s+to)(?:\s+me)?{app}",
        rf"who\s+(?:has\s+)?(?:messaged|texted|dmed|dm'd|wrote\s+to|written\s+to)\s+me{app}",
        rf"what\s+{_MSGS}{sent}{app}",
        rf"(?:check|read)\s+(?:my\s+)?(?:(?P<wa>{_WA})|(?P<dc>{_DC}))(?:\s+(?:messages|dms))?",
    )
    for p in pats:
        m = re.fullmatch(p, t)
        if m:
            return ("new_messages", "whatsapp" if m.group("wa") else "discord" if m.group("dc") else None)
    return None
_DC_TARGET = r"(?:my\s+)?([a-z#][a-z0-9#' -]{0,38}?)"


def _discord_message_request(t: str):
    """"message alex on discord saying on in 5" → ("discord_message", "alex", "on in 5")."""
    if not re.search(rf"\b{_DC}\b", t):
        return None
    m = (re.fullmatch(rf"(?:send\s+(?:a\s+)?(?:message|text|dm)\s+to|send|message|dm|text|tell|ping)\s+"
                      rf"{_DC_TARGET}\s+on\s+{_DC}{_SAY}", t)
         or re.fullmatch(rf"(?:send\s+(?:a\s+)?)?{_DC}\s+(?:message|dm|text)\s+(?:to\s+)?{_DC_TARGET}{_SAY}", t)
         or re.fullmatch(rf"(?:send\s+(?:a\s+)?)?(?:message|dm|text)\s+(?:to\s+)?{_DC_TARGET}\s+on\s+{_DC}{_SAY}", t)
         or re.fullmatch(rf"(?:on\s+{_DC}\s*,?\s+)(?:message|dm|text|tell)\s+{_DC_TARGET}{_SAY}", t))
    if m and m.group(2):
        return ("discord_message", m.group(1).strip(), m.group(2).strip())
    m = re.fullmatch(rf"(?:send\s+(?:a\s+)?(?:message|dm)\s+to|message|dm|tell|text)\s+{_DC_TARGET}"
                     rf"\s+on\s+{_DC}\s*,?\s+(.+)", t)        # no "saying": rest is the message
    if m:
        return ("discord_message", m.group(1).strip(), m.group(2).strip())
    m = re.fullmatch(rf"(?:open|show|pull\s+up)\s+(?:my\s+)?(?:{_DC}\s+)?(?:chat|dms?|messages|conversation)\s+"
                     rf"with\s+{_DC_TARGET}(?:\s+on\s+{_DC})?", t)
    if m:
        return ("discord_message", m.group(1).strip(), None)
    return None


# ── Compound commands: "join gaming on discord and open league of legends" ──
# Intents whose argument is free text: "and" inside them is part of the text.
_TEXT_INTENTS = {"discord_message", "whatsapp", "note", "type_text", "translate", "reminder",
                 "reminder_at", "remember_fact", "web_search", "define", "wikipedia", "mode_edit",
                 "layout", "schedule", "find_file", "summarize_file", "morse",
                 "game_sale", "next_episode", "movie", "quran"}
# Never fired as part of a compound — say these on their own.
_NO_COMPOUND = {"ai", "shutdown", "restart", "sleep", "restart_jarvis", "recycle_bin",
                "send_pending", "multi_sequence", "confirm", "app_updates"}
_AND_SPLIT = re.compile(r"\s*,?\s+(?:and\s+then|and\s+also|and|then|also|plus)\s+|\s*,\s+(?=\w)")
_LEAD_VERB = re.compile(r"^(open|close|launch|start|quit|kill|mute|unmute)\s+")


def split_compound(text: str) -> list | None:
    """["join gaming on discord", "open league of legends"] when text is several
    commands joined by and/then, else None. Every part must parse to a real
    command, so 'search for salt and pepper' stays one search. 'open spotify and
    discord' carries the verb over: ['open spotify', 'open discord']."""
    t = text.lower().strip().rstrip(".!?")
    if not _AND_SPLIT.search(t):
        return None
    whole = parse_intent(t)[0]
    if whole in _TEXT_INTENTS or whole == "multi_sequence":
        return None
    raw = [p.strip() for p in _AND_SPLIT.split(t) if p.strip()]
    if len(raw) < 2 or len(raw) > 4:
        return None
    parts, verb = [], None
    for p in raw:
        m = _LEAD_VERB.match(p)
        if m:
            verb = m.group(1)
        intent = parse_intent(p)[0]
        if intent in ("ai", "open_site") and verb and not m:    # "…and discord" → "open discord"
            alt = f"{verb} {p}"
            if parse_intent(alt)[0] not in _NO_COMPOUND:
                p, intent = alt, parse_intent(alt)[0]
        if intent in _NO_COMPOUND:
            return None
        parts.append(p)
    return parts


# ── Modes you make / close, racing telemetry, study, updates, deadlines ─────
_MODE_NAME = r"([a-z0-9][a-z0-9' ]{0,24}?)"
_IP = r"(\d{1,3}(?:\.\d{1,3}){3})"
_RACE_INFO = [
    (r"(?:what(?:'s|\s+is)\s+my\s+(?:race\s+|current\s+)?position|what\s+(?:position|place|pos)\s+am\s+i(?:\s+in)?"
     r"|where\s+am\s+i\s+(?:running|placed|sitting)|what\s+p\s+am\s+i)", "position"),
    (r"(?:how\s+much\s+fuel(?:\s+(?:do\s+i\s+have|have\s+i\s+got|is\s+left|left|do\s+i\s+have\s+left))?"
     r"|fuel\s+(?:check|level|status|left)|how\s+many\s+laps\s+of\s+fuel(?:\s+(?:do\s+i\s+have|left|is\s+left))?"
     r"|what(?:'s|\s+is)\s+my\s+fuel(?:\s+level)?|how\s+(?:far|long)\s+will\s+my\s+fuel\s+last)", "fuel"),
    (r"(?:what(?:'s|\s+is)\s+(?:the\s+|my\s+)?)?gap\s+(?:to\s+)?(?:the\s+)?(?:car\s+|guy\s+|driver\s+)?"
     r"(?:ahead|in\s+front)(?:\s+of\s+me)?|how\s+far\s+(?:ahead\s+is\s+the\s+car\s+in\s+front|behind\s+am\s+i)", "ahead"),
    (r"(?:what(?:'s|\s+is)\s+(?:the\s+|my\s+)?)?gap\s+(?:to\s+)?(?:the\s+)?(?:car\s+|guy\s+|driver\s+)?behind(?:\s+me)?"
     r"|how\s+far\s+(?:back\s+is\s+the\s+car\s+behind|ahead\s+am\s+i)", "behind"),
    (r"(?:what(?:'s|\s+is)\s+(?:the\s+|my\s+)?)?gap\s+to\s+(?:the\s+)?(?:leader|lead|p1|first)", "leader"),
    (r"(?:what\s+was\s+my|what(?:'s|\s+is)\s+my)\s+last\s+lap(?:\s+time)?|my\s+last\s+lap(?:\s+time)?", "last_lap"),
    (r"(?:what(?:'s|\s+is)\s+my|what\s+was\s+my)\s+(?:best|fastest)\s+lap(?:\s+time)?|my\s+(?:best|fastest)\s+lap(?:\s+time)?", "best_lap"),
    (r"how\s+many\s+laps\s+(?:are\s+)?(?:left|remaining|to\s+go)(?:\s+in\s+(?:the\s+)?(?:race|session))?"
     r"|laps\s+(?:left|remaining|to\s+go)", "laps_left"),
    (r"how\s+(?:much\s+time|long)\s+(?:is\s+)?(?:left|remaining)\s+in\s+(?:the\s+|this\s+)?(?:session|race|practice"
     r"|qualifying|quali)|(?:session|race)\s+time\s+(?:left|remaining)", "time_left"),
    (r"how\s+many\s+incidents(?:\s+(?:do\s+i\s+have|have\s+i\s+got|am\s+i\s+on))?|what(?:'s|\s+is)\s+my\s+incident"
     r"(?:\s+count)?|incident\s+count|how\s+many\s+x\s+(?:do\s+i\s+have|am\s+i\s+on)", "incidents"),
]


def _mode_item_request(t: str):
    """Create / change / extend / trim / delete / list / describe modes."""
    if re.fullmatch(r"(?:what|which)\s+modes\s+(?:do\s+i\s+have|are\s+there|have\s+i\s+got|can\s+i\s+use)"
                    r"|(?:list|show)\s+(?:me\s+)?(?:my\s+|all\s+(?:my\s+)?|the\s+)?modes|what\s+are\s+my\s+modes", t):
        return ("mode_edit", "list", None, None)
    m = (re.fullmatch(rf"(?:make|create|add|set\s+up|build|save)\s+(?:me\s+)?(?:a\s+)?(?:new\s+)?mode\s+"
                      rf"(?:called|named)\s+{_MODE_NAME}\s+(?:with|that\s+opens|to\s+open|using|for)\s+(.+)", t)
         or re.fullmatch(rf"(?:make|create|set\s+up|build|save)\s+(?:me\s+)?(?:a\s+|an\s+)?(?:new\s+)?{_MODE_NAME}\s+mode\s+"
                         rf"(?:with|that\s+opens|to\s+open|using|for)\s+(.+)", t)
         or re.fullmatch(rf"(?:change|set|update|make)\s+(?:the\s+|my\s+)?{_MODE_NAME}\s+mode\s+(?:to|so\s+it)\s+(?:open\s+|opens\s+|be\s+)?(.+)", t))
    if m:
        return ("mode_edit", "create", m.group(1).strip(), m.group(2).strip())
    m = re.fullmatch(rf"add\s+(.+?)\s+to\s+(?:the\s+|my\s+)?{_MODE_NAME}\s+mode", t)
    if m:
        return ("mode_edit", "add", m.group(2).strip(), m.group(1).strip())
    m = re.fullmatch(rf"(?:remove|take|drop)\s+(.+?)\s+(?:from|out\s+of)\s+(?:the\s+|my\s+)?{_MODE_NAME}\s+mode", t)
    if m:
        return ("mode_edit", "remove", m.group(2).strip(), m.group(1).strip())
    m = re.fullmatch(rf"(?:delete|forget|get\s+rid\s+of|remove)\s+(?:the\s+|my\s+)?{_MODE_NAME}\s+mode", t)
    if m:
        return ("mode_edit", "delete", m.group(1).strip(), None)
    m = re.fullmatch(rf"what(?:'s|\s+is)\s+in\s+(?:the\s+|my\s+)?{_MODE_NAME}\s+mode"
                     rf"|what\s+does\s+(?:the\s+|my\s+)?{_MODE_NAME}\s+mode\s+(?:open|do|launch)", t)
    if m:
        return ("mode_edit", "describe", (m.group(1) or m.group(2)).strip(), None)
    return None


def _close_mode_request(t: str):
    all_m = modes.all_modes()
    m = re.fullmatch(rf"(?:close|end|stop|exit|quit|shut\s+down|kill|turn\s+off|deactivate|disable|leave)\s+"
                     rf"(?:the\s+|my\s+)?{_MODE_NAME}\s+(?:mode|session|setup)", t)
    if m and modes.mode_key(m.group(1)) in all_m:
        return ("close_sequence", modes.mode_key(m.group(1)))
    m = re.fullmatch(r"(?:i'?m|i\s+am)\s+(?:done|finished|through)\s+(?:with\s+)?(?:the\s+|my\s+)?([a-z]+)(?:\s+(?:mode|session|for\s+now|for\s+today))?", t)
    if m and modes.mode_key(m.group(1)) in all_m:
        return ("close_sequence", modes.mode_key(m.group(1)))
    return None


def _study_request(t: str):
    s = re.sub(r"\s*/\s*", " slash ", t)
    if re.fullmatch(r"(?:stop|end|quit|finish|cancel)\s+(?:the\s+)?quiz", s):
        return ("quiz", "stop", None)
    m = (re.fullmatch(r"(?:start\s+(?:a\s+)?|give\s+me\s+a\s+|do\s+a\s+)?(subnet(?:ting)?|networking|binary)\s+quiz", s)
         or re.fullmatch(r"(?:quiz|test)\s+me(?:\s+on\s+(subnet(?:ting|s)?|networking|binary|subnet\s+masks|ip\s+addressing))?", s))
    if m:
        return ("quiz", "start", m.group(1))
    m = (re.fullmatch(r"(?:what(?:'s|\s+is)\s+(?:the\s+)?)?(?:subnet\s+)?mask\s+(?:for|of)\s+(?:a\s+)?slash\s+(\d{1,2})", s)
         or re.fullmatch(r"what(?:'s|\s+is)\s+(?:a\s+)?slash\s+(\d{1,2})(?:\s+(?:mask|subnet|network|in\s+(?:subnet\s+)?mask))?", s)
         or re.fullmatch(r"how\s+many\s+(?:usable\s+)?(?:hosts|addresses|ips|ip\s+addresses)\s+(?:are\s+)?(?:there\s+)?"
                         r"(?:in|on|for)\s+(?:a\s+)?slash\s+(\d{1,2})(?:\s+(?:network|subnet))?", s)
         or re.fullmatch(r"slash\s+(\d{1,2})\s+(?:subnet\s+)?mask", s))
    if m:
        return ("subnet", "mask", int(m.group(1)))
    m = (re.fullmatch(rf"(?:what(?:'s|\s+is)\s+(?:the\s+)?)?(?:cidr|prefix)(?:\s+(?:length|notation))?\s+(?:for|of)\s+{_IP}", s)
         or re.fullmatch(rf"what\s+(?:slash|prefix)\s+is\s+{_IP}", s)
         or re.fullmatch(rf"convert\s+{_IP}\s+to\s+(?:cidr|a\s+prefix|slash\s+notation)", s))
    if m:
        return ("subnet", "cidr", m.group(1))
    m = re.search(rf"{_IP}\s+slash\s+(\d{{1,2}})\b", s) or re.search(rf"{_IP}\s+(?:mask\s+)?(255\.\d{{1,3}}\.\d{{1,3}}\.\d{{1,3}})", s)
    if m and _has_any(s, ("network", "broadcast", "subnet", "range", "hosts", "address", "addresses",
                          "calculate", "break down", "info", "first", "last", "usable")):
        return ("subnet", "net", f"{m.group(1)}/{m.group(2)}")
    m = re.fullmatch(r"(?:what(?:'s|\s+is)\s+|convert\s+)?(\d{1,10})\s+(?:in|to|into)\s+(binary|hex(?:adecimal)?)", s)
    if m:
        return ("base_convert", m.group(1), "bin" if m.group(2) == "binary" else "hex")
    m = re.fullmatch(r"(?:what(?:'s|\s+is)\s+|convert\s+)?(?:binary\s+)?([01]{2,32})(?:\s+binary)?\s+(?:in|to|into)\s+decimal", s)
    if m:
        return ("base_convert", m.group(1), "dec_from_bin")
    m = re.fullmatch(r"(?:what(?:'s|\s+is)\s+|convert\s+)?(?:hex\s+)?(?:0x)?([0-9a-f]{1,8})(?:\s+hex)?\s+(?:in|to|into)\s+decimal", s)
    if m and (re.search(r"\bhex\b|0x", s) or re.search(r"[a-f]", m.group(1))):
        return ("base_convert", m.group(1), "dec_from_hex")
    return None


_ORDS = r"(last|latest|second|third|fourth|fifth|2nd|3rd|4th|5th|\d)"
_DEVICE = (r"(headphones?|headset|speakers?|desktop\s+speakers|monitor(?:\s+speakers)?|arctis(?:\s+\w+)?"
           r"|steelseries|earbuds|sony(?:\s+headphones)?|xm6|chat(?:\s+channel)?|dgm20|realtek|msi)")


def _round2_intents(t: str):
    """Audio by name, temperatures, clipboard history, screen text, tab summary, layouts."""
    # ── Audio output by name ──
    m = (re.fullmatch(rf"(?:use|switch\s+to|change\s+to|go\s+to|put\s+(?:the\s+)?(?:sound|audio)\s+(?:on|through))\s+"
                      rf"(?:my\s+|the\s+)?{_DEVICE}", t)
         or re.fullmatch(rf"(?:play|send|output|put)\s+(?:the\s+)?(?:sound|audio|music)\s+(?:through|on|to|from|out\s+of)\s+"
                         rf"(?:my\s+|the\s+)?{_DEVICE}", t))
    if m:
        return ("audio_switch", m.group(1).strip())
    if re.fullmatch(r"what\s+(?:audio|sound|output)\s+device\s+am\s+i\s+(?:using|on)|(?:which|what)\s+(?:audio|sound)\s+"
                    r"(?:device|output)(?:\s+is\s+(?:on|active|playing))?|where\s+is\s+(?:the\s+)?(?:sound|audio)\s+"
                    r"(?:going|coming\s+(?:out|from))|what(?:'s|\s+is)\s+my\s+(?:audio|sound)\s+output", t):
        return ("audio_which",)
    # ── Clipboard history ──
    if re.fullmatch(r"clear\s+(?:my\s+|the\s+)?clipboard\s+history|forget\s+what\s+i\s+copied", t):
        return ("clip_history", "clear", 1)
    if re.fullmatch(r"(?:read|show|list|what(?:'s|\s+is)\s+in)\s+(?:me\s+)?(?:my\s+|the\s+)?clipboard\s+history"
                    r"|what\s+(?:have|did)\s+i\s+copy(?:\s+(?:recently|today|lately))?|what\s+have\s+i\s+copied(?:\s+\w+)?", t):
        return ("clip_history", "list", 1)
    if re.fullmatch(r"what\s+did\s+i\s+copy\s+(?:before\s+(?:that|this)|earlier|previously|last\s+time)", t):
        return ("clip_history", "read", 2)
    m = re.fullmatch(rf"what\s+(?:was|is)\s+the\s+{_ORDS}\s+(?:last\s+|most\s+recent\s+)?(?:thing|item|one)\s+i\s+copied", t)
    if m:
        return ("clip_history", "read", m.group(1))
    m = (re.fullmatch(rf"(paste|copy\s+back|restore|put\s+back|bring\s+back)\s+(?:the\s+)?{_ORDS}\s+(?:last\s+|most\s+recent\s+)?"
                      rf"(?:thing|item|one|copy)(?:\s+i\s+copied)?(?:\s+(?:on|to|from)\s+(?:my\s+|the\s+)?clipboard)?", t)
         or re.fullmatch(r"(paste|copy\s+back|restore|bring\s+back)\s+what\s+i\s+copied\s+before\s+(?:that|this)()", t))
    if m:
        return ("clip_history", "paste" if m.group(1) == "paste" else "restore", m.group(2) or "2")
    # ── Screen text (OCR) ──
    tgt = r"(?:my\s+|the\s+|this\s+)(screen|window|monitor)"
    m = (re.fullmatch(rf"read\s+(?:me\s+|out\s+)?(?:what(?:'s|\s+is)\s+on\s+|the\s+text\s+(?:on|in)\s+){tgt}", t)
         or re.fullmatch(rf"read\s+(?:me\s+)?{tgt}", t)
         or re.fullmatch(rf"what\s+does\s+{tgt}\s+say", t))
    if m:
        return ("screen_text", "read", "screen" if m.group(1) in ("screen", "monitor") else "window")
    m = re.fullmatch(rf"(?:copy|grab|get|extract)\s+(?:all\s+)?(?:the\s+)?text\s+(?:from|on|in|off)\s+{tgt}", t)
    if m:
        return ("screen_text", "copy", "screen" if m.group(1) in ("screen", "monitor") else "window")
    m = re.fullmatch(rf"(?:summari[sz]e|sum\s+up)\s+(?:what(?:'s|\s+is)\s+on\s+)?{tgt}", t)
    if m:
        return ("screen_text", "summarize", "screen" if m.group(1) in ("screen", "monitor") else "window")
    m = re.fullmatch(rf"(?:explain|what\s+does)\s+(?:this|the|that)\s+error(?:\s+(?:on|in)\s+{tgt})?(?:\s+mean)?"
                     rf"|explain\s+what(?:'s|\s+is)\s+on\s+{tgt}|what(?:'s|\s+is)\s+wrong\s+(?:on|with)\s+{tgt}", t)
    if m:
        g = next((x for x in m.groups() if x), "window")
        return ("screen_text", "explain", "screen" if g in ("screen", "monitor") else "window")
    # ── Summarise the Brave tab ──
    m = (re.fullmatch(r"(?:summari[sz]e|tldr|tl\s*dr|sum\s+up|give\s+me\s+(?:a\s+)?summary\s+of|recap)\s+(?:this|the|my)\s+"
                      r"(?:current\s+|open\s+)?(page|tab|article|video|website|site|youtube\s+video|post)", t)
         or re.fullmatch(r"what(?:'s|\s+is)\s+this\s+(video|page|article|tab)\s+about", t))
    if m:
        return ("summarize_tab", "video" if "video" in m.group(1) else "page")
    # ── Window layouts ──
    if re.fullmatch(r"(?:what|which)\s+layouts\s+(?:do\s+i\s+have|are\s+(?:there|saved))|(?:list|show)\s+(?:my\s+)?(?:saved\s+)?layouts", t):
        return ("layout", "list", None)
    m = re.fullmatch(r"save\s+(?:this|my|the(?:\s+current)?|the)\s+(?:window\s+)?layout(?:\s+(?:as|for|called|named)\s+(.+))?", t)
    if m:
        return ("layout", "save", (m.group(1) or "default").strip())
    m = (re.fullmatch(r"(?:restore|load|apply|put\s+back|bring\s+back|use)\s+(?:my\s+|the\s+)?(.+?)\s+layout", t)
         or re.fullmatch(r"(?:restore|load|apply)\s+(?:my\s+|the\s+)?(?:window\s+)?layout()(?:\s+(.+))?", t))
    if m:
        name = next((g for g in m.groups() if g), "default").strip()
        return ("layout", "restore", "default" if name in ("my", "the", "this", "window", "my window") else name)
    m = re.fullmatch(r"(?:delete|forget|remove)\s+(?:my\s+|the\s+)?(.+?)\s+layout", t)
    if m:
        return ("layout", "delete", m.group(1).strip())
    return None


# ── Round 4: lectures, dictation, schedules, network tools, downloads, screen time, files ──
_TIME = r"(\d{1,2}(?::\d{2})?(?:\s*[ap]\.?\s?m\.?)?|noon|midnight)"
_DAYS = (r"(every\s+(?:day|night|morning|evening|weekday|weekend|(?:mon|tues|wednes|thurs|fri|satur|sun)day)"
         r"(?:\s+and\s+(?:mon|tues|wednes|thurs|fri|satur|sun)day)*|daily|weekdays|weekends|on\s+weekdays|on\s+weekends"
         r"|on\s+(?:mon|tues|wednes|thurs|fri|satur|sun)days(?:\s+and\s+(?:mon|tues|wednes|thurs|fri|satur|sun)days)*"
         r"|tomorrow|tonight)")


def _schedule_request(t: str):
    """'every weekday at 8 do good morning', 'at 11 pm run goodnight', 'what's scheduled'."""
    m = (re.fullmatch(rf"{_DAYS}\s+at\s+{_TIME}(?:\s+(?:in\s+the\s+)?(morning|evening|night))?\s+(?:do|run|say|and)?\s*(.+)", t)
         or re.fullmatch(rf"at\s+{_TIME}(?:\s+(?:in\s+the\s+)?(morning|evening|night))?\s+{_DAYS}\s+(?:do|run|say|and)?\s*(.+)", t))
    if m:
        g = m.groups()
        if t.startswith("at "):
            when_time, part, days, cmd = g[0], g[1], g[2], g[3]
        else:
            days, when_time, part, cmd = g
        if days in ("tonight",):
            days, part = None, part or "night"
        return ("schedule", "add", days, f"{when_time} {part or ''}".strip(), cmd.strip())
    m = re.fullmatch(rf"at\s+{_TIME}(?:\s+(?:in\s+the\s+)?(morning|evening|night|tonight))?\s+(?:do|run)\s+(.+)", t)
    if m:
        return ("schedule", "add", None, f"{m.group(1)} {m.group(2) or ''}".strip(), m.group(3).strip())
    if re.fullmatch(r"(?:what(?:'s|\s+is)|what\s+have\s+i|what\s+did\s+i)\s+scheduled|(?:list|show|read)\s+(?:me\s+)?"
                    r"(?:my\s+|the\s+)?(?:schedules|scheduled\s+(?:commands|tasks|things))|what\s+(?:commands\s+)?"
                    r"(?:are|do\s+i\s+have)\s+scheduled|my\s+schedules", t):
        return ("schedule", "list", None, None, None)
    if re.fullmatch(r"(?:clear|cancel|delete|remove)\s+(?:all\s+)?(?:my\s+|the\s+)?(?:schedules|scheduled\s+(?:commands|tasks))", t):
        return ("schedule", "clear", None, None, None)
    m = re.fullmatch(r"(?:cancel|delete|remove|stop)\s+(?:my\s+|the\s+)?(.+?)\s+schedule|(?:stop|cancel)\s+(?:the\s+)?scheduled\s+(.+)", t)
    if m:
        return ("schedule", "delete", (m.group(1) or m.group(2)).strip(), None, None)
    return None


_HOSTISH = r"([a-z0-9][a-z0-9.\- ]*?(?:\.|\s+dot\s+)[a-z0-9.\- ]+|\d{1,3}(?:\.\d{1,3}){3}|localhost|my\s+router)"


def _network_request(t: str):
    m = re.fullmatch(rf"(?:run\s+a\s+)?(?:trace\s*route|tracert|trace\s+the\s+route|trace)\s+(?:to\s+)?{_HOSTISH}", t)
    if m:
        return ("net_tool", "trace", m.group(1), None)
    m = (re.fullmatch(rf"(?:do\s+a\s+)?(?:dns\s+lookup|nslookup|look\s*up\s+(?:the\s+)?dns)(?:\s+(?:for|of|on))?\s+{_HOSTISH}", t)
         or re.fullmatch(rf"(?:what(?:'s|\s+is)\s+the\s+ip(?:\s+address)?\s+(?:of|for)|resolve)\s+{_HOSTISH}", t)
         or re.fullmatch(rf"what\s+(?:ip\s+)?does\s+{_HOSTISH}\s+resolve\s+to", t))
    if m:
        return ("net_tool", "dns", m.group(1), None)
    port = r"(\d{1,5}|ssh|https?|ftp|telnet|dns|smtp|rdp|smb|mysql|remote\s+desktop)"
    m = (re.fullmatch(rf"(?:is|check(?:\s+if)?|test)\s+(?:the\s+)?port\s+{port}\s+(?:is\s+)?(?:open\s+)?(?:on|at|for)\s+{_HOSTISH}(?:\s+open)?", t)
         or re.fullmatch(rf"(?:is|check(?:\s+if)?)\s+{_HOSTISH}\s+(?:has\s+)?port\s+{port}\s+open", t))
    if m:
        a, b = m.groups()
        return ("net_tool", "port", a, b) if re.fullmatch(port, a) else ("net_tool", "port", b, a)
    m = re.fullmatch(rf"is\s+port\s+{port}\s+open(?:\s+on\s+(?:this|my)\s+(?:pc|computer))?", t)
    if m:
        return ("net_tool", "port", m.group(1), "localhost")
    # "show me the ports i have opened" / "what ports are open" — listening ports on this PC
    # (a host or a port number above is a port check; "how do i open a port" is a question)
    if (re.search(r"\bports\b", t) and re.search(r"\b(?:open|opened|listening)\b", t)
            and not re.match(r"(?:how|why|can|should|do\s+i\s+need)\b", t)
            and not re.search(r"\bwhat(?:'s|\s+is|\s+are)\s+(?:an?\s+)?open\s+ports?\b", t)
            and not re.search(r"\b(?:on|at|of)\s+(?!this\b|my\b)[a-z0-9-]+(?:\.|\s+dot\s+)", t)):
        return ("net_tool", "listening", None, None)
    if re.fullmatch(r"(?:who(?:'s|\s+is)|what(?:'s|\s+is)|what\s+devices\s+are|which\s+devices\s+are|how\s+many\s+devices\s+are"
                    r"|what\s+is\s+connected|who\s+is\s+connected|what's\s+connected|who's\s+connected)\s+"
                    r"(?:connected\s+)?(?:on|to)\s+(?:my|the)\s+(?:network|wifi|wi-fi|lan|router|internet)"
                    r"|scan\s+(?:my\s+|the\s+)?(?:home\s+)?(?:network|wifi|wi-fi|lan)|(?:list|show)\s+(?:the\s+)?devices\s+on\s+my\s+(?:network|wifi)", t):
        return ("net_tool", "scan", None, None)
    if re.fullmatch(r"(?:tell|let)\s+me\s+(?:know\s+)?when\s+(?:the\s+|my\s+)?(?:internet|wifi|wi-fi|connection|network)"
                    r"(?:'s|\s+is|\s+comes|\s+gets)?\s+(?:back(?:\s+(?:on|up|online))?|working(?:\s+again)?|up(?:\s+again)?)"
                    r"|(?:tell|let)\s+me\s+(?:know\s+)?when\s+(?:i'?m|i\s+am|we're|we\s+are)\s+back\s+online", t):
        return ("net_tool", "watch", None, None)
    return None


def _round4_intents(t: str):
    # ── Lecture recorder ──
    m = (re.fullmatch(r"(?:start\s+)?record(?:ing)?\s+(?:this|the|my|a)\s+(?:lecture|class|lesson|meeting|call|seminar|webinar|tutorial)"
                      r"(?:\s+(?:from|with|on|using|through)\s+(?:my\s+|the\s+)?(mic|microphone))?", t)
         or re.fullmatch(r"(?:start|begin)\s+(?:a\s+|the\s+)?(?:lecture|class|meeting)\s+recording"
                         r"(?:\s+(?:from|with|on|using)\s+(?:my\s+|the\s+)?(mic|microphone))?", t))
    if m:
        return ("lecture", "start", "mic" if m.group(1) or "in the room" in t else "pc")
    if re.fullmatch(r"(?:stop|end|finish)\s+(?:the\s+|this\s+)?(?:recording\s+(?:the\s+|this\s+)?(?:lecture|class|lesson|meeting|call)"
                    r"|(?:lecture|class|lesson|meeting|call)\s+recording)|(?:the\s+)?(?:lecture|class)(?:'s|\s+is)\s+over", t):
        return ("lecture", "stop", None)
    if re.fullmatch(r"how\s+long\s+have\s+i\s+been\s+recording|am\s+i\s+(?:still\s+)?recording|are\s+you\s+(?:still\s+)?recording"
                    r"|is\s+the\s+(?:lecture|recording)\s+(?:still\s+)?(?:recording|going)", t):
        return ("lecture", "status", None)
    if re.fullmatch(r"(?:open|show)\s+(?:me\s+)?(?:my\s+|the\s+)?(?:last\s+|latest\s+)?lecture\s+(?:notes|transcript)", t):
        return ("lecture", "open", None)
    # ── Dictation ──
    if re.fullmatch(r"(?:start|begin|turn\s+on|enable)\s+(?:the\s+)?dictation(?:\s+mode)?|dictation\s+(?:mode|on)|take\s+(?:a\s+)?dictation"
                    r"|(?:i\s+want\s+to|let\s+me)\s+dictate|start\s+dictating", t):
        return ("dictation", True)
    if re.fullmatch(r"(?:stop|end|finish|exit|turn\s+off|cancel|quit)\s+(?:the\s+)?dictat(?:ion|ing)(?:\s+mode)?|dictation\s+off"
                    r"|(?:i'?m\s+)?done\s+dictating", t):
        return ("dictation", False)
    # ── Network tools ──
    r = _network_request(t)
    if r:
        return r
    # ── Downloads ──
    if re.fullmatch(r"(?:tell|let)\s+me\s+(?:know\s+)?when\s+(?:the\s+|my\s+|this\s+|that\s+|steam's\s+)?(?:steam\s+|game\s+|browser\s+)?"
                    r"(?:download|downloads|update|updates)\s+(?:is\s+|are\s+|has\s+|have\s+)?(?:finish(?:es|ed)?|done|complete[sd]?|over)"
                    r"|(?:tell|let)\s+me\s+(?:know\s+)?when\s+(?:steam|it|[a-z0-9' ]{2,30}?)(?:'s|\s+is|\s+has)?\s+(?:done|finished)\s+"
                    r"(?:downloading|updating)|(?:tell|let)\s+me\s+(?:know\s+)?when\s+(?:it|steam)(?:'s|\s+is)?\s+(?:done|finished)", t):
        return ("downloads", "watch")
    if re.fullmatch(r"(?:is|what(?:'s|\s+is))\s+steam\s+(?:still\s+)?(?:downloading|updating)(?:\s+anything)?|is\s+anything\s+(?:still\s+)?downloading"
                    r"|what(?:'s|\s+is)\s+(?:still\s+)?downloading|how(?:'s|\s+is)\s+(?:my|the)\s+download\s+(?:going|doing|coming\s+along)"
                    r"|(?:any|are\s+there\s+any)\s+downloads\s+(?:running|going)", t):
        return ("downloads", "status")
    # ── Screen time ──
    per = r"(?:\s+(today|yesterday|this\s+week))?"
    m = re.fullmatch(rf"what\s+(?:did\s+i\s+do|have\s+i\s+(?:done|been\s+doing))\s+(today|yesterday|this\s+week)(?:\s+on\s+(?:my|the)\s+(?:pc|computer))?"
                     rf"|(?:what(?:'s|\s+is)\s+|show\s+(?:me\s+)?|read\s+)?(?:my\s+)?screen\s*time{per}"
                     rf"|how\s+long\s+(?:have\s+i\s+been|was\s+i)\s+(?:on|at)\s+(?:the|my)\s+(?:pc|computer){per}", t)
    if m:
        p = next((g for g in m.groups() if g), "today")
        return ("screen_time", "week" if "week" in p else p, None)
    m = re.fullmatch(rf"how\s+(?:long|much\s+time)\s+(?:have\s+i\s+(?:spent|been)|did\s+i\s+spend|was\s+i)\s+(?:on|in|using|playing)\s+"
                     rf"(?!the\s+(?:phone|call))([a-z0-9][a-z0-9 .']{{1,30}}?){per}", t)
    if m:
        p = m.group(2) or "today"
        return ("screen_time", "week" if "week" in p else p, m.group(1).strip())
    # ── Summarise a file ──
    if re.fullmatch(r"(?:summari[sz]e|sum\s+up|tldr|give\s+me\s+(?:a\s+)?summary\s+of)\s+(?:my\s+|the\s+)?(?:latest|last|newest|most\s+recent)\s+download"
                    r"|(?:summari[sz]e|sum\s+up)\s+(?:the\s+)?(?:last\s+)?(?:thing|file)\s+i\s+(?:just\s+)?downloaded", t):
        return ("summarize_file", "latest")
    if re.fullmatch(r"(?:summari[sz]e|sum\s+up)\s+(?:it|that\s+file|this\s+file|the\s+file|that\s+document)", t):
        return ("summarize_file", "last")
    m = re.fullmatch(r"(?:summari[sz]e|sum\s+up|give\s+me\s+(?:a\s+)?summary\s+of)\s+(?:my|the)\s+(.+?\s+(?:file|document|pdf|doc|slides|"
                     r"assignment|essay|report|lab|notes|reading|chapter|presentation|resume|cv))", t)
    if m and not re.search(r"\b(?:clipboard|screen|window|page|tab|video)\b", m.group(1)):
        return ("summarize_file", m.group(1))
    m = re.fullmatch(r"(?:summari[sz]e|sum\s+up)\s+(?:my|the)\s+(?:main\s+)?(resume|cv)", t)
    if m:
        return ("summarize_file", m.group(1))
    # ── Find a file ──
    if re.fullmatch(r"open\s+(?:it|that\s+file|the\s+file|that\s+one)", t):
        return ("find_file", "open", None)
    if re.fullmatch(r"(?:show\s+(?:me\s+)?(?:it|that)\s+in\s+(?:the\s+)?(?:folder|explorer)|open\s+(?:the\s+)?folder\s+(?:it's|it\s+is)\s+in"
                    r"|show\s+me\s+where\s+(?:it\s+is|that\s+file\s+is))", t):
        return ("find_file", "folder", None)
    m = (re.fullmatch(r"(?:find|locate)\s+(?:my|the\s+file|the\s+document)\s+(.+)", t)
         or re.fullmatch(r"where(?:'s|\s+is)\s+my\s+((?:.+?\s+)?(?:file|document|assignment|essay|report|resume|pdf|slides|notes|lab|"
                         r"presentation|spreadsheet|homework|project|photo|picture|screenshot|video|capture)s?)", t)
         or re.fullmatch(r"search\s+(?:my\s+)?(?:files|documents|computer|pc)\s+for\s+(.+)", t)
         or re.fullmatch(r"(?:look\s+for|find)\s+(.+?)\s+in\s+my\s+(?:files|documents|downloads|computer)", t))
    if m:
        q = m.group(1).strip()
        if not re.fullmatch(r"(?:phone|iphone|keys?|car|wallet|ip(?:\s+address)?|location|way\s+.*|mouse|cursor|bus)", q) \
                and not re.search(r"\s+on\s+(?:steam|youtube|amazon|reddit|github|twitch|google|maps)$", q):
            return ("find_file", "find", re.sub(r"\s+(?:file|document)$", "", q))
    # ── F1 alerts ──
    f1 = r"(?:f\s?1|f\s+one|formula\s+(?:1|one))"
    m = (re.fullmatch(rf"(?:turn|switch)\s+(on|off)\s+(?:the\s+)?{f1}\s+(?:session\s+)?(?:alerts|notifications|warnings|reminders)", t)
         or re.fullmatch(rf"(?:turn|switch)\s+(?:the\s+)?{f1}\s+(?:session\s+)?(?:alerts|notifications|warnings|reminders)\s+(on|off)", t)
         or re.fullmatch(rf"{f1}\s+(?:alerts|notifications)\s+(on|off)", t))
    if m:
        return ("f1_alerts", m.group(1))
    if re.fullmatch(rf"(?:enable|warn\s+me\s+before)\s+(?:the\s+)?{f1}\s+(?:alerts|sessions)|(?:remind|warn)\s+me\s+before\s+(?:every\s+|each\s+)?{f1}\s+session", t):
        return ("f1_alerts", "on")
    if re.fullmatch(rf"(?:disable|stop)\s+(?:the\s+)?{f1}\s+(?:alerts|notifications|warnings)|stop\s+warning\s+me\s+about\s+{f1}", t):
        return ("f1_alerts", "off")
    if re.fullmatch(rf"(?:are|is)\s+(?:the\s+)?{f1}\s+alerts?\s+on|{f1}\s+alerts(?:\s+status)?", t):
        return ("f1_alerts", "status")
    return _prayer_intents(t)


# Common speech-to-text spellings of the prayer names → canonical key.
_PRAYER_NAMES = {
    "fajr": "fajr", "fajar": "fajr", "fajer": "fajr", "fadjr": "fajr", "fajur": "fajr",
    "dhuhr": "dhuhr", "duhr": "dhuhr", "zuhr": "dhuhr", "zohr": "dhuhr", "zuhur": "dhuhr", "dhuhur": "dhuhr",
    "duhur": "dhuhr", "dhur": "dhuhr", "dohr": "dhuhr", "zohar": "dhuhr", "thuhr": "dhuhr", "duhar": "dhuhr",
    "asr": "asr", "asar": "asr", "aser": "asr", "asir": "asr", "assr": "asr", "asser": "asr",
    "maghrib": "maghrib", "magrib": "maghrib", "maghreb": "maghrib", "magreb": "maghrib", "mughrib": "maghrib",
    "maghrab": "maghrib",
    "isha": "isha", "eesha": "isha", "esha": "isha", "ishaa": "isha",
    "jummah": "jumuah", "jumuah": "jumuah", "jumah": "jumuah", "juma": "jumuah", "jumma": "jumuah",
    "jummuah": "jumuah",
}
# Ramadan meal times: iftar = Maghrib, suhoor ends at Fajr.
_FAST_NAMES = {"iftar": "iftar", "iftaar": "iftar", "iftari": "iftar", "iftar time": "iftar",
               "suhoor": "suhoor", "suhur": "suhoor", "sahur": "suhoor", "sehri": "suhoor", "sehar": "suhoor",
               "seheri": "suhoor", "sahoor": "suhoor", "imsak": "suhoor"}
# What Whisper made of a name that is also ordinary words ("how long till i issue" = Isha).
# Only trusted after a prayer-time question ("how long till…", "when is…"), never alone.
_PRAYER_HEARD = {
    "i issue": "isha", "i shah": "isha", "i sha": "isha", "ishah": "isha", "eisha": "isha", "asia": "isha",
    "a shah": "isha", "issa": "isha", "acer": "asr", "assar": "asr", "asur": "asr",
    "mcgrib": "maghrib", "magreeb": "maghrib", "fajir": "fajr", "fudger": "fajr",
}
_HEARD_RX = "|".join(re.escape(k).replace(r"\ ", r"\s+") for k in sorted(_PRAYER_HEARD, key=len, reverse=True))
_PRAYER_WORD = r"(?:prayer|salah|salat|salaah|namaz|namaaz|athan|adhan|azan|azaan|adan)"


def _prayer_intents(t: str):
    """Prayer times / athan reminders. Fullmatch only — "aisha" (a name) must never match."""
    names = "|".join(sorted(_PRAYER_NAMES, key=len, reverse=True))
    pw = _PRAYER_WORD
    rem = r"(?:reminders?|alerts?|notifications?)"
    m = (re.fullmatch(rf"(?:turn|switch)\s+(on|off)\s+(?:the\s+|my\s+)?{pw}\s+(?:time\s+)?{rem}", t)
         or re.fullmatch(rf"(?:turn|switch)\s+(?:the\s+|my\s+)?{pw}\s+(?:time\s+)?{rem}\s+(on|off)", t)
         or re.fullmatch(rf"{pw}\s+(?:time\s+)?{rem}\s+(on|off)", t))
    if m:
        return ("prayer_alerts", m.group(1))
    if re.fullmatch(rf"(?:enable|start)\s+(?:the\s+)?{pw}\s+(?:time\s+)?{rem}"
                    rf"|remind\s+me\s+(?:(?:for|of|about)\s+(?:every\s+|each\s+)?{pw}s?(?:\s+times?)?"
                    rf"|when\s+it(?:'s|\s+is)\s+(?:time\s+to\s+pray|{pw}\s+time))"
                    rf"|tell\s+me\s+when\s+it(?:'s|\s+is)\s+(?:time\s+to\s+pray|{pw}\s+time)", t):
        return ("prayer_alerts", "on")
    if re.fullmatch(rf"(?:disable|stop)\s+(?:the\s+)?{pw}\s+(?:time\s+)?{rem}|stop\s+reminding\s+me\s+to\s+pray", t):
        return ("prayer_alerts", "off")
    if re.fullmatch(rf"(?:are|is)\s+(?:the\s+|my\s+)?{pw}\s+(?:time\s+)?{rem}\s+on|{pw}\s+{rem}(?:\s+status)?", t):
        return ("prayer_alerts", "status")
    # ── Pause music when it's time to pray ──
    music = r"(?:(?:my|the)\s+)?(?:music|spotify|songs?)"
    when = rf"(?:at|for|during|when\s+it(?:'s|\s+is))\s+(?:the\s+)?{pw}(?:\s+times?)?"
    if re.fullmatch(rf"(?:don't|do\s+not|stop|never)\s+paus(?:e|ing)\s+{music}\s+{when}"
                    rf"|(?:turn|switch)\s+off\s+(?:the\s+)?{pw}\s+music\s+paus(?:e|ing)"
                    rf"|(?:let|keep)\s+{music}\s+(?:play(?:ing)?\s+)?{when}", t):
        return ("prayer_alerts", "music_off")
    if re.fullmatch(rf"(?:always\s+)?paus(?:e|ing)\s+{music}\s+{when}"
                    rf"|(?:turn|switch)\s+on\s+(?:the\s+)?{pw}\s+music\s+paus(?:e|ing)", t):
        return ("prayer_alerts", "music_on")
    # ── Athan recording ──
    athan = r"(?:the\s+)?(?:athan|adhan|azan|azaan|adan|call\s+to\s+prayer)(?:\s+(?:sound|audio|recording))?"
    if re.fullmatch(rf"(?:play|put\s+on)\s+{athan}(?:\s+(?:now|for\s+me))?", t):
        return ("prayer_alerts", "athan_play")
    if re.fullmatch(rf"(?:turn|switch)\s+on\s+{athan}|{athan}\s+on|(?:always\s+)?play\s+{athan}\s+(?:at|for|when\s+it's)\s+(?:the\s+)?{pw}(?:\s+times?)?", t):
        return ("prayer_alerts", "athan_on")
    if re.fullmatch(rf"(?:turn|switch)\s+off\s+{athan}|{athan}\s+off|(?:don't|do\s+not|stop|never)\s+play(?:ing)?\s+{athan}(?:\s+(?:at|for)\s+(?:the\s+)?{pw}(?:\s+times?)?)?|no\s+{athan}", t):
        return ("prayer_alerts", "athan_off")
    # ── Ramadan ──
    ram = r"ramadan\s+(?:mode|reminders?|alerts?)"
    m = re.fullmatch(rf"(?:turn|switch)\s+(on|off)\s+{ram}|{ram}\s+(on|off|auto(?:matic)?)|(?:turn|switch)\s+{ram}\s+(on|off)", t)
    if m:
        v = next(g for g in m.groups() if g)
        return ("prayer_alerts", {"on": "ramadan_on", "off": "ramadan_off"}.get(v, "ramadan_auto"))
    fast = "|".join(sorted(_FAST_NAMES, key=len, reverse=True))
    m = re.fullmatch(rf"(?:(?:when(?:'s|\s+is|\s+does)|what\s+time(?:'s|\s+is|\s+does)|how\s+long(?:\s+is\s+it)?\s+(?:until|till|til|before|to)"
                     rf"|how\s+(?:much|many)\s+(?:time|minutes|hours)(?:\s+is)?(?:\s+left)?\s+(?:until|till|til|before|to|for)"
                     rf"|(?:how\s+much\s+)?time\s+left\s+(?:for|until|till|before))\s+)?(?:the\s+)?({fast})"
                     rf"(?:\s+time)?(?:\s+(?:end|ends|finish|finishes|start|starts|over))?(?:\s+today|\s+(tomorrow))?", t)
    if m and m.group(0) != m.group(1):
        return ("fasting", _FAST_NAMES[m.group(1)], bool(m.group(2)))
    # ── Hijri date / Ramadan / Eid ──
    if re.fullmatch(r"(?:what(?:'s|\s+is)\s+)?(?:the\s+|today's\s+)?(?:islamic|hijri|muslim|arabic)\s+date(?:\s+today)?"
                    r"|what(?:'s|\s+is)\s+(?:the\s+|today's\s+)?date\s+in\s+(?:the\s+)?(?:islamic|hijri)(?:\s+calendar)?"
                    r"|what\s+(?:islamic|hijri)\s+month\s+is\s+it|what(?:'s|\s+is)\s+the\s+(?:islamic|hijri)\s+month", t):
        return ("hijri", "date")
    if re.fullmatch(r"(?:when(?:'s|\s+is|\s+does)|how\s+long\s+(?:until|till|til|before)|how\s+many\s+days\s+(?:until|till|til|before|left\s+(?:until|till))"
                    r"|is\s+it)\s+ramadan(?:\s+(?:start|starts|begin|begins|yet|this\s+year))?"
                    r"|what\s+day\s+of\s+ramadan\s+is\s+it(?:\s+today)?", t):
        return ("hijri", "ramadan")
    if re.fullmatch(r"(?:when(?:'s|\s+is)|how\s+long\s+(?:until|till|til|before)|how\s+many\s+days\s+(?:until|till|til|before))\s+(?:the\s+next\s+)?eid(?:\s+(?:al\s+)?(?:fitr|adha))?", t):
        return ("hijri", "eid")
    # ── Times ──
    m = re.fullmatch(rf"(?:(?:what\s+are|what's|show\s+me|tell\s+me|give\s+me|read\s+me)\s+)?(?:the\s+|today's\s+|(tomorrow's)\s+|my\s+)?"
                     rf"{pw}\s+times?(?:\s+(?:for\s+)?(?:today|(tomorrow)))?(?:\s+please)?"
                     rf"|when\s+(?:do\s+i|should\s+i|can\s+i)\s+pray(?:\s+today|\s+(tomorrow))?", t)
    if m:
        return ("prayer_times", None, any(m.groups()))
    until = r"(?:until|till|til|before|to)"
    ask = (rf"(?:when(?:'s|\s+is|\s+does|\s+do)|what\s+time(?:'s|\s+is|\s+does|\s+do\s+i\s+pray)"
           rf"|what(?:'s|\s+is)\s+the\s+time\s+(?:for|of)|time\s+for|is\s+it(?:\s+time\s+for)?|has"
           rf"|how\s+long(?:\s+is\s+it|\s+is\s+there)?\s+{until}"
           rf"|how\s+(?:much|many)\s+(?:time|minutes|hours)(?:\s+is\s+there|\s+is\s+it|\s+is|\s+do\s+i\s+have)?(?:\s+left)?\s+(?:{until}|for)"
           rf"|how\s+long\s+(?:do\s+i\s+have|have\s+i\s+got|is\s+left|left)(?:\s+left)?\s+(?:for|in|of|{until})"
           rf"|(?:how\s+much\s+)?time\s+left\s+(?:for|in|of|{until}))")
    if re.fullmatch(rf"(?:(?:when(?:'s|\s+is)|what(?:'s|\s+is)|{ask})\s+(?:the\s+)?)?next\s+{pw}(?:\s+time)?", t):
        return ("prayer_times", "next", False)
    tail = (rf"(?:\s+{pw})?(?:\s+time)?(?:\s+(?:start|starts|begin|begins|end|ends|finish|finishes|come\s+in"
            rf"|started|begun|over|in|yet))?(?:\s+today|\s+(tomorrow))?(?:\s+yet)?")
    m = re.fullmatch(rf"{ask}\s+(?:the\s+)?({names}|{_HEARD_RX}){tail}", t)
    if m:
        k = re.sub(r"\s+", " ", m.group(1))
        return ("prayer_times", _PRAYER_NAMES.get(k) or _PRAYER_HEARD[k], bool(m.group(2)))
    m = re.fullmatch(rf"({names}){tail}", t)
    if m and len(m.group(1)) > 3:          # a bare "asr" is too short to trust
        return ("prayer_times", _PRAYER_NAMES[m.group(1)], bool(m.group(2)))
    return None


def _round5_intents(t: str):
    """Where did I leave off, package tracking, daily recap, "do I have any reminders"."""
    if re.fullmatch(rf"{_ASK_SET}\s+reminders?{_SET_TAIL}|(?:my\s+)?reminders", t):
        return ("list_reminders",)
    # "cancel the reminder", "delete all my reminders", "cancel the reminder to call mom".
    # Bus alerts ("cancel the reminder for the 86") are _bus_request's.
    m = re.fullmatch(r"(?:please\s+)?(?:cancel|delete|remove|clear|forget|turn\s+off|get\s+rid\s+of)\s+"
                     r"(?:(all)\s+(?:of\s+)?)?(?:the\s+|my\s+|that\s+|this\s+|those\s+)?(?:(last|latest|new|newest)\s+)?"
                     r"reminders?(?:\s+(?:to|about|for|saying)\s+(.+?))?(?:\s+please)?", t)
    if m and not (m.group(3) and re.search(r"\bbus(?:es)?\b|^(?:the\s+)?\d{1,3}[a-z]?\b", m.group(3))):
        if m.group(3):
            return ("cancel_reminder", m.group(3))
        if m.group(2):
            return ("cancel_reminder", "last")
        plural = re.search(r"\breminders\b", t)
        return ("cancel_reminder", "all" if m.group(1) or plural else None)
    if re.fullmatch(r"where\s+(?:did\s+i|was\s+i|were\s+we|did\s+we)\s+leave\s+off|pick\s+up\s+where\s+i\s+left\s+off"
                    r"|what\s+(?:was\s+i\s+(?:doing|working\s+on)|did\s+i\s+have\s+open)(?:\s+(?:last\s+time|before|yesterday))?"
                    r"|(?:restore|reopen|bring\s+back)\s+(?:my\s+)?(?:last|previous)\s+session", t):
        return ("leave_off",)
    pkg = r"(?:package|parcel|delivery|shipment|order)"
    if re.fullmatch(rf"(?:forget|clear|delete)\s+(?:my\s+)?(?:tracking\s+numbers|{pkg}s|tracked\s+{pkg}s)", t):
        return ("forget_packages",)
    m = re.fullmatch(rf"(?:track|trace)\s+(?:my\s+|this\s+|the\s+|a\s+)?(?:[a-z]+\s+)?{pkg}(?:\s+(?:number\s+)?([0-9a-z][0-9a-z ]{{7,40}}))?"
                     rf"|where(?:'s|\s+is)\s+my\s+(?:[a-z]+\s+)?{pkg}|(?:has|did)\s+my\s+{pkg}\s+(?:arrived?|shipped?|come)"
                     rf"|track\s+(?:it|this|that)", t)
    if m:
        return ("track_package", m.group(1))
    if re.fullmatch(r"(?:give\s+me\s+(?:a|my|the)\s+|my\s+|a\s+)?(?:daily|day's|end\s+of\s+(?:the\s+)?day)\s+(?:recap|summary|rundown)"
                    r"|(?:recap|sum\s+up|summari[sz]e|wrap\s+up)\s+(?:my|the|to)\s*day|how\s+was\s+my\s+day", t):
        return ("daily_recap",)
    return None


# ── Deals, phone, lookups, Quran, lyrics, lecture quiz, voices ───────────────
_WHATS = r"what(?:'s|\s+is|\s+are)\s+"
_NOW = r"(?:\s+(?:right\s+)?now|\s+at\s+the\s+moment|\s+today)?"
_READ = r"(?:(?:can\s+you\s+)?(?:read|recite|tell|show|give)\s+(?:me\s+)?)"
_AYAH = r"(?:ayahs?|ayats?|ayas?|verses?)"
_SURAH = r"(?:surahs?|surat|suras?)"
_FILM = r"(?:movie|film)"
_STATUS_NAMES = "|".join(sorted(map(re.escape, STATUS_PAGES), key=len, reverse=True))
_ROUND6 = [(re.compile(rx), make) for rx, make in (
    # Epic's free games
    (rf"(?:{_WHATS}|any\s+|are\s+there\s+any\s+|which\s+games\s+are\s+)?(?:the\s+)?free\s+(?:epic\s+|pc\s+)?games(?:\s+on\s+epic(?:\s+games)?)?(?:\s+(?:this\s+week|today|right\s+now|now))?"
     rf"|(?:{_WHATS}free\s+on\s+epic(?:\s+games)?|(?:which|what)\s+games\s+are\s+free(?:\s+on\s+epic(?:\s+games)?)?)(?:\s+(?:this\s+week|today|right\s+now|now))?",
     lambda m: ("free_games",)),
    # sales
    (r"(?:tell|let|alert|notify|ping|remind)\s+me\s+(?:know\s+)?(?:when|if|once)\s+(.+?)\s+(?:goes|is|gets|comes)\s+on\s+sale(?:\s+on\s+steam)?"
     r"|watch\s+(.+?)\s+for\s+(?:a\s+)?sales?", lambda m: ("game_sale", "watch", m[1] or m[2])),
    (r"(?:what|which)\s+games\s+are\s+you\s+watching(?:\s+for\s+(?:a\s+)?sales?)?", lambda m: ("game_sale", "list", None)),
    (r"stop\s+watching\s+(?:for\s+)?(?:game\s+|any\s+)?sales|stop\s+watching\s+(.+?)\s+for\s+(?:a\s+)?sales?",
     lambda m: ("game_sale", "stop", m[1])),
    (rf"is\s+(.+?)\s+on\s+sale(?:\s+on\s+steam)?{_NOW}|how\s+much\s+(?:is|does)\s+(.+?)\s+(?:cost\s+)?on\s+steam",
     lambda m: ("game_sale", "check", m[1] or m[2])),
    # "is discord down"
    (rf"(?:check\s+if\s+|is\s+)({_STATUS_NAMES})\s+(?:is\s+)?(?:down|up|broken|working|having\s+(?:any\s+)?(?:issues|problems|trouble|an\s+outage))"
     rf"{_NOW}(?:\s+for\s+everyone)?|what(?:'s|\s+is)\s+wrong\s+with\s+({_STATUS_NAMES})|({_STATUS_NAMES})\s+(?:server\s+)?status",
     lambda m: ("service_status", m[1] or m[2] or m[3])),
    # next episode
    (r"(?:when(?:'s|\s+is|\s+does|\s+will)\s+|what(?:'s|\s+is)\s+)?(?:the\s+)?(?:next|new)\s+episode\s+of\s+(.+?)"
     r"(?:\s+(?:be\s+)?(?:com(?:e|ing)\s+out|air(?:ing|s)?|released?|out))?", lambda m: ("next_episode", m[1])),
    # movies: the word "movie" is always said, so ordinary questions never land here
    (rf"(?:{_WHATS}|which\s+|what\s+)?(?:the\s+)?(?:new\s+)?{_FILM}s\s+(?:are\s+)?(?:(?:out|playing|showing|on)(?:\s+(?:right\s+)?now|\s+in\s+(?:the\s+)?(?:theat(?:er|re)s?|cinemas?))?"
     r"|in\s+(?:the\s+)?(?:theat(?:er|re)s?|cinemas?))(?:\s+(?:right\s+)?now)?|what(?:'s|\s+is)\s+(?:playing|on)\s+(?:at|in)\s+(?:the\s+)?(?:theat(?:er|re)s?|cinemas?|movies)",
     lambda m: ("movie", "playing", None)),
    (rf"(?:recommend|suggest)\s+(?:me\s+)?(?:a|some)\s+(?:good\s+)?{_FILM}s?|{_WHATS}(?:a\s+good|some\s+good|the\s+(?:most\s+)?popular)\s+{_FILM}s?(?:\s+to\s+watch)?{_NOW}",
     lambda m: ("movie", "popular", None)),
    (rf"(?:tell\s+me\s+about\s+|look\s+up\s+|{_WHATS}|how\s+good\s+is\s+|when\s+(?:does|did|is|will)\s+)the\s+{_FILM}\s+(.+?)"
     r"(?:\s+(?:about|rated|com(?:e|ing)\s+out|out|be\s+out|released?))?", lambda m: ("movie", "info", m[1]) if m[1] not in ("about", "rated", "on", "out") else None),
    # security
    (r"(?:(?:are|were)\s+there\s+)?any\s+(?:(?:big|new|major|serious|recent)\s+)*(?:cyber\s*)?security\s+(?:holes?|vulnerabilit(?:y|ies)|flaws?|threats?|bugs?)(?:\s+(today|this\s+week))?"
     rf"|{_WHATS}(?:the\s+)?(?:latest|newest|new)\s+(?:security\s+(?:holes|vulnerabilities|flaws|threats)|vulnerabilities|cves)(?:\s+(today|this\s+week))?",
     lambda m: ("security", "week" if "week" in (m[1] or m[2] or "") else "today", None)),
    (rf"(?:look\s+up\s+|{_WHATS}|tell\s+me\s+about\s+|explain\s+|check\s+|how\s+bad\s+is\s+)?cve[\s-]*(\d{{4}})[\s-]+(\d{{4,7}})",
     lambda m: ("security", "cve", f"CVE-{m[1]}-{m[2]}")),
    # Quran
    (rf"(?:{_WHATS}|{_READ})?(?:the\s+|today's\s+)?(?:quran(?:ic)?\s+)?{_AYAH}\s+of\s+the\s+day|(?:{_WHATS}|{_READ})today's\s+(?:quran\s+)?{_AYAH}",
     lambda m: ("quran", "daily")),
    (rf"{_READ}?(?:the\s+)?ayat[\s-]*(?:ul|al|u)?[\s-]*(?:kursi|kursee|qursi|kursy)", lambda m: ("quran", "verse", "2", 255, 255)),
    (rf"{_READ}?({_AYAH})\s+(\d{{1,3}})(?:\s*(?:to|through|until|-)\s*(\d{{1,3}}))?\s+(?:of|from|in)\s+(?:the\s+)?({_SURAH}\s+)?(.+)",
     lambda m: ("quran", "verse", m[5], int(m[2]), int(m[3] or m[2]))
     if m[4] or m[1][0] == "a" or re.match(r"(?:al|an|ar|as|ash|at|az|ad|adh|ya|ta)[\s-]", m[5]) else None),
    (rf"{_READ}?(?:the\s+)?{_SURAH}\s+(.+?)(?:\s+(?:{_AYAH}|number)\s+(\d{{1,3}})(?:\s*(?:to|through|until|-)\s*(\d{{1,3}}))?)?",
     lambda m: ("quran", "verse", m[1], int(m[2]) if m[2] else None, int(m[3] or m[2]) if m[2] else None)),
    # lyrics
    (r"(?:hide|close|stop|dismiss|turn\s+off|remove|get\s+rid\s+of)\s+(?:the\s+)?lyrics|(?:the\s+)?lyrics\s+off", lambda m: ("lyrics", "stop")),
    (rf"(?:(?:show|give|bring|pull|put)\s+(?:up\s+)?(?:me\s+)?(?:up\s+)?|{_WHATS}|open\s+|turn\s+on\s+)?(?:the\s+)?(?:synced\s+|song\s+)?lyrics"
     r"(?:\s+(?:for|to|of)\s+(?:this|the|that)(?:\s+(?:current\s+)?song)?)?(?:\s+on(?:\s+(?:the\s+)?screen)?)?", lambda m: ("lyrics", "show")),
    # phone reminders
    (r"(?:stop|don't|quit)\s+send(?:ing)?\s+(?:my\s+|any\s+)?(?:(?:reminders|alerts|notifications)\s+)?to\s+my\s+phone|turn\s+off\s+(?:my\s+)?phone\s+(?:reminders|alerts|notifications)",
     lambda m: ("phone", "off")),
    (r"(?:send|push|forward)\s+(?:my\s+|the\s+)?(?:reminders|alerts|notifications)\s+to\s+my\s+phone(?:\s+too)?"
     r"|(?:turn\s+on|enable|set\s+up)\s+(?:my\s+)?phone\s+(?:reminders|alerts|notifications)|(?:connect|set\s+up)\s+my\s+phone", lambda m: ("phone", "on")),
    (r"test\s+my\s+phone(?:\s+(?:reminders|alerts|notifications))?|send\s+(?:a\s+)?test\s+(?:notification\s+|alert\s+|reminder\s+)?to\s+my\s+phone", lambda m: ("phone", "test")),
    # the week
    (r"(?:give\s+me\s+(?:a|my|the)\s+|my\s+|a\s+)?(?:weekly|week's|week)\s+(?:recap|summary|rundown|review)|(?:recap|sum\s+up|summari[sz]e|review)\s+(?:my|the)\s+week|how\s+was\s+my\s+week",
     lambda m: ("weekly_recap",)),
    # quiz from lecture notes ("quiz me" alone stays subnetting)
    (r"(?:quiz|test)\s+me\s+on\s+(?:my\s+|the\s+|this\s+|today's\s+)?(?:last\s+|latest\s+|newest\s+)?(?:lecture|class)(?:\s+notes)?"
     r"|(?:start\s+(?:a\s+)?|give\s+me\s+a\s+)?lecture\s+quiz|(?:make|start|do|give\s+me|quiz\s+me\s+with)\s+(?:me\s+)?(?:some\s+)?flash\s*cards(?:\s+(?:from|on|for)\s+(?:my\s+|the\s+)?(?:last\s+|latest\s+)?(?:lecture|class)(?:\s+notes)?)?",
     lambda m: ("quiz", "start", "lecture")),
    # iRacing ratings and results
    (rf"{_WHATS}my\s+(?:iracing\s+)?(?:i|eye)\s*-?\s*rating|my\s+(?:i|eye)\s*-?\s*rating", lambda m: ("race_stats", "irating")),
    (rf"{_WHATS}my\s+(?:iracing\s+)?safety\s+rating|{_WHATS}my\s+iracing\s+licen[sc]e", lambda m: ("race_stats", "safety")),
    (rf"how\s+did\s+my\s+last\s+race\s+go|how\s+did\s+i\s+do\s+in\s+my\s+last\s+race|(?:{_WHATS}|show\s+me\s+)?my\s+(?:last\s+|recent\s+|iracing\s+)?race\s+results?",
     lambda m: ("race_stats", "results")),
    # JARVIS's voice
    (r"(?:let\s+me\s+hear|compare|try|play)\s+(?:me\s+)?(?:the\s+|your\s+)?(?:different\s+|offline\s+|other\s+)?voices", lambda m: ("voice", "compare")),
    (r"(?:use|switch\s+to|change\s+(?:your\s+voice\s+)?to|try|go\s+back\s+to)\s+(?:the\s+|your\s+)?(george|alan|allan|allen|ryan|offline|online|local|normal)(?:'s)?\s+voice",
     lambda m: ("voice", {"george": "george", "offline": "george", "local": "george", "ryan": "online", "online": "online",
                          "normal": "online"}.get(m[1], "alan"))),
)]


def _round6_intents(t: str):
    s = re.sub(r"^(?:please|hey|so|can\s+you|could\s+you)\s+", "", t.replace("’", "'"))
    s = re.sub(r"\s+please$", "", s)
    for rx, make in _ROUND6:
        m = rx.fullmatch(s)
        if m:
            got = make(m)
            if got:
                return got
    return None


def _new_feature_intents(t: str):
    r = _round5_intents(t) or _round4_intents(t) or _round2_intents(t)
    if r:
        return r
    if re.fullmatch(r"(?:yes|yeah|yep|yup|sure|ok(?:ay)?|do\s+it|go\s+ahead|go\s+for\s+it|yes\s+please|please\s+do"
                    r"|update\s+them|install\s+them|yes\s+do\s+it|yes\s+update\s+them|sounds\s+good)(?:\s+please)?", t):
        return ("confirm", True)
    if re.fullmatch(r"(?:no|nope|nah|no\s+thanks|no\s+thank\s+you|not\s+now|leave\s+them|skip\s+it|don't\s+update"
                    r"(?:\s+them)?|never\s*mind)", t):
        return ("confirm", False)
    r = _mode_item_request(t) or _close_mode_request(t)
    if r:
        return r
    for rx, what in _RACE_INFO:
        if re.fullmatch(rx, t):
            return ("race_info", what)
    r = _study_request(t)
    if r:
        return r
    if re.fullmatch(r"(?:check\s+for|look\s+for|are\s+there\s+(?:any\s+)?|any)\s+(?:app\s+|software\s+|program\s+)?updates"
                    r"(?:\s+(?:for\s+my\s+apps|available))?|do\s+(?:any\s+of\s+)?my\s+apps\s+need\s+(?:updating|updates|to\s+be\s+updated)"
                    r"|(?:what|which)\s+apps\s+(?:need\s+updating|need\s+updates|are\s+out\s+of\s+date|have\s+updates)", t):
        return ("app_updates", "check")
    if re.fullmatch(r"(?:update|upgrade)\s+(?:all\s+)?(?:of\s+)?(?:my\s+|the\s+)?(?:apps|programs|software|applications)"
                    r"|update\s+everything|install\s+(?:the\s+|all\s+)?(?:app\s+)?updates", t):
        return ("app_updates", "update")
    due = r"(?:due|owed)"
    if re.fullmatch(rf"(?:what(?:'s|\s+is)|is\s+anything|do\s+i\s+have\s+anything|anything)\s+{due}\s+today", t):
        return ("deadlines", "today")
    if re.fullmatch(rf"(?:what(?:'s|\s+is)|is\s+anything|do\s+i\s+have\s+anything|anything)\s+{due}\s+tomorrow", t):
        return ("deadlines", "tomorrow")
    if re.fullmatch(rf"(?:what(?:'s|\s+is)|is\s+anything|do\s+i\s+have\s+anything|anything)\s+{due}\s+next\s+week", t):
        return ("deadlines", "next_week")
    if re.fullmatch(r"when(?:'s|\s+is)\s+(?:my\s+|the\s+)?next\s+(?:assignment|deadline|thing|lab|quiz|project)(?:\s+due)?"
                    r"|what(?:'s|\s+is)\s+(?:my\s+)?next\s+(?:assignment|deadline)", t):
        return ("deadlines", "next")
    if re.fullmatch(rf"(?:what(?:'s|\s+is)|is\s+anything|do\s+i\s+have\s+anything|anything)\s+{due}(?:\s+(?:this\s+week|soon))?"
                    r"|(?:what|which)\s+(?:assignments|homework|deadlines|labs)\s+(?:do\s+i\s+have|are\s+(?:due|coming\s+up))(?:\s+this\s+week)?"
                    r"|(?:any|do\s+i\s+have\s+any)\s+(?:assignments|homework|deadlines)(?:\s+due)?(?:\s+this\s+week)?"
                    r"|(?:my\s+)?upcoming\s+(?:deadlines|assignments)|(?:list\s+|read\s+)?my\s+deadlines", t):
        return ("deadlines", "week")
    return None


_CARD_NOUN = r"(?:the\s+)?(?:card|forecast|weather|screen\s+card|info)"


def _card_request(t: str) -> tuple | None:
    """Screen-card controls, quiet mode and resuming a cut-off answer."""
    # "read that out loud" / "read it to me" stay read_selection — the dispatcher
    # reads the card instead when one is on screen.
    if re.fullmatch(r"read\s+(?:it|that|this)\s+out|read\s+(?:out\s+)?(?:the\s+|that\s+)card"
                    r"(?:\s+(?:out|out\s+loud|to\s+me|aloud))?|say\s+it(?:\s+out\s+loud)?|say\s+that\s+out\s+loud"
                    r"|tell\s+me\s+(?:out\s+loud|instead)", t):
        return ("card", "read")
    if re.fullmatch(rf"(?:keep|leave)\s+(?:that|it|this|{_CARD_NOUN})\s+(?:up|on\s+(?:the\s+)?screen|there|open)"
                    rf"|pin\s+(?:that|it|{_CARD_NOUN})|hold\s+(?:that|it)\s+(?:up|on\s+screen)", t):
        return ("card", "pin")
    if re.fullmatch(rf"dismiss(?:\s+(?:that|it|this|{_CARD_NOUN}))?"
                    rf"|(?:hide|clear|remove)\s+(?:that|it|this|{_CARD_NOUN})|close\s+{_CARD_NOUN}"
                    r"|take\s+(?:that|it)\s+(?:down|off(?:\s+the\s+screen)?)|unpin\s+(?:the\s+)?card", t):
        return ("card", "hide")
    if re.fullmatch(r"(?:(?:turn|switch)\s+on|enable|start|activate|go\s+into|switch\s+to|use)\s+(?:quiet|silent|screen)\s+mode"
                    r"|(?:quiet|silent|screen)\s+mode(?:\s+on)?|show\s+(?:me\s+)?(?:answers|it)\s+on\s+(?:the\s+)?screen", t):
        return ("quiet_mode", True)
    if re.fullmatch(r"(?:(?:turn|switch)\s+off|disable|stop|exit|leave|end|cancel)\s+(?:quiet|silent|screen)\s+mode"
                    r"|(?:quiet|silent|screen)\s+mode\s+off|(?:you\s+can\s+)?talk\s+(?:to\s+me\s+)?(?:again|normally)"
                    r"|speak\s+(?:out\s+loud\s+)?(?:again|normally)|voice\s+mode(?:\s+on)?", t):
        return ("quiet_mode", False)
    if re.fullmatch(r"(?:please\s+)?(?:carry\s+on|go\s+on|keep\s+going|continue|resume\s+talking"
                    r"|where\s+were\s+you|you\s+were\s+saying|finish\s+(?:what\s+you\s+were\s+saying|that|your\s+sentence)"
                    r"|sorry\s+(?:carry|go)\s+on|ok(?:ay)?\s+(?:carry|go)\s+on)(?:\s+please)?", t):
        return ("resume_speech",)
    return None


# Greetings / chit-chat: always the AI, never fuzzy-matched to a command.
_SMALL_TALK = re.compile(r"(?:hey|hi|hello|yo|sup|what'?s\s+up|wh?at\s+up|how\s+are\s+you|how's\s+it\s+going"
                         r"|what's\s+good|what's\s+new|good\s+(?:afternoon|evening)|how\s+you\s+doing)"
                         r"(?:\s+(?:jarvis|man|bro|buddy|dude))?")


# ── Reworded commands ────────────────────────────────────────────────────────
# Common ways of saying a command that the rules above miss. Each one maps to a
# catalog phrase, which is parsed again — so the slots and safety checks are the
# normal ones. Without these the phrase went to the AI (1–3 s) and usually came
# back as the same command. Add a line here when ai_misses.jsonl shows a "routed"
# phrase that keeps turning up (tools/ai_bench.py lists ones the parser now takes).
_SPOKEN_UNITS = {"zero": 0, "a": 1, "an": 1, "one": 1, "two": 2, "three": 3, "four": 4,
                 "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10,
                 "eleven": 11, "twelve": 12, "thirteen": 13, "fourteen": 14, "fifteen": 15,
                 "sixteen": 16, "seventeen": 17, "eighteen": 18, "nineteen": 19,
                 "twenty": 20, "thirty": 30, "forty": 40, "fifty": 50, "sixty": 60,
                 "seventy": 70, "eighty": 80, "ninety": 90}
_SPOKEN_NUM_RE = re.compile(
    r"\b(?:(?:a|an|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|thirteen|"
    r"fourteen|fifteen|sixteen|seventeen|eighteen|nineteen|twenty|thirty|forty|fifty|sixty|"
    r"seventy|eighty|ninety|hundred|thousand|and)(?:\s+|-|\b))+")


def _spoken_number(words: str) -> int | None:
    """'a hundred and fifty' → 150, 'twenty five' → 25; None if it isn't a number."""
    total = cur = 0
    seen = False
    for w in re.split(r"[\s-]+", words.strip()):
        if w == "and":
            continue
        if w in _SPOKEN_UNITS:
            if w in ("a", "an") and seen:
                return None
            cur += _SPOKEN_UNITS[w]
        elif w == "hundred":
            cur = (cur or 1) * 100
        elif w == "thousand":
            total += (cur or 1) * 1000
            cur = 0
        else:
            return None
        seen = True
    n = total + cur
    return n if seen and words.strip() not in ("a", "an", "and") and n > 0 else None


def _digits(t: str) -> str:
    """Spoken amounts as digits: 'fifty pounds to euros' → '50 pounds to euros'."""
    def sub(m):
        words = m.group(0)
        tail = re.search(r"(?:\b(?:a|an|and)[\s-]*)+$", words)   # "thirty five an hour": "an" isn't the number
        if tail and tail.start() > 0:
            words, rest = words[:tail.start()], words[tail.start():]
        else:
            rest = ""
        n = _spoken_number(words)
        return f"{n} {rest}" if n is not None else m.group(0)
    return re.sub(r"\s+", " ", _SPOKEN_NUM_RE.sub(sub, t)).strip()


_REWORD_LEAD = re.compile(r"^(?:(?:hey|ok|okay|yo)\s+)?(?:jarvis\s+)?(?:(?:can|could|would|will)\s+you\s+"
                          r"(?:please\s+)?|please\s+)?")
_REWORD_TAIL = re.compile(r"\s+(?:please|for me|real quick|right now|jarvis)$")
_ROLE_APPS = (   # "i need my web browser" → open brave (first one installed)
    (r"(?:web\s+)?browser|the\s+internet", ("brave", "chrome", "edge")),
    (r"code\s+editor|ide", ("vs code",)),
    (r"game\s+(?:store|launcher|library)|games\s+(?:store|launcher|library)", ("steam",)),
    (r"chat\s+app|voice\s+chat|(?:thing|app)\s+i\s+(?:chat|talk|call)\s+(?:with|to)\s+"
     r"(?:my\s+)?(?:friends|mates|people|the\s+boys)(?:\s+on)?", ("discord",)),
    (r"music\s+(?:app|player)", ("spotify",)),
    (r"text\s+editor", ("notepad",)),
    (r"file\s+(?:explorer|manager)|files", ("explorer",)),
    (r"word\s+processor", ("word",)),
    (r"spreadsheet(?:\s+app)?|spreadsheets", ("excel",)),
)
_ROLE_RE = re.compile(
    r"(?:open|launch|start|fire\s+up|boot\s+up|load\s+up|bring\s+up|pull\s+up|get|i\s+need|"
    r"i\s+want|give\s+me)(?:\s+me)?(?:\s+up)?\s+(?:my\s+|the\s+|a\s+)?(.+?)(?:\s+up)?")
_WEATHER_WORDS = (r"cold|chilly|freezing|hot|warm|rainy|sunny|windy|snowy|nice|humid|wet")
_REWORDS = [   # (fullmatch pattern, catalog phrase or function of the match)
    (r"(?:open|show\s+me|check|bring\s+up|pull\s+up)\s+(?:my\s+|the\s+)?(?:e-?\s?mails?|mail|inbox)", "open outlook"),
    (r"(?:open|show\s+me|check|bring\s+up|pull\s+up)\s+(?:my\s+|the\s+)?calendar", "what's on my calendar today"),
    # volume
    (r"(?:crank|pump|bump|ramp|turn)\s+(?:up\s+)?(?:the\s+|my\s+|this\s+)?(?:music|volume|sound|tunes|jams)"
     r"(?:\s+up)?(?:\s+a\s+(?:bit|little|touch|notch|tad))?", "volume up"),
    (r"i\s+(?:can\s+barely|can\s+hardly|can't|cant|cannot|can\s+not)\s+hear\s+"
     r"(?:this|it|that|the\s+music|the\s+sound|the\s+video|anything)", "volume up"),
    (r"(?:it's|its|it\s+is|this\s+is|that's|thats|the\s+music\s+is|music's|the\s+sound\s+is)"
     r"(?:\s+(?:way|far|a\s+bit|kinda|really|so|a\s+little))?\s+too\s+(loud|quiet)(?:\s+in\s+here)?",
     lambda m: "volume down" if m.group(1) == "loud" else "volume up"),
    # weather
    (rf"(?:is\s+it|will\s+it\s+be|is\s+it\s+going\s+to\s+be|is\s+it\s+gonna\s+be|it\s+gonna\s+be|gonna\s+be)"
     rf"\s+(?:{_WEATHER_WORDS})(?:\s+(?:out|outside))?(?:\s+(today|tonight|tomorrow))?",
     lambda m: "weather tomorrow" if m.group(1) == "tomorrow" else "what's the weather"),
    (r"(?:do|will|should)\s+i\s+(?:need|bring|take|want)\s+(?:an?\s+)?(?:umbrella|jacket|coat|sunscreen|"
     r"hoodie|sweater|raincoat)(?:\s+(today|tonight|tomorrow))?",
     lambda m: "weather tomorrow" if m.group(1) == "tomorrow" else "what's the weather"),
    # music
    (r"this\s+(?:song|track|tune)\s+(?:sucks|is\s+(?:trash|garbage|bad|terrible|awful|boring|mid))"
     r"|i\s+(?:hate|don't\s+like|dont\s+like)\s+this\s+(?:song|track|tune)", "skip"),
    (r"(?:throw|put|stick|chuck|slap|whack)\s+on\s+some\s+(?:tunes|music|songs|beats|jams)", "play some music"),
    (r"what\s+(?:tune|song|track|music)\s+is\s+(?:this|playing|on)(?:\s+(?:right\s+)?now)?", "what's playing"),
    (r"what(?:'s|\s+is)\s+(?:that|this)\s+(?:tune|song|track)(?:\s+called)?", "what song is this"),
    # timers and reminders
    (r"wake\s+me(?:\s+up)?\s+in\s+(.+)", lambda m: f"set a timer for {m.group(1)}"),
    (r"(?:give\s+me\s+a\s+heads\s+up|ping\s+me|nudge\s+me|shout\s+at\s+me|let\s+me\s+know|tell\s+me)"
     r"\s+in\s+(.+?)\s+to\s+(.+)", lambda m: f"remind me in {m.group(1)} to {m.group(2)}"),
    # screen, battery, storage, slow PC
    (r"(?:snap|grab|take|get|capture|save)(?:\s+me)?\s+(?:a\s+|an\s+)?(?:picture|pic|photo|image|shot|"
     r"snapshot|capture)\s+of\s+(?:my\s+|the\s+)?(?:screen|display|monitor|desktop)"
     r"|(?:capture|snap|grab)\s+(?:my\s+|the\s+)?(?:screen|display|desktop)", "take a screenshot"),
    (r"how\s+much\s+(?:juice|charge|battery(?:\s+life)?)\s+(?:.+\s+)?(?:left|have|got)", "battery"),
    (r"(?:is\s+)?(?:my\s+|the\s+)?(?:disk|drive|hard\s+drive|ssd|c\s+drive|storage)\s+(?:is\s+)?"
     r"(?:full|almost\s+full|nearly\s+full|running\s+out|filling\s+up)"
     r"|am\s+i\s+(?:running\s+)?(?:out\s+of|low\s+on)\s+(?:space|storage|disk\s+space)|storage",
     "how much storage do i have"),
    (r"why\s+is\s+(?:my\s+|the\s+)?(?:pc|computer|laptop|system)\s+(?:so\s+|really\s+|being\s+)?"
     r"(?:slow|laggy|lagging|sluggish)(?:\s+(?:right\s+now|today))?"
     r"|(?:my\s+|the\s+)?(?:pc|computer|laptop)\s+is\s+(?:so\s+|really\s+)?(?:slow|laggy|lagging)",
     "what's using my cpu"),
    # focus
    (r"(?:let's|lets|time\s+to|i\s+want\s+to|i\s+wanna|i\s+need\s+to)(?:\s+(?:knock\s+out|do|get|start|"
     r"get\s+some|get\s+in))?(?:\s+some)?\s+(?:studying|study|revision|revising)(?:\s+(?:time|session))?"
     r"(?:\s+(?:with\s+a\s+pomodoro|without\s+(?:any\s+)?distractions|with\s+no\s+distractions))?"
     r"|(?:start|begin|do)\s+a\s+pomodoro", "start focus"),
    # files and deadlines
    (r"(?:find|get|pull\s+up|locate)\s+(?:me\s+)?(?:that|the|my)\s+(.+?)\s+(?:document|doc|file|pdf)",
     lambda m: f"find my {m.group(1)}"),
    (r"(?:open|show\s+me|pull\s+up|bring\s+up|dig\s+up|get|grab)\s+(?:me\s+)?(?:my|the)\s+(resume|résumé|cv)",
     lambda m: ("open_named", m.group(1))),
    (r"(?:open|pull\s+up|bring\s+up)\s+(?:me\s+)?(?:that|the|my)\s+(.+?)\s+"
     r"(?:document|doc|file|pdf|spreadsheet|presentation|slides|essay|report)",
     lambda m: ("open_named", m.group(1))),
    (r"(?:make|set|use)\s+(?:that|it|this|that\s+one|this\s+one)\s+(?:as\s+)?my\s+main\s+(.+)"
     r"|(?:that's|thats|that\s+is|this\s+is)\s+my\s+main\s+(.+)",
     lambda m: ("pin", m.group(1) or m.group(2))),
    (r"where\s+did\s+i\s+(?:save|download|store|put)\s+(?:my|the|that)\s+(.+?)(?:\s+(?:file|document|doc))?",
     lambda m: f"find my {m.group(1)}"),
    (r"what\s+(?:assignments|homework|coursework|projects|labs|quizzes|work)(?:\s+(?:do\s+i\s+have|have\s+i\s+got|"
     r"is|are))?\s+(?:due|coming\s+up)(?:\s+(?:soon|this\s+week))?"
     r"|(?:do\s+i\s+have|have\s+i\s+got|is\s+there|are\s+there)\s+(?:any\s+)?(?:assignments|homework|"
     r"coursework|deadlines)(?:\s+due)?(?:\s+(?:soon|this\s+week))?", "what's due this week"),
    # look and feel
    (r"(?:switch|change|set|turn|put)\s+(?:the\s+)?(?:theme|windows|pc|it)\s+(?:to\s+|into\s+|on\s+)?"
     r"(dark|light)(?:\s+(?:mode|theme))?", lambda m: f"switch to {m.group(1)} mode"),
    (r"turn\s+(?:the\s+)?(?:lights?|brightness)\s+(down|up)\s+on\s+(?:the\s+|my\s+)?(?:screen|monitor|display)",
     lambda m: f"brightness {m.group(1)}"),
    (r"(?:make|set)\s+(?:the\s+|my\s+)?(?:screen|monitor|display)\s+(darker|dimmer|brighter|lighter)"
     r"|(dim|darken|brighten)\s+(?:the\s+|my\s+)?(?:screen|monitor|display)"
     r"|(?:the\s+|my\s+)?(?:screen|monitor|display)\s+is\s+(?:way\s+|far\s+|a\s+bit\s+|really\s+|so\s+)?"
     r"too\s+(bright|dark)",
     lambda m: "brightness " + ("down" if (m.group(1) or m.group(2) or m.group(3))
                                in ("darker", "dimmer", "dim", "darken", "bright") else "up")),
    # markets: "is bitcoin up today"
    (r"(?:is|how's|hows|how\s+is)\s+(" + "|".join(sorted((re.escape(c) for c in CRYPTO_IDS), key=len, reverse=True))
     + r")\s+(?:up|down|doing(?:\s+well)?|crashing|pumping|dumping|mooning)(?:\s+(?:today|right\s+now|this\s+week))?",
     lambda m: f"price of {m.group(1)}"),
    # F1
    (r"f1\s+(?:points(?:\s+table)?|table|leaderboard|ladder)|who's\s+leading\s+f1|who\s+is\s+leading\s+f1",
     "f1 standings"),
    # "try again" after a command — run the last one again (handlers: state.last_command)
    (r"(?:try|do|run)\s+(?:that|it)\s+again|try\s+again|again|redo(?:\s+that)?|one\s+more\s+time",
     None),
]
_REWORDS = [(re.compile(p), c) for p, c in _REWORDS]
_HOW_MANY_CUR = re.compile(r"how\s+(?:many|much)\s+([a-z][a-z. ]*?)\s+(?:is|are|do\s+i\s+get\s+for|"
                           r"would\s+i\s+get\s+for|for)\s+(.+)")


def _reworded(t: str) -> tuple | None:
    s = _REWORD_TAIL.sub("", _REWORD_LEAD.sub("", t, count=1)).strip()
    for rx, canon in _REWORDS:
        m = rx.fullmatch(s)
        if m:
            if canon is None:
                return ("redo", None)
            phrase = canon(m) if callable(canon) else canon
            if isinstance(phrase, tuple):       # a file action, not a phrase to re-parse
                return ("find_file", phrase[0], phrase[1])
            out = parse_intent(phrase)
            return out if out[0] != "ai" else None
    m = _ROLE_RE.fullmatch(s)
    if m:
        for rx, apps in _ROLE_APPS:
            if re.fullmatch(rx, m.group(1)):
                app = next((a for a in apps if APP_MAP.get(a)), None)
                if app:
                    return parse_intent(f"open {app}")
                break
    # "how many dollars is a hundred euro", "convert fifty pounds to euros"
    m = _HOW_MANY_CUR.fullmatch(s)
    phrase = f"convert {_digits(m.group(2))} to {m.group(1)}" if m else _digits(s)
    if phrase != s:
        out = parse_intent(phrase)
        if out[0] == "currency":
            return out
    return None


# ── Pay maths: "yearly salary at 35 an hour", "how about 30 an hour", "60k a year hourly" ──
_WAGE_AMT = r"\$?\s*(\d+(?:[.,]\d+)?)\s*(k|thousand|grand)?\s*(?:dollars?\s*|bucks\s*)?"
_WAGE_HOURLY = re.compile(_WAGE_AMT + r"(?:(?:an|per|a|/)\s*hour|hourly|/hr|an\s+hr)\b")
_WAGE_YEARLY = re.compile(_WAGE_AMT + r"(?:(?:a|per|/)\s*year|annually|yearly|salary)\b"
                          r"|salary\s+of\s+" + _WAGE_AMT)
_WAGE_PERIOD = (("year", r"year|yearly|annual|annually|salary|a\s+yr"), ("month", r"month|monthly"),
                ("week", r"week|weekly|paycheck"), ("day", r"day|daily"), ("hour", r"hour|hourly"))
_WAGE_HOURS = re.compile(r"(\d+(?:\.\d+)?)\s*(?:hours?|hrs?)\s+(?:a|per|each|every|in\s+a)\s+week")
_WAGE_LEAD = (r"(?:(?:and|so|ok|okay|but)\s+)?(?:(?:how|what)\s+about|what\s+if(?:\s+(?:i|it's|it\s+is|it\s+was))?"
              r"(?:\s+(?:work|worked|did|do|only\s+work|only\s+worked))?|if\s+i\s+(?:work|worked)|make\s+it|change\s+it\s+to"
              r"|i\s+(?:work|only\s+work)|with|at)")
# "how about 35 hours a week" / "make it 30 hours": same pay, new hours
_WAGE_HOURS_ONLY = re.compile(_WAGE_LEAD + r"\s+(\d+(?:\.\d+)?)\s*(?:hours?|hrs?)(?:\s+(?:a|per|each|every|in\s+a)\s+week)?"
                              r"(?:\s+instead)?|(\d+(?:\.\d+)?)\s*(?:hours?|hrs?)\s+(?:a|per)\s+week(?:\s+instead)?")


def _wage_request(t: str):
    """('wage', amount, 'hour'|'year', target period or None, hours a week or None)."""
    t = _digits(t.replace(",", ""))
    h = _WAGE_HOURS_ONLY.fullmatch(t)
    if h:
        hrs = float(h.group(1) or h.group(2))
        return ("wage", None, None, None, hrs) if 0 < hrs <= 100 else None
    hours = _WAGE_HOURS.search(t)
    hours = float(hours.group(1)) if hours else None
    rest = _WAGE_HOURS.sub(" ", t)
    m, unit = _WAGE_HOURLY.search(rest), "hour"
    if not m:
        m, unit = _WAGE_YEARLY.search(rest), "year"
    if not m:
        # "what about monthly" / "and per week" after a pay question: same amount, new period
        f = re.fullmatch(r"(?:(?:and|so|ok|okay|but)\s+)?(?:(?:how|what)\s+about\s+|what(?:'s|\s+is)\s+(?:that\s+|it\s+)?"
                         r"|what\s+would\s+(?:that|it)\s+be\s+)?(?:per\s+|a\s+|an\s+|by\s+the\s+|each\s+|in\s+a\s+)?"
                         r"(year|yearly|annually|month|monthly|week|weekly|day|daily|hour|hourly)", rest.strip())
        if f and (rest.strip().split()[0] in ("and", "so", "ok", "okay", "but", "how", "what", "what's")):
            word = f.group(1)
            period = next(p for p, rx in _WAGE_PERIOD if re.fullmatch(rx, word))
            return ("wage", None, None, period, hours)
        return None
    num, mult = (m.group(1), m.group(2)) if m.group(1) else (m.group(3), m.group(4))
    amount = float(num.replace(",", ".")) * (1000 if mult else 1)
    others = rest[:m.start()] + " " + rest[m.end():]
    period = next((p for p, rx in _WAGE_PERIOD if p != unit and re.search(rf"\b(?:{rx})\b", others)), None)
    follow_up = re.fullmatch(r"(?:and|so|ok|okay)?\s*(?:how|what)\s+(?:about|for)\s+.+|and\s+.+|(?:at|for)\s+.+", rest.strip())
    if period is None and hours is not None:
        return ("wage", amount, unit, None, hours)   # "35 an hour at 30 hours a week"
    if period is None and not follow_up:
        return None                     # "i get paid 20 an hour" alone isn't a question
    if period is None and not re.fullmatch(r"(?:(?:and|so|ok|okay)\s+)?(?:(?:how|what)\s+(?:about|for)|at|for)?\s*"
                                           + _WAGE_AMT + r"\S*(?:\s+\S+){0,3}", rest.strip()):
        return None
    return ("wage", amount, unit, period, hours)


# "open claude code" → a terminal in the JARVIS folder running `claude`. A bare "open claude"
# stays the claude.ai site; "cloud" is how speech-to-text often hears "Claude".
_CLAUDE = r"(?:claude|claud|cloud|clawed|clod)"
_CLAUDE_VERB = r"(?:(?:open|launch|start|run|fire\s+up|boot\s+up|bring\s+up|pull\s+up|load\s+up)\s+)"
_JARVIS_PROJ = r"(?:the\s+)?jarvis(?:\s+(?:folder|project|code|repo|directory))?"
_CLAUDE_CODE_RE = re.compile(
    rf"{_CLAUDE_VERB}?(?:up\s+)?{_CLAUDE}\s+code(?:\s+(?:for|in|on|with)\s+{_JARVIS_PROJ})?(?:\s+please)?"
    rf"|{_CLAUDE_VERB}{_CLAUDE}\s+(?:for|in|on|with)\s+{_JARVIS_PROJ}(?:\s+please)?"
    rf"|{_CLAUDE_VERB}{_JARVIS_PROJ}\s+(?:in|with)\s+{_CLAUDE}(?:\s+code)?(?:\s+please)?"
    rf"|(?:let's\s+|i\s+want\s+to\s+)?work\s+on\s+jarvis\s+with\s+{_CLAUDE}(?:\s+code)?")

_HOME_POSTAL = r"(?:postal|post|zip)\s*codes?|zip"
_HOME_ADDR = r"(?:full\s+|mailing\s+|street\s+)?address"
_HOME_RE = re.compile(
    r"(?:(?P<copy>copy|paste)\s+)?"
    r"(?:(?:what(?:'s|s|\s+is)|tell\s+me|give\s+me|say|read\s+(?:me|out)|remind\s+me\s+(?:of\s+)?)\s+)?"
    r"(?:my|our)\s+(?:(?:home|house)(?:'s)?\s+)?"
    rf"(?:(?P<postal>{_HOME_POSTAL})|(?P<addr>{_HOME_ADDR}))"
    r"(?:\s+(?:again|please|to\s+(?:the\s+|my\s+)?clipboard))*")


def _home_address_request(t: str) -> tuple | None:
    """("home_address", "postal" | "address", copy?) — a fixed answer from local_secrets,
    never the AI. Only *your* address: "what's my ip address" / "my email address" don't match."""
    m = _HOME_RE.fullmatch(t)
    if m:
        return ("home_address", "postal" if m.group("postal") else "address", bool(m.group("copy")))
    if re.fullmatch(r"where\s+do\s+i\s+live|what(?:'s|\s+is)\s+the\s+(?:postal|zip)\s+code\s+"
                    r"(?:here|at\s+home|(?:at|of|for)\s+(?:my\s+)?(?:home|house|place|(?:home\s+)?address))", t):
        return ("home_address", "address" if "live" in t else "postal", False)
    return None


_STUTTER_RE = re.compile(r"^((?:\S+\s+){1,5}?\S+)\s+\1(?=\s|$)")


def parse_intent(text: str) -> tuple:
    t = text.lower().strip().rstrip(".!?")
    if not t:
        return ("ai", "")
    # A stuttered start ("how long   how long till isha") counts once — two words or more,
    # so a doubled single word ("bye bye") is left alone.
    t = _STUTTER_RE.sub(r"\1", t)

    _is_question = bool(_QUESTION_RE.match(t))

    # ── Abort a pending shutdown/restart/sleep (or just stop talking) ────────
    if _ABORT_RE.fullmatch(t):
        return ("abort", None)

    # ── Scheduled commands — first: the command inside can be anything ───────
    _sch = _schedule_request(t)
    if _sch:
        return _sch
    _r6 = _round6_intents(t)
    if _r6:
        return _r6
    _leave = _bus_leave_request(t)
    if _leave:
        return _leave
    _rem = _reminder_request(t)
    if _rem:
        return _rem
    _mor = _morse_request(t)
    if _mor:
        return _mor
    if _CLAUDE_CODE_RE.fullmatch(t):
        return ("claude_code",)
    if re.fullmatch(r"(?:open|show|show\s+me|go\s+to|bring\s+up)\s+(?:up\s+)?(?:a\s+|the\s+|my\s+|that\s+)?(?:folder|directory|file\s+location)", t):
        return ("open_folder", None)            # which one? ask, don't guess
    if re.fullmatch(r"(?:(?:open|show|show\s+me|go\s+to|bring\s+up|find|where(?:'s|\s+is))\s+)?(?:the\s+|my\s+)?(?:jarvis(?:'?s)?|your)\s+"
                    r"(?:(?:main|project|install(?:ation)?|source)\s+)?(?:folder|directory|repo|files|file\s+location|location)", t):
        return ("open_folder", "jarvis")
    if re.fullmatch(r"(?:(?:please|can\s+you|could\s+you)\s+)?(?:open|show|edit|bring\s+up|pull\s+up|get|find|launch|go\s+to)\s+(?:me\s+)?(?:up\s+)?"
                    r"(?:the\s+|my\s+|your\s+|jarvis(?:'s)?\s+)?(?:local\s+secrets?|secrets)(?:\s*(?:dot|\.)\s*(?:py|pie|python))?(?:\s+files?)?"
                    r"(?:\s+(?:in|with)\s+(?:notepad|an?\s+editor))?(?:\s+please)?", t):
        return ("open_secrets",)
    if re.fullmatch(rf"{_CLAUDE_VERB}(?:clod|claud|clawed)(?:\s+please)?", t):   # STT for "open claude"
        return ("open_site", "claude", "https://claude.ai")

    # ── Translate — first, since the phrase itself can contain command words ─
    _tr = (re.fullmatch(r"(?:how\s+(?:do|would|can)\s+(?:you|i)\s+say|how\s+to\s+say"
                        r"|what(?:'s|\s+is))\s+(.+?)\s+in\s+([a-z]+)", t)
           or re.fullmatch(r"translate\s+(.+?)\s+(?:to|into|in)\s+([a-z]+)", t))
    if _tr and _tr.group(2) in TRANSLATE_LANGS and _tr.group(2) != "english":
        return ("translate", _tr.group(1).strip(" '\""), _tr.group(2))

    # ── Command Center cards / quiet mode / "carry on" ───────────────────────
    _card = _card_request(t)
    if _card:
        return _card

    # ── Read selection aloud / pin window on top ─────────────────────────────
    if re.fullmatch(r"read\s+(?:me\s+)?(?:this|that|it|the\s+selected\s+text|the\s+selection|selection"
                    r"|what\s+i(?:'ve|\s+have)?\s+(?:selected|highlighted)|(?:the\s+)?highlighted\s+text)"
                    r"(?:\s+(?:out\s+loud|aloud|to\s+me|for\s+me))?", t):
        return ("read_selection",)
    if re.fullmatch(r"(?:keep|pin|put|make|set)\s+(?:this\s+|the\s+|my\s+)?(?:window\s+)?(?:it\s+)?(?:always\s+)?(?:on\s+top|stay\s+on\s+top)"
                    r"|(?:keep|pin|put|make|set)\s+(?:this|the|my|that)\s+(?:window|app)\s+(?:always\s+)?on\s+top"
                    r"|pin\s+(?:this|the|that)\s+(?:window|app)|always\s+on\s+top", t):
        return ("pin_window", True)
    if re.fullmatch(r"unpin\s+(?:this|the|that|it)(?:\s+(?:window|app))?|unpin(?:\s+window)?"
                    r"|(?:stop|don't)\s+keep(?:ing)?\s+(?:this|it|that|the\s+window)(?:\s+window)?\s+on\s+top"
                    r"|(?:turn\s+off|disable)\s+(?:always\s+)?on\s+top", t):
        return ("pin_window", False)

    _nm = _new_messages_request(t)
    if _nm:
        return _nm

    # ── WhatsApp — early: the message text can contain any command words ─────
    _wa = _whatsapp_request(t)
    if _wa:
        return _wa
    _dm = _discord_message_request(t)
    if _dm:
        return _dm

    # ── Briefing ─────────────────────────────────────────────────────────────
    if (re.fullmatch(r"(?:good\s+)?(?:morning|afternoon|evening)(?:\s+(?:sir|buddy|mate))?", t)
            or (_has_any(t, ("morning briefing", "daily briefing", "brief me",
                             "give me a briefing", "give me the rundown", "daily rundown",
                             "what did i miss", "catch me up", "start my day"))
                and "news" not in t)):
        return ("briefing", None)

    # ── Command Center (HUD) — only ever opened on request, never by wake word ─
    _HUD_NOUNS = r"(?:commands?|command\s+(?:center|centre|list)|hud|cheat\s*sheet|command\s+menu)"
    if re.fullmatch(rf"(?:close|hide|dismiss|exit)\s+(?:the\s+|my\s+)?{_HUD_NOUNS}", t):
        return ("hud", "close")
    if (re.fullmatch(rf"(?:open|show|show\s+me|pull\s+up|bring\s+up|display|list)\s+"
                     rf"(?:the\s+|my\s+|all\s+(?:the\s+)?|your\s+)?(?:voice\s+)?{_HUD_NOUNS}", t)
            or re.fullmatch(r"(?:help|help\s+me|what\s+(?:can|do)\s+i\s+say|what\s+can\s+you\s+do"
                            r"|what\s+are\s+(?:the|your)\s+commands|i\s+forgot\s+the\s+commands)", t)):
        return ("hud", "open")

    # ── Diagnostics / self-repair ────────────────────────────────────────────
    if (_has_any(t, ("repair jarvis", "repair yourself", "fix yourself", "self repair",
                     "self-repair", "fix jarvis", "auto repair", "repair mode",
                     "diagnostics and fix", "diagnostic and fix", "diagnose and fix",
                     "debug and fix", "fix any problems", "fix the problems"))):
        return ("diagnostics", True)
    if (_has_any(t, ("run diagnostics", "run diagnostic", "run a diagnostic",
                     "system diagnostics", "system diagnostic", "full diagnostics",
                     "full system debug", "system debug", "debug mode", "debug jarvis",
                     "debug yourself", "diagnose yourself", "self test", "self-test",
                     "run a self test", "system check", "run a system check",
                     "health check", "full system check", "run a health check"))
            or re.fullmatch(r"(?:run\s+)?(?:diagnostics?|diagnose|debug)", t)
            or re.fullmatch(r"(?:something(?:'s|\s+is)\s+(?:wrong|broken|off)"
                            r"|what's\s+wrong\s+with\s+you|are\s+you\s+(?:ok|okay|broken))", t)):
        return ("diagnostics", False)

    # ── Bus times ────────────────────────────────────────────────────────────
    _bus = _bus_request(t)
    if _bus:
        return _bus

    _new = _new_feature_intents(t)
    if _new:
        return _new

    _MODE_SYNONYMS = ["mode", "time", "session", "setup", "settings", "screen"]

    def _seq_matches(seq, text):
        if seq in text:
            return True
        parts = seq.rsplit(" ", 1)
        if len(parts) == 2:
            core, _ = parts
            # "gaming session", "exam time" — the synonym must follow the core word, so
            # "is it normal at this time of year" / "network" don't launch a mode
            if _has_any(text, [f"{core} {syn}" for syn in _MODE_SYNONYMS]):
                return True
        return False

    matched_sequences = [seq for seq in modes.all_modes() if _seq_matches(seq, t)]
    if len(matched_sequences) > 1:
        return ("multi_sequence", matched_sequences)
    elif len(matched_sequences) == 1:
        return ("sequence", matched_sequences[0])

    # ── Terminal in folder ───────────────────────────────────────────────────
    # "open terminal in jarvis", "git bash in downloads" — no parent path needed,
    # any FOLDER_MAP key works. Must run before the generic App open loop below,
    # since "terminal"/"git bash" would otherwise match there first.
    _TERMINAL_APPS = ("git bash", "terminal")
    _terminal_app = next((a for a in _TERMINAL_APPS if a in t), None)
    if _terminal_app and any(v in t for v in _OPEN_VERBS):
        _terminal_folder = next((f for f in FOLDER_MAP if f in t), None)
        if _terminal_folder:
            return ("open_terminal", _terminal_app, _terminal_folder)

    # ── App open ──────────────────────────────────────────────────────────────
    if not _is_question:
        for app_name in APP_NAMES:
            if _verb_then_app(t, _OPEN_VERBS, app_name):
                return ("open_app", app_name, APP_MAP.get(app_name))

    # ── Site-specific search ("search youtube for lofi", "find elden ring on steam")
    for _rx, _qg, _sg in _SITE_SEARCH_RES:
        _ssm = _rx.fullmatch(t)
        if _ssm:
            return ("web_search", _ssm.group(_qg).strip(), _ssm.group(_sg))

    # ── Sites ─────────────────────────────────────────────────────────────────
    for site_name, url in sorted(SITE_MAP.items(), key=lambda x: -len(x[0])):
        if site_name.lower() in t and any(v in t for v in _SITE_OPEN_VERBS):
            return ("open_site", site_name, url)

    for w in t.split():
        if "." in w and len(w) > 4 and any(
            w.endswith(tld) for tld in
            [".com", ".co.uk", ".org", ".net", ".io", ".tv", ".gg", ".ai", ".dev", ".uk", ".ca"]
        ):
            url = w if w.startswith("http") else "https://" + w
            return ("open_site", w, url)

    # ── Web search ────────────────────────────────────────────────────────────
    if "search for" in t or re.search(r'\bsearch\b', t) or "look up" in t or re.search(r'\bgoogle\b', t):
        query = t
        for w in ["search for", "look up", "google", "search"]:
            query = query.replace(w, "").strip()
        return ("web_search", query)

    # ── Now playing ───────────────────────────────────────────────────────────
    if (any(w in t for w in ["what's playing", "what is playing", "now playing",
                               "what song is playing", "current song",
                               "what's the song"])
            or re.fullmatch(r"what's on(?:\s+spotify)?", t)):
        return ("now_playing", None)

    # ── Game capture: screenshot / recording (Game Bar) ─────────────────────
    if (re.fullmatch(r"(?:take\s+an?\s+)?(?:game|in-?game)\s+screenshot|screenshot\s+(?:the|this|my)\s+game"
                     r"|(?:take\s+a\s+)?screenshot\s+(?:of\s+)?(?:the|this|my)\s+game|"
                     r"(?:capture|snap)\s+(?:the|this)\s+(?:game|moment)", t)):
        return ("game_capture", "screenshot")
    if re.fullmatch(r"(?:start|begin)\s+(?:a\s+)?(?:game\s+|screen\s+)?recording(?:\s+(?:the|this|my)\s+game)?"
                    r"|record\s+(?:the|this|my)\s+(?:game|gameplay|screen)", t):
        return ("game_capture", "record_start")
    if re.fullmatch(r"(?:stop|end|finish)\s+(?:the\s+)?(?:game\s+|screen\s+)?recording", t):
        return ("game_capture", "record_stop")

    # ── Typing / keys into the focused window ────────────────────────────────
    _ty = re.fullmatch(r"(?:type\s+out|write\s+out|type)\s+(.+)", t)
    if _ty and not re.fullmatch(r"(?:of|in|it|that|this)\b.*", _ty.group(1)):
        return ("type_text", _ty.group(1))
    _key = re.fullmatch(r"(?:press|hit|push)\s+(?:the\s+)?(enter|return|escape|space|tab|backspace|delete)"
                        r"(?:\s+key)?", t)
    if _key:
        return ("press_key", _key.group(1))

    # ── Latest download / startup toggle ─────────────────────────────────────
    if re.search(r"\b(?:open|show|run)\s+(?:me\s+)?(?:my|the)\s+(?:latest|last|newest|most recent|recent)\s+download\b"
                 r"|\bopen\s+(?:the\s+)?(?:last\s+)?(?:thing|file)\s+i\s+(?:just\s+)?downloaded\b", t):
        return ("latest_download", "open")
    if re.search(r"\bwhat\s+did\s+i\s+(?:just\s+)?download\b|\b(?:latest|last)\s+download\b", t):
        return ("latest_download", "say")
    if (_has_any(t, ("with windows", "on startup", "at startup", "when i log in", "when my pc starts",
                     "when the computer starts", "on boot", "at boot", "automatically on login"))
            and re.search(r"\b(?:jarvis|start(?:ing)?|launch(?:ing)?|run(?:ning)?|open(?:ing)?|load(?:ing)?)\b", t)):
        if _has_any(t, ("don't", "do not", "stop", "disable", "turn off", "remove", "never")):
            return ("autostart", "off")
        if t.startswith(("is ", "does ", "will ", "do ")):
            return ("autostart", "status")
        return ("autostart", "on")

    # ── Monitors off / goodnight ─────────────────────────────────────────────
    if re.search(r"\b(?:turn|switch|shut)\s+off\s+(?:my\s+|the\s+|both\s+|all\s+)*"
                 r"(?:monitors?|screens?|displays?)\b|\b(?:monitors?|screens?|displays?)\s+off\b", t):
        return ("monitors_off", None)
    if re.fullmatch(r"(?:good\s*night|night\s+night|nighty\s+night)(?:\s+jarvis)?"
                    r"|(?:i'?m|i\s+am)\s+(?:going|off|heading)\s+to\s+bed(?:\s+now)?"
                    r"|(?:i'?m|i\s+am)\s+(?:going|heading)\s+to\s+sleep(?:\s+now)?|bedtime", t):
        return ("goodnight", None)

    # ── Percent / tip / split ("what's 15% of 80", "tip on 64 for 3") ───────
    _pct = _percent_request(t)
    if _pct:
        return _pct

    # ── Focus sessions (pomodoro) — before timer cancel ──────────────────────
    if re.fullmatch(r"(?:stop|end|cancel|finish|quit)\s+(?:the\s+|my\s+)?(?:pomodoro|focus(?:\s+session|\s+mode|\s+timer)?)", t):
        return ("focus", "stop", None)
    _fm = re.fullmatch(r"(?:(?:start|begin)\s+(?:a\s+|my\s+)?(?:pomodoro|focus(?:\s+session|\s+mode|\s+timer)?)"
                       r"|let's\s+focus|pomodoro|time\s+to\s+focus|focus(?:\s+mode)?)"
                       r"(?:\s+for\s+(\d+)\s+minutes?)?", t) \
        or re.fullmatch(r"(?:focus|pomodoro)\s+(?:for\s+)?(\d+)\s+minutes?", t)
    if _fm:
        return ("focus", "start", int(_fm.group(1)) if _fm.group(1) else None)

    # ── Moon phase ───────────────────────────────────────────────────────────
    if re.search(r"\bmoon\s+phase\b|\bphase\s+of\s+the\s+moon\b|\bfull\s+moon\s+(?:tonight|today)\b"
                 r"|\bnext\s+(?:full|new)\s+moon\b|what\s+phase\s+is\s+the\s+moon|\bthe\s+moon\s+(?:tonight|look\s+like)", t):
        return ("moon",)

    # ── "When is christmas" / "what day is mother's day" ─────────────────────
    _wd = re.fullmatch(r"(?:what\s+(?:day|date)|when)(?:'s|\s+is|\s+does|\s+will)\s+(?:the\s+|this\s+year's\s+|next\s+)?"
                       rf"({_HOLIDAY_NAMES})(?:\s+(?:this|next)\s+year|\s+fall(?:\s+on)?|\s+be)?", t)
    if _wd:
        return ("holiday", "until", _wd.group(1))

    # ── Uptime ───────────────────────────────────────────────────────────────
    if re.search(r"how\s+long\s+(?:has|have)\s+(?:my|the|this)\s+(?:pc|computer|system|laptop|machine)\s+been\s+(?:on|running|up)"
                 r"|\b(?:system\s+|pc\s+|computer\s+)?uptime\b"
                 r"|when\s+did\s+(?:i|my\s+pc|the\s+pc|my\s+computer)\s+last\s+(?:restart|reboot|boot|turn\s+on)", t):
        return ("uptime",)

    # ── Is <app> running ─────────────────────────────────────────────────────
    _run = re.fullmatch(r"is\s+(?:the\s+)?(.+?)\s+(?:running|open)(?:\s+right\s+now|\s+still)?", t)
    if _run and (_run.group(1) in APP_MAP or _run.group(1) in APP_NAMES):
        return ("is_running", _run.group(1))

    # ── Last screenshot (before the screenshot-taking rule) ──────────────────
    if re.fullmatch(r"(?:open|show)(?:\s+me)?\s+(?:my\s+|the\s+)?(?:last|latest|most\s+recent|newest|recent)\s+screenshot", t):
        return ("open_screenshot", "file")
    if re.fullmatch(r"(?:open|show)(?:\s+me)?\s+(?:my\s+|the\s+)?screenshots(?:\s+folder)?", t):
        return ("open_screenshot", "folder")

    # ── Calendar ─────────────────────────────────────────────────────────────
    if (re.search(r"\b(?:my\s+)?(?:calendar|schedule|agenda|plans)\b", t)
            and re.search(r"\b(?:what(?:'s|\s+is)|what\s+do\s+i\s+have|read|check|show|tell\s+me|on\s+my|my)\b", t)
            and not _has_any(t, ("open", "add", "create", "schedule a", "settings"))):
        when = ("tomorrow" if "tomorrow" in t else
                "week" if _has_any(t, ("this week", "the week", "week")) else
                "next" if re.search(r"\bnext\b", t) else "today")
        return ("calendar", when)
    if re.fullmatch(r"what(?:'s|\s+is)\s+my\s+next\s+(?:event|meeting|class|appointment|thing)"
                    r"|when(?:'s|\s+is)\s+my\s+next\s+(?:event|meeting|class|appointment)"
                    r"|what\s+do\s+i\s+have\s+next", t):
        return ("calendar", "next")
    _anyday = re.fullmatch(r"(?:do\s+i\s+have\s+(?:anything|any\s+(?:plans|meetings|events|classes))|am\s+i\s+(?:free|busy)"
                           r"|what(?:'s|\s+is)\s+(?:on|happening|going\s+on)|what\s+do\s+i\s+have(?:\s+on)?"
                           r"|anything\s+on)(?:\s+on|\s+for)?\s+(today|tomorrow|this\s+week)", t)
    if _anyday:
        return ("calendar", {"this week": "week"}.get(_anyday.group(1), _anyday.group(1)))

    # ── Sports scores (before Steam/Spotify: "how did the kings do") ────────
    _spt = _sports_request(t)
    if _spt:
        return _spt

    # ── Timer controls ───────────────────────────────────────────────────────
    if re.fullmatch(r"(?:pause|hold|freeze)\s+(?:the\s+|my\s+)?timers?", t):
        return ("timer_ctl", "pause", None)
    if re.fullmatch(r"(?:resume|unpause|continue|restart)\s+(?:the\s+|my\s+)?timers?", t):
        return ("timer_ctl", "resume", None)
    _tadd = re.fullmatch(r"(?:add|put)\s+(.+?)\s+(?:to|on)\s+(?:the\s+|my\s+)?timer"
                         r"|(?:extend|add to)\s+(?:the\s+|my\s+)?timer\s+(?:by\s+)?(.+)", t)
    if _tadd:
        return ("timer_ctl", "add", _tadd.group(1) or _tadd.group(2))

    # ── Steam games ("launch monster hunter wilds", "play subnautica two") ──
    _sg = _steam_request(t)
    if _sg:
        return _sg

    # ── Per-app volume, Spotify toggles (before the general volume / play) ──
    _av = _app_volume_request(t)
    if _av:
        return _av
    _sc = _spotify_control(t)
    if _sc:
        return _sc

    # ── Spotify: play a specific song / artist / album / playlist ────────────
    _sp_req = _spotify_request(t)
    if _sp_req:
        return _sp_req

    # ── Media play / pause ────────────────────────────────────────────────────
    # "play" resumes, "pause" pauses, "play music" also starts something if
    # nothing's loaded; only "play pause" is a blind toggle.
    _question_ctx  = re.search(r'\b(?:how|what|when|where|why|who|can|could|should|would)\b', t)
    if "play pause" in t or "toggle music" in t:
        return ("media", "playpause")
    if (re.search(r"\b(?:pause|unplay)\b", t) and not re.search(r"\bunpause\b", t)) \
            or re.fullmatch(r"(?:stop|hold)\s+(?:the\s+)?music(?:\s+for\s+a\s+(?:sec|second|minute))?", t):
        return ("media", "pause")
    if re.search(r"\b(?:play|put\s+on|start|turn\s+on)\s+(?:some\s+|my\s+|the\s+)?(?:music|tunes|songs)\b", t) \
            or re.fullmatch(r"(?:play\s+)?(?:some\s+)?music(?:\s+please)?", t):
        return ("media", "play_music")
    # "i want to play rocket league" / "let's play some league" = the game, not the music
    _want_play = re.search(r"\b(?:want\s+to|wanna|let's|lets|gonna|going\s+to|time\s+to|i'll|ill)\s+(play\s+.+)", t)
    if _want_play:
        _g = parse_intent(re.sub(r"\s+(?:tonight|today|now|later|for\s+a\s+bit)$", "", _want_play.group(1)))
        if _g[0] in ("steam_game", "open_app"):
            return _g
    _resume_noun = re.search(r"\b(?:my|the|a|an|your|this|that)\s+(?:main\s+|latest\s+|new\s+|old\s+|final\s+)?"
                             r"(?:resume|résumé)s?\b", t)   # the CV, not "resume the music"
    _games = re.search(r"\bplay\w*\s+(?:some\s+|a\s+|the\s+|a\s+few\s+)?(?:video\s+)?(?:games?|chess|cards)\b", t)
    if not (_resume_noun or _games or _want_play) and (
            re.search(r"\b(?:resume|unpause|continue\s+playing|start\s+playing|play\s+it|play\s+that)\b", t)
            or (re.search(r'\bplay\b', t) and not _question_ctx)):
        return ("media", "play")

    if (any(w in t for w in ["next song", "next track", "skip",
                               "next one", "skip this", "skip song"])
            or re.fullmatch(r"next(?:\s+please)?", t)):
        return ("media", "next")
    if any(w in t for w in ["previous song", "previous track", "go back",
                              "last song", "last track", "back to the last"]):
        return ("media", "prev")
    if any(w in t for w in ["stop music", "stop playing"]):
        return ("media", "stop")

    # ── Volume ────────────────────────────────────────────────────────────────
    _vol_match = re.search(
        r"(?:set\s+)?volume\s+(?:to\s+|at\s+)?(\d{1,3})\s*(?:percent|%)?", t
    )
    if _vol_match:
        return ("volume", "set", int(_vol_match.group(1)))

    if (re.search(r'\b(volume up|louder|crank\s+(?:it\s+)?up|turn\s+(?:it|the\s+volume)\s+up|turn\s+up\s+(?:the\s+)?(?:volume|sound|audio)'
                  r'|make\s+(?:it\s+)?louder|raise\s+(?:the\s+)?volume'
                  r'|increase\s+(?:the\s+)?volume)\b', t)
            or "volume up" in t):
        return ("volume", "up", None)

    if (re.search(r'\b(volume down|quieter|softer|turn\s+(?:it|the\s+volume)\s+down|turn\s+down\s+(?:the\s+)?(?:volume|sound|audio)'
                  r'|make\s+(?:it\s+)?quieter|lower\s+(?:the\s+)?volume'
                  r'|decrease\s+(?:the\s+)?volume|make\s+(?:it\s+)?softer)\b', t)
            or "volume down" in t):
        return ("volume", "down", None)

    if re.search(r"\bunmute\b", t):
        return ("volume", "unmute", None)
    if re.search(r"\bmute\b", t):
        return ("volume", "mute", None)

    # ── F1 data (before time/date: "what day is the next race") ──────────────
    if _has_any(t, ("next race", "next f1 race", "next grand prix", "next gp",
                    "f1 schedule", "f1 calendar", "when is the grand prix",
                    "when's the grand prix", "when's the race", "when is the race")):
        return ("f1_next", None)
    if _has_any(t, ("f1 standings", "driver standings", "drivers standings",
                    "drivers championship", "driver's championship",
                    "constructor standings", "constructors standings",
                    "constructors championship", "championship standings",
                    "leading the championship", "leads the championship",
                    "championship leader", "f1 championship")):
        return ("f1_standings",
                "constructors" if _has_any(t, ("constructor", "constructors", "team", "teams"))
                else "drivers")
    if _has_any(t, ("who won the last race", "who won the race", "who won the grand prix",
                    "who won the gp", "last race results", "last race result",
                    "race results", "f1 results", "f1 result")):
        return ("f1_results", None)

    _wage = _wage_request(t)
    if _wage:
        return _wage

    # ── Markets: crypto, indexes, stocks, currency ───────────────────────────
    _coin = next((n for n in sorted(CRYPTO_IDS, key=len, reverse=True) if _has_any(t, (n,))), None)
    if _coin and (t == _coin or _has_any(t, ("price", "worth", "how much", "value",
                                             "trading", "doing", "cost", "at"))):
        return ("crypto", CRYPTO_IDS[_coin], _coin)

    _stockish = (_has_any(t, ("stock", "stocks", "shares", "share price", "ticker"))
                 and not _has_any(t, ("in stock", "out of stock", "stock up", "restock")))
    _index = next((n for n in sorted(MARKET_INDEXES, key=len, reverse=True)
                   if _has_any(t, (n,))), None)
    if _index and (_stockish or _has_any(t, ("doing", "today", "price", "how's", "how is",
                                             "check", "at", "up", "down"))):
        return ("stock", _index, MARKET_INDEXES[_index])
    if _stockish:
        _sq = " ".join(_STOCK_FILLER_RE.sub(" ", t).split())
        if _sq:
            return ("stock", _sq, None)

    _cur_t = re.sub(rf"\$\s?{_AMOUNT}", r"\1 dollars", t)
    _cur_t = re.sub(rf"€\s?{_AMOUNT}", r"\1 euros", _cur_t)
    _cur_t = re.sub(rf"£\s?{_AMOUNT}", r"\1 pounds", _cur_t)
    _cm = re.search(rf"{_AMOUNT}\s+([a-z][a-z. ]*?)\s+(?:to|into|in)\s+([a-z][a-z. ]*?)$", _cur_t)
    if _cm:
        _src, _dst = _resolve_currency(_cm.group(2)), _resolve_currency(_cm.group(3))
        if _src and _dst:
            return ("currency", float(_cm.group(1).replace(",", "")), _src, _dst)
    _xr = re.search(r"exchange\s+rate\s+(?:for\s+|of\s+|from\s+)?([a-z][a-z. ]*?)"
                    r"\s+(?:to|into|in|and|versus|vs)\s+([a-z][a-z. ]*?)$", t)
    if _xr:
        _src, _dst = _resolve_currency(_xr.group(1)), _resolve_currency(_xr.group(2))
        if _src and _dst:
            return ("currency", 1.0, _src, _dst)

    # ── Public holidays (before time — "how many days until christmas") ──────
    _days_until = re.search(r"\bhow\s+(?:many|long)\s+(?:days\s+)?(?:is\s+it\s+)?(?:until|till|til|before)\s+"
                            r"(?:the\s+)?([a-z][a-z' .-]+?)\??$", t)
    if (_days_until and _days_until.group(1) not in ("the weekend", "weekend", "friday", "tomorrow")
            and not re.match(r"(?:my|it|i|we|you|this|that)\b", _days_until.group(1))
            and not _has_any(_days_until.group(1), ("timer", "stopwatch", "reminder", "alarm"))):
        return ("holiday", "until", _days_until.group(1).strip())
    if _has_any(t, ("next holiday", "next public holiday", "next stat holiday", "next stat",
                    "next bank holiday", "next long weekend", "upcoming holidays",
                    "upcoming holiday", "when's the next holiday", "holidays coming up")):
        return ("holiday", "next", None)
    if re.search(r"\bis\s+(today|tomorrow)\s+a\s+(?:public\s+|stat\s+|statutory\s+|bank\s+)?holiday\b", t):
        return ("holiday", re.search(r"\b(today|tomorrow)\b", t).group(1), None)

    # ── Sunrise / sunset, air quality (before time & weather) ───────────────────────
    _sun = re.search(r"\b(sunrise|sunset|sun ?rise|sun ?set|sun come up|sun go down|"
                     r"sun goes down|sun comes up|golden hour|dusk|dawn)\b", t)
    if _sun and not _has_any(t, ("play", "song", "playlist", "wallpaper")):
        w = _sun.group(1).replace(" ", "")
        which = ("sunrise" if w in ("sunrise", "suncomeup", "suncomesup", "dawn") else "sunset")
        _sl = re.search(r"\b(?:in|for|at)\s+([a-z][a-z .'-]*?)(?:\s+(?:today|tomorrow|tonight))?$", t)
        _sloc = _sl.group(1).strip() if _sl else None
        if _sloc and _sloc.split()[0] in ("the", "a", "my", "this", "next"):
            _sloc = None
        return ("sun", which, _sloc, "tomorrow" in t)
    if (_has_any(t, ("air quality", "air pollution", "aqi", "smog", "how's the air",
                     "how is the air", "is the air", "smoke outside", "wildfire smoke"))):
        _al = re.search(r"\b(?:in|for|at)\s+([a-z][a-z .'-]*?)(?:\s+(?:today|right now|now))?$", t)
        _aloc = _al.group(1).strip() if _al else None
        if _aloc and _aloc.split()[0] in ("the", "a", "my", "this"):
            _aloc = None
        return ("air_quality", _aloc)

    # ── Time / Date ───────────────────────────────────────────────────────────
    _time_in_m = re.search(r"(?:what(?:'s|\s+is)\s+(?:the\s+)?time|what\s+time\s+is\s+it)\s+in\s+(.+)", t)
    if _time_in_m:
        return ("time_in", _time_in_m.group(1).strip())

    if any(w in t for w in ["what time", "what's the time", "do you know the time",
                              "tell me the time", "got the time", "current time",
                              "time is it"]):
        return ("time", None)
    if (any(w in t for w in ["what day", "what's the date", "today's date",
                              "what date is it", "current date"])
            and not re.search(r"\bwhat\s+(?:day|date)\s+(?:is|does|will|was)\s+(?!it\b|today\b|tomorrow\b)", t)):
        return ("date", 1 if re.search(r"\btomorrow\b", t) else -1 if re.search(r"\byesterday\b", t) else None)

    # ── System power ──────────────────────────────────────────────────────────
    if _SHUTDOWN_RE.fullmatch(t):
        return ("shutdown", None)
    if any(w in t for w in ["restart jarvis", "reboot jarvis", "reload jarvis",
                              "reset jarvis", "refresh jarvis"]):
        return ("restart_jarvis", None)
    _ra = re.fullmatch(r"(?:(?:please|can you|could you)\s+)?(?:restart|reboot|relaunch|reopen|reload)\s+"
                       r"(?:the\s+|my\s+)?(.+?)(?:\s+app)?(?:\s+please)?", t)
    if _ra and _ra.group(1) in APP_NAMES:
        return ("restart_app", _ra.group(1))
    if _RESTART_RE.fullmatch(t):
        return ("restart", None)
    if _SLEEP_RE.fullmatch(t):
        return ("sleep", None)
    if (any(w in t for w in ["lock screen", "lock the screen",
                              "lock computer", "lock the computer"])
            or re.fullmatch(r"lock\s+(?:the\s+|my\s+|this\s+)?(?:pc|computer|workstation|laptop|screen|desktop)(?:\s+now)?"
                            r"|lock\s+(?:it|up|everything)(?:\s+up)?", t)):
        return ("lock", None)

    # ── Screenshot ────────────────────────────────────────────────────────────
    if any(w in t for w in ["screenshot", "take a screenshot", "capture screen",
                              "screen capture", "take a screen", "grab the screen"]):
        _name_match       = re.search(r"(?:named?|called?)\s+([\w\-]+)", t)
        _custom_name      = _name_match.group(1) if _name_match else None
        _new_folder_match = re.search(r"new folder(?:\s+called?|\s+named?)?\s+([\w\-]+)", t)
        _in_folder_match  = re.search(
            r"(?:in|into|to|save (?:it )?(?:in|to))\s+(?:my\s+)?([\w\-]+)(?:\s+folder)?", t
        )
        if _new_folder_match:
            _folder_arg = ("new", _new_folder_match.group(1))
        elif _in_folder_match:
            _folder_arg = ("known", _in_folder_match.group(1))
        else:
            _folder_arg = None
        return ("screenshot", _custom_name, _folder_arg)

    # ── Weather ───────────────────────────────────────────────────────────────
    if any(w in t for w in ["weather", "forecast", "temperature outside",
                              "temperature today", "what's the temperature",
                              "is it raining", "will it rain", "is it going to rain",
                              "is it snowing", "will it snow", "is it going to snow",
                              "when will the rain stop", "when does the rain stop",
                              "when is the rain stopping", "when will it stop raining",
                              "how cold is it", "how hot is it",
                              "what's it like outside", "what's the weather",
                              "do i need an umbrella"]):
        if _has_any(t, ("open weather", "open the weather", "weather website",
                        "weather radar", "weather page", "weather map")):
            return ("weather_web", None)
        _when = ("tomorrow" if "tomorrow" in t else
                 "week" if _has_any(t, ("this week", "week", "weekend", "next few days"))
                 else "now")
        _wl = re.search(r"\b(?:in|for|at)\s+([a-z][a-z .'-]*?)"
                        r"(?:\s+(?:today|tomorrow|tonight|this week|this weekend|right now|now))?$", t)
        _loc = _wl.group(1).strip() if _wl else None
        if _loc and (_loc.split()[0] in ("the", "a", "my", "this", "next")
                     or _loc in ("today", "tomorrow", "tonight", "now", "right now")):
            _loc = None
        if _when == "now" and re.search(r"\b(?:rain(?:ing)?|snow(?:ing)?|umbrella|pour(?:ing)?)\b", t):
            _when = "rain"           # "will it rain in the next hour" → 15-minute nowcast
        return ("weather", _loc, _when)

    # ── App close ─────────────────────────────────────────────────────────────
    for app_name in APP_NAMES:
        if _verb_then_app(t, _CLOSE_VERBS, app_name):
            return ("close_app", app_name)

    # ── Folders ───────────────────────────────────────────────────────────────
    # "file location of jarvis", "path to jarvis", "directory of my downloads"
    _fl = re.search(r"\b(?:file\s+location|location|folder|directory|path|install(?:ation)?\s+folder)"
                    r"\s+(?:of|to|for)\s+(?:the\s+|my\s+)?([a-z]+)\b", t)
    if _fl and _fl.group(1) in FOLDER_MAP:
        return ("open_folder", _fl.group(1))
    for folder_name in FOLDER_MAP:
        if folder_name in t and any(w in t for w in ["open", "show", "go to",
                                                       "navigate to", "take me to",
                                                       "bring up"]):
            return ("open_folder", folder_name)

    # ── Home address ("what's my postal code", "copy my home address") ────────
    _home = _home_address_request(t)
    if _home:
        return _home

    # ── Personal facts ("remember my locker code is 4512") ──────────────────
    _rf = re.fullmatch(r"(?:remember|don't forget|keep in mind)\s+(?:that\s+)?my\s+(.+?)\s+(is|are)\s+(.+)", t)
    if _rf:
        return ("remember_fact", _rf.group(1), _rf.group(3))
    _ff = re.fullmatch(r"forget\s+(?:about\s+)?(?:my\s+(.+)|everything\s+about\s+me|what\s+you\s+know\s+about\s+me)", t)
    if _ff:
        return ("forget_fact", _ff.group(1) or "everything")
    if re.fullmatch(r"what\s+do\s+you\s+(?:know|remember)\s+about\s+me|what\s+have\s+you\s+remembered"
                    r"|what\s+do\s+you\s+remember", t):
        return ("list_facts",)
    _rc = re.fullmatch(r"do\s+you\s+(?:remember|know)\s+my\s+(.+)", t)
    if _rc:
        return ("recall_fact", _rc.group(1))

    # ── Notes ─────────────────────────────────────────────────────────────────
    if (t.startswith("note ") or t.startswith("take a note")
            or t.startswith("remember that") or "make a note" in t
            or t.startswith("jot down") or t.startswith("write down")):
        note_text = t
        for prefix in ["take a note that", "take a note", "remember that",
                        "make a note that", "make a note", "jot down that",
                        "jot down", "write down that", "write down", "note that", "note"]:
            if note_text.startswith(prefix):
                note_text = note_text[len(prefix):].strip()
                break
        return ("note", note_text)

    if any(w in t for w in ["read my notes", "what are my notes",
                              "show my notes", "read notes", "show me my notes"]):
        return ("read_notes", None)

    # ── Top processes (before system status, which matches bare "cpu") ───────
    _top = re.search(r"\b(?:what(?:'s|\s+is)|which\s+(?:app|program|process)(?:'s|\s+is)?)\s+"
                     r"(?:using|eating|hogging|taking(?:\s+up)?|draining|maxing(?:\s+out)?)\s+"
                     r"(?:all\s+)?(?:(?:of\s+)?(?:my|the)\s+)?(?:most\s+)?(cpu|processor|memory|ram)\b", t)
    if _top:
        return ("top_processes", "cpu" if _top.group(1) in ("cpu", "processor") else "memory")
    if _has_any(t, ("top processes", "biggest processes", "heaviest apps", "resource hogs",
                    "what's slowing down my pc", "what's slowing down my computer",
                    "why is my pc slow", "why is my computer slow", "what's slowing my pc")):
        return ("top_processes", "memory" if _has_any(t, ("memory", "ram")) else "cpu")

    # ── System status ─────────────────────────────────────────────────────────
    if any(w in t for w in ["system status", "how's the system",
                              "system info", "cpu", "memory usage", "ram usage",
                              "how's my pc", "how's my computer", "pc status"]):
        return ("system_status", None)

    # ── Math ──────────────────────────────────────────────────────────────────
    _math_t = t
    for _words, _op in _SPOKEN_OPS:
        _math_t = re.sub(rf"(?<=\d)\s+(?:{_words})\s+(?=\d)", f" {_op} ", _math_t)
    _math = re.search(
        r"(?:what(?:\'s|\s+is)\s+)?(\d[\d\s\+\-\*\/\.\(\)]+)(?:\s*=\s*\?)?$", _math_t
    )
    if _math and any(op in _math.group(1) for op in ["+", "-", "*", "/", "^"]):
        return ("calculate", _math.group(1).strip())

    # ── Clipboard ─────────────────────────────────────────────────────────────
    # ── Game clips ("clip that") — before clipboard rules ───────────────────
    if (re.fullmatch(r"(?:(?:yo|oh|bro|dude|wow|nice|let's go|that was (?:sick|insane|crazy|nuts))[, ]+)?"
                     r"(?:clip|clipped|save|record)\s+(?:that|it|this)(?:\s+(?:clip|moment|play))?"
                     r"(?:\s+(?:please|now|real quick))?", t)
            or _has_any(t, ("clip the last", "save the last 30 seconds", "save a clip",
                            "make a clip", "take a clip", "save that clip", "save the replay",
                            "save replay", "instant replay"))):
        return ("clip", None)
    if _has_any(t, ("open my clips", "show my clips", "open clips", "show me my clips",
                    "open the clips folder", "open captures", "where are my clips")):
        return ("open_clips", None)

    _clip_ai = re.search(r"\b(summari[sz]e|explain|simplify|break down)\s+(?:my|the|what's in my|what's on my|"
                         r"what i(?:'ve| have)?\s+(?:just\s+)?copied|this\s+copied\s+text)"
                         r"(?:\s+(?:clipboard|copied text))?\b", t)
    if _clip_ai and _has_any(t, ("clipboard", "copied")):
        return ("clipboard_ai", "summarize" if _clip_ai.group(1).startswith("summar") else "explain")

    if any(w in t for w in ["what's in my clipboard", "read clipboard",
                              "paste that", "clipboard content"]):
        return ("clipboard_read", None)

    # ── Clear notes ───────────────────────────────────────────────────────────
    if any(w in t for w in ["clear my notes", "delete my notes",
                              "wipe my notes", "clear notes"]):
        return ("clear_notes", None)

    # ── Timer app ─────────────────────────────────────────────────────────────
    if any(w in t for w in ["open timer", "open the timer",
                              "timer app", "show timer", "open stopwatch"]):
        return ("open_timer_app", None)

    # ── Timer set ─────────────────────────────────────────────────────────────
    # "give me 5 minutes" / "i need 10 minutes" are caught by the duration
    # check below — as bare triggers they hijacked "give me a joke".
    _TIMER_TRIGGERS = (
        "set a timer", "set timer", "timer for", "start a timer", "start timer",
        "put a timer", "put on a timer", "countdown", "count down",
        "time me for", "need a timer",
    )
    if any(w in t for w in _TIMER_TRIGGERS):
        return ("timer", t)

    # Flexible: numeric duration + any timer-ish context
    _timer_dur = re.search(r'\b\d+\s*(?:second|minute|hour|min|sec|hr)s?\b', t)
    if _timer_dur and any(w in t for w in [
        "timer", "count", "time me", "remind me in", "give me", "set",
        "start", "begin", "put on", "i need",
    ]):
        return ("timer", t)

    if any(w in t for w in ["cancel timer", "stop timer",
                              "cancel the timer", "kill the timer"]):
        return ("cancel_timer", None)

    # ── Tabs / windows ───────────────────────────────────────────────────────
    if any(w in t for w in ["close this tab", "close current tab",
                              "close the current tab", "close tab"]):
        return ("tab_close_current", None)

    if any(w in t for w in ["pop this tab", "pop the tab", "pop tab",
                              "move tab to new window", "detach this tab", "detach tab"]):
        return ("tab_pop", None)

    if any(w in t for w in ["close other tabs", "close all other tabs",
                              "close all tabs except", "close all tabs but",
                              "close every other tab"]):
        return ("tab_close_others", None)

    _tab_m = re.search(r"close (?:the )?(\w[\w\s]+?) tabs?\b", t)
    if _tab_m and _tab_m.group(1).strip() not in (
            "this", "the", "current", "active", "other", "all", "every"):
        return ("tab_close_named", _tab_m.group(1).strip())

    _mv = re.search(r"\b(?:move|throw|send|put|push)\s+(?:this|the|that|my)?\s*(?:window|app|this)?\s*"
                    r"(?:to|onto|on)\s+(?:the\s+)?(other|left|right|next|second|main|primary|hp|msi)\s+"
                    r"(?:monitor|screen|display)\b", t)
    if _mv:
        _side = _mv.group(1)
        return ("window_move", "left" if _side in ("left", "main", "primary", "msi") else "right")
    _snap = re.fullmatch(r"snap\s+(?:this|the)?\s*(?:window\s+)?(?:to\s+the\s+)?(left|right)", t)
    if _snap:
        return ("window", "snap_" + _snap.group(1))

    if any(w in t for w in ["minimize window", "minimise window",
                              "minimize this", "minimise this"]):
        return ("window", "minimize")
    if any(w in t for w in ["maximize window", "maximise window", "maximize this",
                              "maximise this", "fullscreen"]):
        return ("window", "maximize")
    if any(w in t for w in ["close window", "close this window"]):
        return ("window", "close")

    # ── Misc system ──────────────────────────────────────────────────────────
    if any(w in t for w in ["empty recycle bin", "empty the recycle bin", "clear recycle bin"]):
        return ("recycle_bin", None)

    if any(w in t for w in ["what's my public ip", "public ip",
                              "external ip", "what's my ip address"]):
        return ("ip_address", "public")
    if any(w in t for w in ["what's my ip", "my ip", "local ip", "ip address"]):
        return ("ip_address", "local")

    # ── Network speed / ping, storage ────────────────────────────────────────
    if _has_any(t, ("speed test", "speedtest", "internet speed", "how fast is my internet",
                    "how fast is the internet", "download speed", "upload speed",
                    "bandwidth test", "test my internet", "test my connection")):
        return ("speed_test", None)
    if (_has_any(t, ("my ping", "check ping", "check my ping", "ping test", "test my ping",
                     "what's the ping", "packet loss", "jitter", "my latency", "network latency"))
            or re.fullmatch(r"ping", t)):
        return ("ping_test", None)
    if (_has_any(t, ("how much storage", "disk space", "free space", "storage left", "space left",
                     "how much space", "drive space", "storage space", "hard drive space",
                     "how full is my", "running out of space"))
            and not _has_any(t, ("open", "settings"))):
        return ("storage", None)

    if any(w in t for w in ["check my internet", "am i connected", "internet connection",
                              "check connection", "check network", "is the internet working",
                              "do i have internet"]):
        return ("internet_check", None)

    if any(w in t for w in ["battery", "battery level", "battery status",
                              "how much battery", "battery life"]):
        return ("battery", None)

    _br = re.search(r"brightness\s+(?:to\s+|at\s+)?(\d{1,3})\s*(?:percent|%)?", t)
    if _br:
        return ("brightness", "set", int(_br.group(1)))
    if ("brightness up" in t or "increase brightness" in t or "raise brightness" in t
            or _has_any(t, ("brighten the screen", "brighter screen", "screen brighter"))):
        return ("brightness", "up")
    if _has_any(t, ("dim the screen", "dim screen", "dimmer", "screen darker")):
        return ("brightness", "down")
    if "brightness down" in t or "decrease brightness" in t or "lower brightness" in t:
        return ("brightness", "down")
    _brd = re.search(r"\b(?:turn|bring|put)\s+(up|down)\s+(?:the\s+|my\s+)?(?:screen\s+)?brightness\b"
                     r"|\b(?:turn|bring|put)\s+(?:the\s+|my\s+)?(?:screen\s+)?brightness\s+(up|down)\b"
                     r"|\b(raise|increase|lower|decrease|reduce)\s+(?:the\s+|my\s+)?(?:screen\s+)?brightness\b", t)
    if _brd:
        w = next(g for g in _brd.groups() if g)
        return ("brightness", "up" if w in ("up", "raise", "increase") else "down")

    # ── Night light (blue-light filter, all monitors) — before theme so
    # "night mode" can't drift into dark mode handling.
    _night = _has_any(t, ("night light", "nightlight", "night mode", "night time mode",
                          "nighttime mode", "night shift", "blue light filter",
                          "blue light"))
    if _night and not _has_any(t, ("settings",)):
        if _has_any(t, ("off", "disable", "deactivate", "stop")):
            return ("night_light", "off")
        if _has_any(t, ("toggle",)):
            return ("night_light", "toggle")
        return ("night_light", "on")

    if any(w in t for w in ["dark mode", "enable dark mode", "turn on dark mode"]):
        return ("theme", "dark")
    # Bare "light mode" is too close to "night mode" over STT — require an explicit form.
    if _has_any(t, ("light theme", "switch to light mode", "switch to light")):
        return ("theme", "light")
    if any(w in t for w in ["toggle dark mode", "toggle theme", "switch theme", "toggle mode"]):
        return ("theme", "toggle")

    # ── Party mode — no follow-up listening window (e.g. during a Discord call) ─
    if any(w in t for w in ["party mode on", "enable party mode", "turn on party mode",
                              "discord mode on", "enable discord mode"]):
        return ("party_mode", True)
    if any(w in t for w in ["party mode off", "disable party mode", "turn off party mode",
                              "discord mode off", "disable discord mode"]):
        return ("party_mode", False)

    # ── Settings ─────────────────────────────────────────────────────────────
    _settings_map = {
        "sound settings":     "ms-settings:sound",
        "night light settings": "ms-settings:nightlight",
        "display settings":   "ms-settings:display",
        "bluetooth settings": "ms-settings:bluetooth",
        "wifi settings":      "ms-settings:network-wifi",
        "network settings":   "ms-settings:network",
        "update settings":    "ms-settings:windowsupdate",
        "privacy settings":   "ms-settings:privacy",
        "power settings":     "ms-settings:powersleep",
        "storage settings":   "ms-settings:storagesense",
        "app settings":       "ms-settings:appsfeatures",
    }
    for label, uri in _settings_map.items():
        if label in t:
            return ("open_settings", label, uri)
    if any(w in t for w in ["open settings", "windows settings", "system settings"]):
        return ("open_settings", "settings", "ms-settings:")

    # ── Random ───────────────────────────────────────────────────────────────
    if any(w in t for w in ["flip a coin", "toss a coin", "heads or tails"]):
        return ("random", "coin")
    if any(w in t for w in ["roll a die", "roll a dice", "roll the dice", "roll dice"]):
        return ("random", "dice")
    _rand_match = re.search(r"random number(?:\s+between\s+(\d+)\s+and\s+(\d+))?", t)
    if _rand_match:
        lo = int(_rand_match.group(1)) if _rand_match.group(1) else 1
        hi = int(_rand_match.group(2)) if _rand_match.group(2) else 100
        return ("random", "number", lo, hi)

    # ── News ─────────────────────────────────────────────────────────────────
    if any(w in t for w in ["f1 news", "formula 1 news", "formula one news",
                              "f1 update", "formula 1 update", "f1 headlines",
                              "what's happening in f1", "what's going on in f1",
                              "formula 1", "latest f1", "f1 latest"]):
        return ("f1_news", None)

    if (any(w in t for w in ["world news", "current events", "latest news", "news update",
                              "what's going on in the world", "what is going on in the world",
                              "what's happening in the world", "catch me up on the news",
                              "what's in the news"])
            or re.fullmatch(r"(?:what(?:'s|s|\s+is)\s+)?(?:the\s+)?(?:news|headlines)(?:\s+today)?"
                            r"|(?:read|tell|give)(?:\s+me)?\s+the\s+(?:news|headlines)|any\s+(?:news|headlines)(?:\s+today)?", t)):
        # before the fuzzy fallback, which heard "what's the news" as "what's the ost"
        return ("world_news", None)

    # ── Audio switch ─────────────────────────────────────────────────────────
    _sw_specific = re.search(
        r"switch(?:ing)?\s+(?:audio\s+)?(?:to|output\s+to)\s+(?:my\s+)?([\w\s]+)", t
    )
    if _sw_specific:
        return ("audio_switch", _sw_specific.group(1).strip())
    if any(w in t for w in ["switch audio", "switch output", "switch sound", "cycle audio",
                              "switch my audio", "change audio output", "change sound output"]):
        return ("audio_switch", None)

    # ── Music ID ─────────────────────────────────────────────────────────────
    if (any(w in t for w in ["what song is this", "what's this song", "identify this song",
                               "identify the song", "shazam this", "shazam",
                               "what music is this", "what's this music",
                               "recognize this song", "song recognition",
                               "what is this song", "find this song"])
            or re.search(r"what(?:'?s|\s+is)\s+(?:this|the)\s+(?:song|music|track)", t)
            or re.search(r"(?:what|which)\s+(?:song|music|track)\s+is\s+(?:this|that|playing)", t)
            or re.fullmatch(r"who\s+(?:sings|sang|is\s+singing|made|performs)\s+this(?:\s+song|\s+track)?"
                            r"|(?:what|which)\s+(?:artist|band|singer)\s+is\s+this", t)):
        return ("identify_music", None)

    if (any(w in t for w in ["what anime song is this", "find the anime music",
                               "what's the ost", "what is the ost", "identify the ost",
                               "anime ost", "anime music lookup", "what's the background music",
                               "find the background song", "what's playing in the background",
                               "isolate the background", "remove the voices",
                               "what's the soundtrack", "identify the soundtrack"])
            or re.search(r"what(?:'?s|\s+is)\s+(?:this|the)\s+(?:soundtrack|ost|background\s+music|anime\s+(?:song|music|ost))", t)
            or re.search(r"(?:what|which)\s+(?:soundtrack|ost)\s+is\s+(?:this|that|playing)", t)):
        return ("anime_ost", None)

    # ── Spotify ───────────────────────────────────────────────────────────────
    if any(w in t for w in ["set up spotify", "setup spotify", "authorize spotify",
                              "connect spotify", "spotify setup", "spotify auth",
                              "authenticate spotify"]):
        return ("spotify_auth", None)

    _playlist_m = re.search(
        r"(?:add|save|put)\s+(?:this\s+)?(?:song\s+)?(?:to|into|in)\s+(?:my\s+)?(.+?)(?:\s+playlist)?$",
        t,
    )
    if _playlist_m:
        return ("add_to_playlist", _playlist_m.group(1).strip())

    # ── Timers (list/stopwatch) ───────────────────────────────────────────────
    if any(w in t for w in ["list timers", "active timers", "what timers", "how many timers",
                              "check timers", "show timers", "my timers",
                              "on my timer", "until my timer", "time left on", "time is left", "time's left",
                              "left on the timer", "until the timer", "until the alarm",
                              "until my alarm"]):
        return ("list_timers", None)

    if any(w in t for w in ["start stopwatch", "start the stopwatch",
                              "begin stopwatch", "stopwatch start"]):
        return ("stopwatch", "start")
    if any(w in t for w in ["stop stopwatch", "pause stopwatch",
                              "end stopwatch", "stopwatch stop"]):
        return ("stopwatch", "stop")
    if any(w in t for w in ["reset stopwatch", "clear stopwatch", "stopwatch reset"]):
        return ("stopwatch", "reset")
    if (re.fullmatch(r"(?:new\s+|another\s+)?lap", t)
            or _has_any(t, ("stopwatch lap", "lap stopwatch", "record a lap", "mark a lap",
                            "record lap", "mark lap", "lap time", "split time"))):
        return ("stopwatch", "lap")
    if any(w in t for w in ["elapsed time", "stopwatch time", "check stopwatch",
                              "how long has it been", "how long have i been"]):
        return ("stopwatch", "check")

    # ── Misc ─────────────────────────────────────────────────────────────────
    if any(w in t for w in ["tell me a joke", "tell a joke", "make me laugh",
                              "say something funny", "give me a joke"]):
        return ("joke", None)

    if any(w in t for w in ["say that again", "repeat that", "repeat last",
                              "what did you say", "can you repeat that"]):
        return ("repeat_last", None)

    _conv_m = re.search(r"convert\s+([\d\.]+)\s+([\w]+)\s+(?:to|into|in)\s+([\w]+)", t)
    if _conv_m:
        return ("unit_convert",
                float(_conv_m.group(1)), _conv_m.group(2).lower(), _conv_m.group(3).lower())

    _def_word = None
    if t.startswith("define "):
        _def_word = t[7:].split()[0].rstrip("?")
    else:
        _dm = re.search(r"what does (\w+) mean", t)
        if _dm:
            _def_word = _dm.group(1)
        else:
            _dm2 = re.search(r"(?:meaning|definition) of (\w+)", t)
            if _dm2:
                _def_word = _dm2.group(1)
    if _def_word:
        return ("define", _def_word)

    _wiki_m = re.search(r"^(?:who\s+(?:is|was|are|were)|tell me about)\s+(.+)", t)
    if _wiki_m and not re.fullmatch(r"(?:you|u|i|me|we|they|he|she|it|this|that|yourself|myself)(?:\s+.*)?",
                                    _wiki_m.group(1)):
        return ("wikipedia", _wiki_m.group(1).strip().rstrip("?"))

    _disc_m = re.search(
        r"(?:discord\s+)?(?:join|connect\s+to|go\s+to|enter|hop\s+(?:in|into|on))\s+"
        r"(?:me\s+(?:on|in|to)\s+)?(?:the\s+|my\s+)?([\w][\w ]+?)"
        r"(?:\s+(?:channel|vc|voice\s+channel))?(?:\s+(?:on|in)\s+discord)?$",
        t,
    )
    if _disc_m and ("discord" in t or "channel" in t or " vc" in t
                    or re.search(r"\b(?:chat|call)$", t)
                    or any(ch in t for ch in DISCORD_VOICE_CHANNELS)):
        return ("discord_join", _disc_m.group(1).strip())

    # ── Fuzzy command recovery ────────────────────────────────────────────────
    # Catches command-like phrases that didn't match exact patterns above.
    # Skipped when the utterance is clearly an information-seeking question.

    if not _is_question:
        # Strong open verb + known app name anywhere → open the app
        if _has_any(t, _STRONG_OPEN_VERBS):
            for app_name in APP_NAMES:
                if _has_any(t, (app_name,)):
                    return ("open_app", app_name, APP_MAP.get(app_name))

        # Strong close verb + known app name anywhere → close the app
        if _has_any(t, _STRONG_CLOSE_VERBS):
            for app_name in APP_NAMES:
                if _has_any(t, (app_name,)):
                    return ("close_app", app_name)

        # Volume adjectives without volume keyword
        if re.search(r'\b(louder|quieter|softer)\b', t):
            if re.search(r'\b(louder)\b', t):
                return ("volume", "up", None)
            return ("volume", "down", None)

        # Numeric duration present + weak action word → timer
        _dur = re.search(r'\b\d+\s*(?:second|minute|hour|min|sec|hr)s?\b', t)
        if _dur and re.search(r'\b(give|need|want|set|start|put|count)\b', t):
            return ("timer", t)

        # Weather-domain words with contextual action intent
        if re.search(r'\b(rain|sunny|cloudy|cold outside|hot outside|outside temperature)\b', t):
            return ("weather", None, "now")

        # Media: someone asking JARVIS to do something with the music
        if re.search(r'\b(music|song|track|playlist)\b', t) and re.search(
                r'\b(play|start|resume|put on|turn on)\b', t):
            return ("media", "play_music")

    # ── Reworded commands ("i need my web browser", "is it gonna be cold") ────
    _rw = _reworded(t)
    if _rw:
        return _rw

    # ── Fuzzy phrase recovery ────────────────────────────────────────────────
    # Last resort before treating this as an open-ended AI question: STT can
    # drop or garble a word ("new update" for "news update", "word news" for
    # "world news"). Check the transcript against known command phrases and,
    # on a close-enough match, re-parse the clean phrase instead.
    if not _is_question and len(t) >= 4 and not _SMALL_TALK.fullmatch(t):
        # Greetings are skipped above: "what's up" is 0.76 from "what's my ip".
        _close = difflib.get_close_matches(t, _FUZZY_CANONICAL_COMMANDS, n=1, cutoff=0.75)
        if _close:
            _near = parse_intent(_close[0])
            if _near[0] not in _FUZZY_BLOCKED:
                return _near

    return ("ai", t)
