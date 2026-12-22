"""All configuration constants, app detection, and Windows API constants."""
import os
import re
import glob
import ctypes
import subprocess
import threading

from logging_config import log, _NO_WINDOW
from paths import data

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ── Secrets ──────────────────────────────────────────────────────────────────
# Client IDs/secrets live in local_secrets.py (gitignored) or env vars — never
# hardcode them here, this file is committed.
try:
    import local_secrets as _local_secrets
except ImportError:
    _local_secrets = None


def _secret(name: str, optional: bool = False) -> str:
    value = os.getenv(name) or getattr(_local_secrets, name, "")
    if not value and not optional:
        log.warning(f"  ✗ {name} not set — add it to local_secrets.py")
    return value

# ── AI backend ───────────────────────────────────────────────────────────────
# 127.0.0.1, not localhost: resolving "localhost" via requests/urllib3 on this
# machine costs ~2s per call (IPv6-then-IPv4 fallback) — literal IP skips that.
OLLAMA_HOST     = "http://127.0.0.1:11434"
OLLAMA_URL      = f"{OLLAMA_HOST}/api/generate"
OLLAMA_CHAT_URL = f"{OLLAMA_HOST}/api/chat"
OLLAMA_MODEL    = "llama3.1:8b"   # beat llama3 at command routing in benchmarks; ~5.3 GB VRAM
OLLAMA_ROUTE_TEMPERATURE = 0.3    # fallback questions (command routing): lower = more consistent picks
# Missed-phrase log (%LOCALAPPDATA%\JARVIS\ai_misses.jsonl): every phrase the parser didn't
# know, with what the AI made of it — material for new parser rules, or for fine-tuning later.
# What you said only, never the AI's reply. Stays on this PC; False turns it off.
AI_MISS_LOG     = True
AI_MISS_LOG_MAX = 3000            # newest lines kept
OLLAMA_WARM_AT_START = False  # True: load the model at startup (first answer faster, ~5 GB held for 10 min)
OLLAMA_KEEP_ALIVE = "10m"    # unload after 10 min idle (frees ~4.5 GB RAM); cold load is ~6 s

# ── Wake word / TTS ───────────────────────────────────────────────────────────
WAKE_WORD     = "jarvis"
# How Google speech sometimes hears "Jarvis" — also accepted as the wake word.
WAKE_ALIASES  = ("jarvis", "jarvis's", "jervis", "javis", "jarvas", "jarves", "jarvus",
                 "jarvise", "jarbis", "garvis", "charvis", "jarviss")
TTS_RATE      = 160
TTS_VOLUME    = 0.8       # JARVIS's voice, 0.0-1.0 (edge-tts and pyttsx3)
TTS_VOICE     = "en-GB-RyanNeural"
TTS_BACKUP_VOICE = "en-GB-ThomasNeural"   # if the main voice returns no audio
TTS_EDGE_RATE = "+8%"     # a touch quick; past ~+15% neural voices start to warble

# Speech recognition runs on this PC (stt.py, faster-whisper). "small.en" ≈ 0.9 s a
# phrase and the most accurate; "base.en" ≈ 0.3 s but slips more on names/songs.
STT_MODEL   = "small.en"
# Silence (s) that ends a phrase. 0.8 cut people off mid-sentence; 1.2 felt slow.
PHRASE_PAUSE = 1.0
STT_THREADS = 8
# Optional: while idle, check each sound for the wake word with a much cheaper model first
# (~10× less CPU than small.en). Off (None): tiny.en mishears "Jarvis" often enough that
# real commands were dropped or slowed. Set "tiny.en" / "base.en" to turn it on.
WAKE_MODEL   = None
WAKE_THREADS = 4

# ── Conversational mode ───────────────────────────────────────────────────────
CONVO_TIMEOUT     = 10       # after a command, follow-ups need no wake word for this long
STARTUP_WINDOW    = 10       # after "Online.", the first clear command needs no wake word
# First start after you log on (PC turned on): a fuller greeting and a longer window.
# "After logon" = JARVIS started within BOOT_START_MINUTES of Explorer — not the boot
# time, which Fast Startup leaves unchanged.
BOOT_WINDOW       = 20
BOOT_START_MINUTES = 5
CONVO_HISTORY_MAX = 10
ECHO_GUARD        = 1.5
# Talking over JARVIS (voice_listener). A recognised command cuts in even without
# "Jarvis" when it isn't an echo of what JARVIS just said; off in Discord calls.
BARGE_IN_NO_WAKE  = True
# Dip: JARVIS's voice drops to BARGE_DIP_LEVEL × volume the moment the mic hears
# you over it. Trigger = mic energy above BARGE_DIP_RATIO × its own echo level for
# ~0.2 s. Raise the ratio if JARVIS dips on its own voice (loud speakers).
BARGE_DIP         = True
BARGE_DIP_LEVEL   = 0.3
BARGE_DIP_RATIO   = 2.5

# ── Phrase sets ───────────────────────────────────────────────────────────────
_INTERRUPT_PHRASES = frozenset({
    "no", "stop", "wait", "hold on", "cancel that", "that's wrong",
    "wrong", "never mind that", "not that", "incorrect", "no no",
    "that's not right", "not what i said", "you heard wrong",
    "that's not what i said", "stop that", "no wait", "abort",
    "wrong command", "that was wrong",
})
_ABORT_SHUTDOWN_PHRASES = frozenset({
    "abort", "cancel", "stop", "no", "abort shutdown", "cancel shutdown",
})
_DISMISS_PHRASES = frozenset({
    "that's all", "that's it", "thank you", "thanks",
    "thank you jarvis", "thanks jarvis", "goodbye", "bye",
    "stand down", "that will be all", "never mind",
    "no thank you", "you can stop", "stop talking",
})

# ── Folders ───────────────────────────────────────────────────────────────────
FOLDER_MAP = {
    "downloads":  os.path.expanduser("~/Downloads"),
    "download":   os.path.expanduser("~/Downloads"),
    "desktop":    os.path.expanduser("~/Desktop"),
    "documents":  os.path.expanduser("~/Documents"),
    "pictures":   os.path.expanduser("~/Pictures"),
    "music":      os.path.expanduser("~/Music"),
    "videos":     os.path.expanduser("~/Videos"),
    "appdata":    os.path.expandvars("%APPDATA%"),
    "jarvis":     BASE_DIR,
}
NOTES_FILE = os.path.join(BASE_DIR, "jarvis_notes.txt")

# ── Spotify ───────────────────────────────────────────────────────────────────
SPOTIFY_CLIENT_ID     = _secret("SPOTIFY_CLIENT_ID")
SPOTIFY_CLIENT_SECRET = _secret("SPOTIFY_CLIENT_SECRET")
SPOTIFY_REDIRECT_URI  = "http://127.0.0.1:8888/callback"
SPOTIFY_PLAYLISTS     = {
    "hype": "17P7AMrDqqjbu2UnWcwO1k",
    "racing": "4DJE1vPBKygJsUFaFthViX",
    "japan": "40NTnlrxLi56cs4NkAAyZl",
    "anime": "40NTnlrxLi56cs4NkAAyZl",
    "ost":   "40NTnlrxLi56cs4NkAAyZl",
    "japanese": "40NTnlrxLi56cs4NkAAyZl",
}  # several names may point at one playlist; the first is used when JARVIS lists them
SPOTIFY_TOKEN_CACHE   = data(".spotify_token_cache")

# ── Discord ───────────────────────────────────────────────────────────────────
DISCORD_CLIENT_ID      = _secret("DISCORD_CLIENT_ID")
DISCORD_CLIENT_SECRET  = _secret("DISCORD_CLIENT_SECRET")
DISCORD_REDIRECT_URI   = "http://localhost:8888/callback"
DISCORD_GUILD_ID       = "763225156167663646"
# Voice-channel shortcuts. Any channel in any of your servers already works by name
# ("join lounge", "join gaming in hell"); add a nickname here -> a channel ID or name.
DISCORD_VOICE_CHANNELS = {"gaming": "763225156167663652"}
DISCORD_TOKEN_CACHE    = data(".discord_token_cache")

# ── Optional API keys (free tiers) ───────────────────────────────────────────
# Each feature works without its key. Wolfram answers factual questions
# ("how far is the moon", "population of japan") before falling back to Ollama.
WOLFRAM_APP_ID = _secret("WOLFRAM_APP_ID", optional=True)
# Private iCal link(s) — Google: Settings → your calendar → "Secret address in iCal format".
# Several calendars: separate with spaces.
CALENDAR_ICS_URLS = (_secret("CALENDAR_ICS_URL", optional=True) or "").split()
# Brightspace (Carleton, Algonquin…): Calendar → Subscribe → copy the iCal link.
# Everything in that feed is treated as a deadline ("what's due this week").
BRIGHTSPACE_ICS_URLS = (_secret("BRIGHTSPACE_ICS_URL", optional=True) or "").split()

# Bus times ("when's the bus coming"). Transit app API key (free, personal use) gives
# live departures at your stop; a Google Maps key gives "next bus to <place>". With
# neither, JARVIS opens Google Maps transit directions in the browser.
TRANSIT_API_KEY     = _secret("TRANSIT_API_KEY", optional=True)
GOOGLE_MAPS_API_KEY = _secret("GOOGLE_MAPS_API_KEY", optional=True)
HOME_ADDRESS        = _secret("HOME_ADDRESS", optional=True)     # "what's my home address" (street, city)
HOME_POSTAL_CODE    = _secret("HOME_POSTAL_CODE", optional=True) # "what's my postal code", e.g. "K1A 0B1"
BUS_HOME            = _secret("BUS_HOME", optional=True)         # "45.38,-75.70" or an address
BUS_DESTINATION     = _secret("BUS_DESTINATION", optional=True)  # default "to" for Google, e.g. "Carleton University"
BUS_ROUTES          = (_secret("BUS_ROUTES", optional=True) or "").split()  # only these routes, e.g. "88 57"
BUS_USUAL           = _secret("BUS_USUAL", optional=True)        # direction you normally take, e.g. "Downtown": used when you don't say one
BUS_SCREEN_SECONDS  = 60            # "show me the bus times": how long the board stays up ("keep it up" pins it)
BUS_STOP_RADIUS     = 700                                         # metres around BUS_HOME to look for stops
BUS_WALK_MINUTES    = 5                                           # door → stop when the stop's distance is unknown
BUS_DOOR_MINUTES    = 2             # shoes on + out the door, added to the walk worked out from each stop's distance
BUS_CHANGE_MINUTES  = 2             # a bus reminder speaks up when its bus moves by this much, earlier or later
BUS_WALK_SPEED      = 75            # metres a minute (an easy walk); street detours are allowed for


# WhatsApp contacts for "message mom on whatsapp saying ...": {"mom": "+16135551234"}
WHATSAPP_CONTACTS = {k.lower(): v for k, v in
                     (getattr(_local_secrets, "WHATSAPP_CONTACTS", None) or {}).items()}

# ── Live-info APIs (all free, no key) ─────────────────────────────────────────
# Weather: Open-Meteo · Currency: Frankfurter (ECB rates) · Crypto: CoinGecko
# Stocks: Yahoo Finance (unofficial) · F1: Jolpica (Ergast successor)
# Translate: MyMemory · Location: ipinfo.io
HOME_CITY     = ""      # "" = detect from IP each session. Set e.g. "London" if a VPN skews it.
HOME_REGION   = ""      # holidays: "" = from IP. ISO code like "CA-ON" or "US-NY" if a VPN skews it.
HOME_COUNTRY  = "CA"    # store prices, Epic's free games and cinema listings are for this country
HOME_CURRENCY = "CAD"   # what bare "dollars" means, and the currency prices are quoted in
TEMP_UNIT     = "celsius"  # or "fahrenheit"
INFO_UA       = {"User-Agent": "Mozilla/5.0 (JARVIS voice assistant)"}

# Spoken currency names → ISO codes (Frankfurter supports the ECB set only).
CURRENCY_NAMES = {
    "dollar": HOME_CURRENCY, "dollars": HOME_CURRENCY, "bucks": HOME_CURRENCY,
    "canadian dollars": "CAD", "canadian dollar": "CAD", "canadian": "CAD",
    "loonies": "CAD", "cad": "CAD",
    "us dollars": "USD", "us dollar": "USD", "american dollars": "USD",
    "american dollar": "USD", "american": "USD", "usd": "USD", "u.s. dollars": "USD",
    "euro": "EUR", "euros": "EUR", "eur": "EUR",
    "pound": "GBP", "pounds": "GBP", "british pounds": "GBP", "british pound": "GBP",
    "sterling": "GBP", "quid": "GBP", "gbp": "GBP",
    "yen": "JPY", "japanese yen": "JPY", "jpy": "JPY",
    "yuan": "CNY", "renminbi": "CNY", "chinese yuan": "CNY", "cny": "CNY",
    "rupee": "INR", "rupees": "INR", "indian rupees": "INR", "inr": "INR",
    "australian dollars": "AUD", "australian dollar": "AUD", "aud": "AUD",
    "swiss francs": "CHF", "swiss franc": "CHF", "francs": "CHF", "chf": "CHF",
    "pesos": "MXN", "peso": "MXN", "mexican pesos": "MXN", "mxn": "MXN",
    "won": "KRW", "korean won": "KRW", "krw": "KRW",
    "real": "BRL", "reais": "BRL", "brazilian real": "BRL", "brl": "BRL",
    "kronor": "SEK", "swedish krona": "SEK", "sek": "SEK",
    "lira": "TRY", "turkish lira": "TRY",
    "zloty": "PLN", "pln": "PLN",
    "rand": "ZAR", "zar": "ZAR",
    "new zealand dollars": "NZD", "nzd": "NZD",
    "hong kong dollars": "HKD", "hkd": "HKD",
    "singapore dollars": "SGD", "sgd": "SGD",
}

# Spoken crypto names → CoinGecko ids.
CRYPTO_IDS = {
    "bitcoin": "bitcoin", "btc": "bitcoin",
    "ethereum": "ethereum", "ether": "ethereum", "eth": "ethereum",
    "solana": "solana", "sol": "solana",
    "dogecoin": "dogecoin", "doge": "dogecoin",
    "litecoin": "litecoin", "ripple": "ripple", "xrp": "ripple",
    "cardano": "cardano", "monero": "monero", "tether": "tether",
    "bnb": "binancecoin", "binance coin": "binancecoin",
}

# Spoken market names → Yahoo index symbols.
MARKET_INDEXES = {
    "stock market": "^GSPC", "the market": "^GSPC", "s&p": "^GSPC", "s&p 500": "^GSPC",
    "s and p": "^GSPC", "s and p 500": "^GSPC",
    "dow": "^DJI", "dow jones": "^DJI", "nasdaq": "^IXIC", "tsx": "^GSPTSE",
}

# Spoken language → MyMemory language code.
TRANSLATE_LANGS = {
    "spanish": "es", "french": "fr", "german": "de", "italian": "it",
    "portuguese": "pt", "japanese": "ja", "chinese": "zh-CN", "mandarin": "zh-CN",
    "korean": "ko", "arabic": "ar", "russian": "ru", "hindi": "hi", "dutch": "nl",
    "turkish": "tr", "polish": "pl", "greek": "el", "swedish": "sv", "urdu": "ur",
    "punjabi": "pa", "tagalog": "tl", "vietnamese": "vi", "ukrainian": "uk",
    "persian": "fa", "farsi": "fa", "hebrew": "he", "irish": "ga", "english": "en",
}

# ── Timer IPC paths ───────────────────────────────────────────────────────────
_TIMER_APP   = os.path.join(BASE_DIR, "timer_app.py")
_TIMER_QUEUE = data(".timer_queue.json")
_TIMER_STATE = data(".timer_state.json")
_TIMER_PID   = data(".timer_pid")

# ── Windows API constants ─────────────────────────────────────────────────────
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
STILL_ACTIVE       = 259
KEYEVENTF_KEYDOWN  = 0x0000
KEYEVENTF_KEYUP    = 0x0002
VK_WIN  = 0x5B
VK_DOWN = 0x28
VK_UP   = 0x26
VK_LEFT = 0x25
VK_RIGHT = 0x27
VK_SHIFT = 0x10
VK_G     = 0x47
VK_R     = 0x52
VK_SNAPSHOT = 0x2C
VK_F4   = 0x73
VK_ALT  = 0x12
VK_F11  = 0x7A
VK_CTRL = 0x11
VK_W    = 0x57
VK_TAB  = 0x09
VK_L    = 0x4C
VK_A    = 0x41
VK_C    = 0x43
WM_APPCOMMAND               = 0x0319
APPCOMMAND_MEDIA_PLAY_PAUSE = 14
APPCOMMAND_MEDIA_NEXTTRACK  = 11
APPCOMMAND_MEDIA_PREVTRACK  = 12
APPCOMMAND_MEDIA_STOP       = 13

# ── Unit conversion tables ────────────────────────────────────────────────────
_UNIT_GROUPS = {
    "length": {
        "m": 1, "meter": 1, "meters": 1,
        "km": 1000, "kilometer": 1000, "kilometers": 1000,
        "mile": 1609.344, "miles": 1609.344,
        "foot": 0.3048, "feet": 0.3048, "ft": 0.3048,
        "inch": 0.0254, "inches": 0.0254,
        "cm": 0.01, "centimeter": 0.01, "centimeters": 0.01,
        "yard": 0.9144, "yards": 0.9144,
    },
    "mass": {
        "kg": 1, "kilogram": 1, "kilograms": 1,
        "g": 0.001, "gram": 0.001, "grams": 0.001,
        "lb": 0.453592, "pound": 0.453592, "pounds": 0.453592, "lbs": 0.453592,
        "oz": 0.0283495, "ounce": 0.0283495, "ounces": 0.0283495,
    },
    "volume": {
        "l": 1, "liter": 1, "liters": 1,
        "ml": 0.001, "milliliter": 0.001, "milliliters": 0.001,
        "gallon": 3.78541, "gallons": 3.78541,
        "pint": 0.473176, "pints": 0.473176,
        "cup": 0.236588, "cups": 0.236588,
    },
    "speed": {
        "mps": 1, "mph": 0.44704, "kph": 0.277778, "kmh": 0.277778,
        "knot": 0.514444, "knots": 0.514444,
    },
}

# ── City → timezone map ───────────────────────────────────────────────────────
_CITY_TIMEZONES = {
    "london": "Europe/London", "uk": "Europe/London", "england": "Europe/London",
    "paris": "Europe/Paris", "france": "Europe/Paris",
    "berlin": "Europe/Berlin", "germany": "Europe/Berlin",
    "amsterdam": "Europe/Amsterdam", "netherlands": "Europe/Amsterdam",
    "rome": "Europe/Rome", "italy": "Europe/Rome",
    "madrid": "Europe/Madrid", "spain": "Europe/Madrid",
    "moscow": "Europe/Moscow", "russia": "Europe/Moscow",
    "istanbul": "Europe/Istanbul", "turkey": "Europe/Istanbul",
    "dubai": "Asia/Dubai", "uae": "Asia/Dubai",
    "riyadh": "Asia/Riyadh", "saudi arabia": "Asia/Riyadh",
    "mumbai": "Asia/Kolkata", "delhi": "Asia/Kolkata", "india": "Asia/Kolkata",
    "karachi": "Asia/Karachi", "pakistan": "Asia/Karachi",
    "bangkok": "Asia/Bangkok", "thailand": "Asia/Bangkok",
    "singapore": "Asia/Singapore",
    "jakarta": "Asia/Jakarta", "indonesia": "Asia/Jakarta",
    "hong kong": "Asia/Hong_Kong",
    "beijing": "Asia/Shanghai", "shanghai": "Asia/Shanghai", "china": "Asia/Shanghai",
    "seoul": "Asia/Seoul", "korea": "Asia/Seoul",
    "tokyo": "Asia/Tokyo", "japan": "Asia/Tokyo",
    "sydney": "Australia/Sydney", "australia": "Australia/Sydney",
    "new york": "America/New_York", "nyc": "America/New_York",
    "chicago": "America/Chicago",
    "los angeles": "America/Los_Angeles", "la": "America/Los_Angeles",
    "toronto": "America/Toronto", "ottawa": "America/Toronto",
    "vancouver": "America/Vancouver",
    "mexico city": "America/Mexico_City", "mexico": "America/Mexico_City",
    "sao paulo": "America/Sao_Paulo", "brazil": "America/Sao_Paulo",
    "buenos aires": "America/Argentina/Buenos_Aires",
    "argentina": "America/Argentina/Buenos_Aires",
    "cairo": "Africa/Cairo", "egypt": "Africa/Cairo",
    "nairobi": "Africa/Nairobi", "kenya": "Africa/Nairobi",
    "johannesburg": "Africa/Johannesburg", "south africa": "Africa/Johannesburg",
}

# ── Sites ─────────────────────────────────────────────────────────────────────
SITE_MAP = {
    "youtube":               "https://www.youtube.com",
    "youtube music":         "https://music.youtube.com",
    "gmail":                 "https://mail.google.com",
    "google":                "https://www.google.com",
    "github":                "https://www.github.com",
    "reddit":                "https://www.reddit.com",
    "twitter":               "https://www.twitter.com",
    "netflix":               "https://www.netflix.com",
    "twitch":                "https://www.twitch.tv",
    "spotify web":           "https://open.spotify.com",
    "chatgpt":               "https://chat.openai.com",
    "claude":                "https://claude.ai",
    "amazon":                "https://www.amazon.com",
    "wikipedia":             "https://www.wikipedia.org",
    "brightspace carleton":  "https://brightspace.carleton.ca/d2l/home",
    "brightspace algonquin": "https://brightspace.algonquincollege.com/d2l/home",
}

# ── Apps ──────────────────────────────────────────────────────────────────────
APP_NAMES = [
    "spotify", "brave", "chrome", "edge",
    "notepad", "calculator", "explorer", "task manager", "paint",
    "word", "excel", "powerpoint",
    "vs code", "discord", "steam", "vlc", "league of legends",
    "soundswitch",
    "git bash", "terminal", "7-zip", "qbittorrent",
    "iracing", "assetto corsa", "rocket league", "wallpaper engine",
    "garage 61", "crew chief", "moza", "riot client",
    "proton vpn", "steelseries", "wireshark", "vmware", "packet tracer",
    "xampp", "malwarebytes", "revo uninstaller",
    "outlook", "whatsapp",
]

APP_EXTRA_CANDIDATES = {
    "spotify":      [r"%APPDATA%\Spotify\Spotify.exe",
                     r"%LOCALAPPDATA%\Microsoft\WindowsApps\Spotify.exe"],
    "brave":        [r"%LOCALAPPDATA%\BraveSoftware\Brave-Browser\Application\brave.exe"],
    "chrome":       [r"%PROGRAMFILES%\Google\Chrome\Application\chrome.exe",
                     r"%PROGRAMFILES(X86)%\Google\Chrome\Application\chrome.exe",
                     r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"],
    "edge":         [r"%PROGRAMFILES(X86)%\Microsoft\Edge\Application\msedge.exe",
                     r"%PROGRAMFILES%\Microsoft\Edge\Application\msedge.exe"],
    "discord":      [r"%LOCALAPPDATA%\Discord\app-*\Discord.exe",
                     r"%APPDATA%\discord\Discord.exe"],
    "vs code":      [r"%LOCALAPPDATA%\Programs\Microsoft VS Code\Code.exe"],
    "steam":        [r"C:\Program Files (x86)\Steam\Steam.exe"],
    "vlc":          [r"C:\Program Files\VideoLAN\VLC\vlc.exe",
                     r"C:\Program Files (x86)\VideoLAN\VLC\vlc.exe"],
    "league of legends": [r"%USERPROFILE%\Desktop\League of Legends.lnk",
                          r"%PROGRAMDATA%\Microsoft\Windows\Start Menu\Programs\Riot Games\League of Legends.lnk"],
    "word":         [r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
                     r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE"],
    "excel":        [r"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE",
                     r"C:\Program Files (x86)\Microsoft Office\root\Office16\EXCEL.EXE"],
    "powerpoint":   [r"C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE"],
    "soundswitch":  [r"%LOCALAPPDATA%\Programs\SoundSwitch\SoundSwitch.exe",
                     r"%LOCALAPPDATA%\SoundSwitch\SoundSwitch.exe",
                     r"C:\Program Files\SoundSwitch\SoundSwitch.exe",
                     r"C:\Program Files (x86)\SoundSwitch\SoundSwitch.exe"],
    "git bash":     [r"%PROGRAMFILES%\Git\git-bash.exe",
                     r"%PROGRAMFILES(X86)%\Git\git-bash.exe"],
    "terminal":     [r"%LOCALAPPDATA%\Microsoft\WindowsApps\wt.exe"],
    "7-zip":        [r"%PROGRAMFILES%\7-Zip\7zFM.exe",
                     r"%PROGRAMFILES(X86)%\7-Zip\7zFM.exe"],
    "qbittorrent":  [r"%PROGRAMFILES%\qBittorrent\qbittorrent.exe",
                     r"%PROGRAMFILES(X86)%\qBittorrent\qbittorrent.exe",
                     r"%LOCALAPPDATA%\Programs\qBittorrent\qbittorrent.exe"],
    # Steam games launch via Steam's .url shortcuts (steam://rungameid/...)
    "iracing":          [r"%APPDATA%\Microsoft\Windows\Start Menu\Programs\Steam\iRacing.url",
                         r"%USERPROFILE%\Desktop\iRacing.url"],
    "assetto corsa":    [r"%APPDATA%\Microsoft\Windows\Start Menu\Programs\Steam\Assetto Corsa.url"],
    "rocket league":    [r"%APPDATA%\Microsoft\Windows\Start Menu\Programs\Steam\Rocket League.url",
                         r"%USERPROFILE%\Desktop\Rocket League.url"],
    "wallpaper engine": [r"%APPDATA%\Microsoft\Windows\Start Menu\Programs\Steam\Wallpaper Engine.url",
                         r"%USERPROFILE%\Desktop\Wallpaper Engine.url"],
    "garage 61":        [r"%APPDATA%\garage61-install\garage61-launcher.exe"],
    "crew chief":       [r"%PROGRAMFILES(X86)%\Britton IT Ltd\CrewChiefV4\CrewChiefV4.exe"],
    "moza":             [r"%PROGRAMFILES(X86)%\MOZA Pit House\MOZA Pit House.exe"],
    "riot client":      [r"C:\Riot Games\Riot Client\RiotClientServices.exe"],
    "proton vpn":       [r"%PROGRAMFILES%\Proton\VPN\ProtonVPN.Launcher.exe"],
    "steelseries":      [r"%PROGRAMFILES%\SteelSeries\GG\SteelSeriesGG.exe"],
    "wireshark":        [r"%PROGRAMFILES%\Wireshark\Wireshark.exe"],
    "vmware":           [r"%PROGRAMFILES(X86)%\VMware\VMware Workstation\vmware.exe"],
    "packet tracer":    [r"%PROGRAMFILES%\Cisco Packet Tracer 8.2.2\bin\PacketTracer.exe"],
    "xampp":            [r"C:\xampp\xampp-control.exe"],
    "malwarebytes":     [r"%PROGRAMFILES%\Malwarebytes\Anti-Malware\Malwarebytes.exe"],
    "revo uninstaller": [r"%PROGRAMFILES%\VS Revo Group\Revo Uninstaller\RevoUnin.exe"],
}

APP_SHELL_ALIAS = {
    "notepad":      "notepad.exe",
    "calculator":   "calc.exe",
    "explorer":     "explorer.exe",
    "task manager": "taskmgr.exe",
    "paint":        "mspaint.exe",
    # Store apps — launched by AppUserModelID
    "outlook":      r"shell:AppsFolder\Microsoft.OutlookForWindows_8wekyb3d8bbwe!Microsoft.OutlookforWindows",
    "whatsapp":     r"shell:AppsFolder\5319275A.WhatsAppDesktop_cv1g1gvanyjgm!App",
}

SEQUENCES = {
    "work mode":     [APP_EXTRA_CANDIDATES["discord"], APP_EXTRA_CANDIDATES["brave"],
                      APP_EXTRA_CANDIDATES["spotify"]],
    "gaming mode":   [APP_EXTRA_CANDIDATES["discord"], APP_EXTRA_CANDIDATES["spotify"],
                      APP_EXTRA_CANDIDATES["steam"]],
    "movie mode":    ["https://shuttletv.su/", "https://aether.bar/"],
    "anime mode":    ["https://anikototv.to/home", APP_EXTRA_CANDIDATES["discord"]],
    "normal mode":   [APP_EXTRA_CANDIDATES["brave"], APP_EXTRA_CANDIDATES["discord"]],
    "racing mode":   ["iracing", "garage 61", "crew chief", "moza"],
}
SEQUENCES = {k.lower(): v for k, v in SEQUENCES.items()}

# ── Game watch (game_watch.py) ───────────────────────────────────────────────
# Process name (lower case, no .exe) → game. Steam games are also caught by
# Steam's RunningAppID, so this list is for non-Steam launches and anti-cheat games.
GAME_PROCS = {
    "iracingsim64dx11": "iRacing", "iracingsim64": "iRacing",
    "acs": "Assetto Corsa", "acc": "Assetto Corsa Competizione",
    "ac2-win64-shipping": "Assetto Corsa Competizione",
    "rocketleague": "Rocket League", "league of legends": "League of Legends",
    "valorant-win64-shipping": "Valorant", "cs2": "Counter-Strike 2",
    "fortniteclient-win64-shipping": "Fortnite", "eldenring": "Elden Ring",
    "r5apex": "Apex Legends", "monsterhunterwilds": "Monster Hunter Wilds",
    "enshrouded": "Enshrouded",
}
# Steam apps that report as "running" but aren't games (Wallpaper Engine runs all day).
GAME_WATCH_IGNORE_APPIDS = {"431960"}

# ── Focus mode = study, not play (handlers/timers.py handle_focus) ───────────
# While a focus session (and its break) runs, these won't open and Steam games
# won't launch; a game that starts anyway gets an offer to close it.
FOCUS_BLOCKED_APPS  = {"steam", "league of legends", "riot client", "iracing", "assetto corsa",
                       "rocket league", "garage 61", "crew chief", "moza"}
FOCUS_BLOCKED_MODES = {"gaming mode", "racing mode", "movie mode", "anime mode"}
# One spoken nudge per study round (never in a break) if a game or one of these has been in
# front for FOCUS_NUDGE_AFTER seconds. Matched on the browser window's title; nothing is stored.
FOCUS_NUDGE         = True
FOCUS_NUDGE_AFTER   = 45
FOCUS_NUDGE_SITES   = ("YouTube", "Netflix", "Twitch", "TikTok", "Instagram", "Reddit", "Crunchyroll")

# ── Racing setup — "racing mode", or automatically when the iRacing sim starts ─
RACE_AUTO_SETUP     = True          # apply the setup when the sim starts
RACE_COMPANIONS     = ["garage 61", "crew chief", "moza"]   # opened if not running
RACE_PARTY_MODE     = True          # wake word for every command (spotter chatter)
RACE_DISCORD_VOLUME = 50            # percent while racing; None = leave it
RACE_PLAYLIST       = "racing"      # your playlist to shuffle if nothing's playing; "" = off

# ── Audio output by name: "switch to my headphones" → words to look for in the
# device's Windows name. Anything not listed is matched against the names directly.
AUDIO_DEVICE_ALIASES = {
    "headphones": "headphones arctis game", "headset": "headphones arctis game",
    "arctis": "arctis game", "steelseries": "arctis game",
    "speakers": "speakers realtek", "speaker": "speakers realtek", "desktop speakers": "speakers realtek",
    "monitor": "msi", "monitor speakers": "msi", "screen": "msi",
    "sony": "wh-1000xm6", "sony headphones": "wh-1000xm6", "xm6": "wh-1000xm6", "earbuds": "wh-1000xm6",
}

# ── App updates (winget) — never upgraded by "update my apps": JARVIS runs on
# Python 3.10 and the py launcher, and replacing them mid-run can break it.
WINGET_SKIP = ["Python.Python.", "Python.Launcher"]

# ── Assignment deadlines — keywords that mark a calendar event as "due" when
# no Brightspace link is set (BRIGHTSPACE_ICS_URL in local_secrets.py).
DEADLINE_WORDS = ("due", "assignment", "quiz", "exam", "midterm", "final", "lab",
                  "deadline", "submission", "project", "test")
DEADLINE_ALERT_HOURS = 24           # spoken heads-up this long before something's due


# ── App discovery ─────────────────────────────────────────────────────────────
def _registry_lookup(app_keyword):
    try:
        import winreg
        roots = [
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"),
            (winreg.HKEY_CURRENT_USER,  r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
        ]
        kw = app_keyword.lower().replace(" ", "")
        for hive, path in roots:
            try:
                reg = winreg.OpenKey(hive, path)
            except OSError:
                continue
            for i in range(winreg.QueryInfoKey(reg)[0]):
                try:
                    sub_name = winreg.EnumKey(reg, i)
                    sub = winreg.OpenKey(reg, sub_name)
                    try:
                        disp, _ = winreg.QueryValueEx(sub, "DisplayName")
                        if kw in disp.lower().replace(" ", ""):
                            try:
                                loc, _ = winreg.QueryValueEx(sub, "InstallLocation")
                                if loc:
                                    for exe in [f"{disp}.exe", f"{sub_name}.exe",
                                                "brave.exe", "firefox.exe", "Code.exe",
                                                "Discord.exe", "Spotify.exe"]:
                                        candidate = os.path.join(loc, exe)
                                        if os.path.exists(candidate):
                                            return candidate
                            except OSError:
                                pass
                    except OSError:
                        pass
                except OSError:
                    continue
    except ImportError:
        pass
    return None


def resolve_app_path(name):
    if name in APP_SHELL_ALIAS:
        return APP_SHELL_ALIAS[name]
    for raw in APP_EXTRA_CANDIDATES.get(name, []):
        expanded = os.path.expandvars(raw)
        if "*" in expanded:
            matches = glob.glob(expanded)
            if matches:
                return sorted(matches)[-1]
        elif os.path.exists(expanded):
            return expanded
    reg = _registry_lookup(name)
    if reg:
        return reg
    try:
        result = subprocess.run(
            ["where", name.replace(" ", "") + ".exe"],
            capture_output=True, text=True, creationflags=_NO_WINDOW,   # no console flash at logon
        )
        if result.returncode == 0:
            found = result.stdout.strip().splitlines()[0]
            if found and os.path.exists(found):
                return found
    except Exception:
        pass
    return None


# ── App discovery (background) ────────────────────────────────────────────────
APP_MAP: dict = {}
_APP_MAP_READY = threading.Event()
_APP_CACHE = data("app_paths.json")


def _load_app_cache() -> None:
    """Last run's app paths, so modes work the moment JARVIS starts (the full scan can
    take seconds on a cold disk at logon). Only paths that still exist are used."""
    import json
    try:
        with open(_APP_CACHE, encoding="utf-8") as f:
            cached = json.load(f)
    except (OSError, ValueError):
        return
    for n, p in cached.items():
        if n in APP_NAMES and isinstance(p, str) and (
                p.startswith("shell:") or p.endswith(".exe") and "\\" not in p or os.path.exists(p)):
            APP_MAP[n] = p
    if APP_MAP:
        _APP_MAP_READY.set()


def _scan_apps() -> None:
    import json
    log.info("Scanning for apps (background)...")
    found = {}
    for _n in APP_NAMES:
        _p = resolve_app_path(_n)
        if _p:
            found[_n] = _p
            APP_MAP[_n] = _p
            log.info(f"  \u2713 {_n}")
        else:
            APP_MAP.pop(_n, None)
            log.info(f"  \u2717 {_n}")
    log.info(f"  \U0001f4cb Sequences: {list(SEQUENCES.keys())}")
    _APP_MAP_READY.set()
    try:
        tmp = _APP_CACHE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(found, f)
        os.replace(tmp, _APP_CACHE)
    except OSError as e:
        log.warning(f"Couldn't save app cache: {e}")


def wait_for_apps(timeout: float = 15) -> bool:
    """Block until APP_MAP is filled (instant once the cache or scan has run)."""
    return _APP_MAP_READY.wait(timeout)


_load_app_cache()


threading.Thread(target=_scan_apps, daemon=True, name="app-scan").start()

# ── Lower process priority — after startup ────────────────────────────────────
# Below-normal from the first second meant that at logon, with Windows, OneDrive, Steam
# and Discord all starting, JARVIS got the CPU last and took far longer to come up.
# voice_listener calls this a minute after "Online.".
def lower_priority() -> None:
    try:
        ctypes.windll.kernel32.SetPriorityClass(ctypes.windll.kernel32.GetCurrentProcess(), 0x4000)
        log.info("  \u2713 Priority: below-normal (startup done)")
    except Exception as _e:
        log.warning(f"Could not set priority: {_e}")


# ── Voice ducking: lower other apps while JARVIS speaks ──────────────────────
DUCKING      = True
DUCK_LEVEL   = 0.3                    # others play at 30% of their volume while JARVIS talks
DUCK_EXCLUDE = ("discord",             # never duck: friends on a call
                "python")              # JARVIS's own family: timer alarms, HUD


# ── Steam games (installed, from every Steam library) ────────────────────────
# {name: appid}. Read once at import — a few small text files, a couple of ms.
_STEAM_SKIP = re.compile(r"redistributable|proton|steam linux runtime|steamvr|"
                         r"dedicated server|soundtrack|sdk\b", re.I)


def steam_libraries() -> list:
    """Every Steam library folder (the install dir first), each once. [] without Steam."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Valve\Steam") as k:
            steam = winreg.QueryValueEx(k, "SteamPath")[0]
    except OSError:
        return []
    libs = [os.path.normpath(steam)]
    try:
        with open(os.path.join(steam, "steamapps", "libraryfolders.vdf"), encoding="utf-8") as f:
            libs += [os.path.normpath(p.replace("\\\\", "\\"))
                     for p in re.findall(r'"path"\s+"(.+?)"', f.read())]
    except OSError:
        pass
    # The registry path is lower-case, the .vdf one isn't — same folder.
    return list({os.path.normcase(x): x for x in reversed(libs)}.values())[::-1]


def _scan_steam_games() -> dict:
    games: dict = {}
    for lib in steam_libraries():
        apps = os.path.join(lib, "steamapps")
        try:
            names = [n for n in os.listdir(apps) if n.startswith("appmanifest_")]
        except OSError:
            continue
        for n in names:
            try:
                with open(os.path.join(apps, n), encoding="utf-8", errors="replace") as f:
                    txt = f.read()
                name = re.search(r'"name"\s+"(.+?)"', txt).group(1)
                appid = re.search(r'"appid"\s+"(\d+)"', txt).group(1)
            except (OSError, AttributeError):
                continue
            if not _STEAM_SKIP.search(name):
                games[name] = appid
    return games


STEAM_GAMES: dict = _scan_steam_games()


# ── Sports (ESPN public site API — free, no key) ──────────────────────────────
SPORTS_LEAGUES = {"nhl": "hockey/nhl", "nba": "basketball/nba",
                  "nfl": "football/nfl", "mlb": "baseball/mlb"}
SPORTS_LEAGUE_WORDS = {"nhl": "nhl", "hockey": "nhl", "nba": "nba", "basketball": "nba",
                       "nfl": "nfl", "football": "nfl", "mlb": "mlb", "baseball": "mlb"}
# Spoken nicknames ESPN doesn't use → ESPN nickname
SPORTS_ALIASES = {
    "sens": "senators", "leafs": "maple leafs", "habs": "canadiens", "canes": "hurricanes",
    "bolts": "lightning", "pens": "penguins", "caps": "capitals", "wings": "red wings",
    "nucks": "canucks", "yotes": "coyotes", "preds": "predators", "jackets": "blue jackets",
    "knights": "golden knights", "sixers": "76ers", "cavs": "cavaliers", "mavs": "mavericks",
    "wolves": "timberwolves", "blazers": "trail blazers", "jays": "blue jays", "sox": "red sox",
    "niners": "49ers", "pats": "patriots", "bucs": "buccaneers", "o's": "orioles",
}
SPORTS_TEAMS = [   # (league, espn id, full name, nickname) from ESPN, static
    # NHL (32)
    ('nhl', '25', 'Anaheim Ducks', 'ducks'),
    ('nhl', '1', 'Boston Bruins', 'bruins'),
    ('nhl', '2', 'Buffalo Sabres', 'sabres'),
    ('nhl', '3', 'Calgary Flames', 'flames'),
    ('nhl', '7', 'Carolina Hurricanes', 'hurricanes'),
    ('nhl', '4', 'Chicago Blackhawks', 'blackhawks'),
    ('nhl', '17', 'Colorado Avalanche', 'avalanche'),
    ('nhl', '29', 'Columbus Blue Jackets', 'blue jackets'),
    ('nhl', '9', 'Dallas Stars', 'stars'),
    ('nhl', '5', 'Detroit Red Wings', 'red wings'),
    ('nhl', '6', 'Edmonton Oilers', 'oilers'),
    ('nhl', '26', 'Florida Panthers', 'panthers'),
    ('nhl', '8', 'Los Angeles Kings', 'kings'),
    ('nhl', '30', 'Minnesota Wild', 'wild'),
    ('nhl', '10', 'Montreal Canadiens', 'canadiens'),
    ('nhl', '27', 'Nashville Predators', 'predators'),
    ('nhl', '11', 'New Jersey Devils', 'devils'),
    ('nhl', '12', 'New York Islanders', 'islanders'),
    ('nhl', '13', 'New York Rangers', 'rangers'),
    ('nhl', '14', 'Ottawa Senators', 'senators'),
    ('nhl', '15', 'Philadelphia Flyers', 'flyers'),
    ('nhl', '16', 'Pittsburgh Penguins', 'penguins'),
    ('nhl', '18', 'San Jose Sharks', 'sharks'),
    ('nhl', '124292', 'Seattle Kraken', 'kraken'),
    ('nhl', '19', 'St. Louis Blues', 'blues'),
    ('nhl', '20', 'Tampa Bay Lightning', 'lightning'),
    ('nhl', '21', 'Toronto Maple Leafs', 'maple leafs'),
    ('nhl', '129764', 'Utah Mammoth', 'mammoth'),
    ('nhl', '22', 'Vancouver Canucks', 'canucks'),
    ('nhl', '37', 'Vegas Golden Knights', 'golden knights'),
    ('nhl', '23', 'Washington Capitals', 'capitals'),
    ('nhl', '28', 'Winnipeg Jets', 'jets'),
    # NBA (30)
    ('nba', '1', 'Atlanta Hawks', 'hawks'),
    ('nba', '2', 'Boston Celtics', 'celtics'),
    ('nba', '17', 'Brooklyn Nets', 'nets'),
    ('nba', '30', 'Charlotte Hornets', 'hornets'),
    ('nba', '4', 'Chicago Bulls', 'bulls'),
    ('nba', '5', 'Cleveland Cavaliers', 'cavaliers'),
    ('nba', '6', 'Dallas Mavericks', 'mavericks'),
    ('nba', '7', 'Denver Nuggets', 'nuggets'),
    ('nba', '8', 'Detroit Pistons', 'pistons'),
    ('nba', '9', 'Golden State Warriors', 'warriors'),
    ('nba', '10', 'Houston Rockets', 'rockets'),
    ('nba', '11', 'Indiana Pacers', 'pacers'),
    ('nba', '12', 'LA Clippers', 'clippers'),
    ('nba', '13', 'Los Angeles Lakers', 'lakers'),
    ('nba', '29', 'Memphis Grizzlies', 'grizzlies'),
    ('nba', '14', 'Miami Heat', 'heat'),
    ('nba', '15', 'Milwaukee Bucks', 'bucks'),
    ('nba', '16', 'Minnesota Timberwolves', 'timberwolves'),
    ('nba', '3', 'New Orleans Pelicans', 'pelicans'),
    ('nba', '18', 'New York Knicks', 'knicks'),
    ('nba', '25', 'Oklahoma City Thunder', 'thunder'),
    ('nba', '19', 'Orlando Magic', 'magic'),
    ('nba', '20', 'Philadelphia 76ers', '76ers'),
    ('nba', '21', 'Phoenix Suns', 'suns'),
    ('nba', '22', 'Portland Trail Blazers', 'trail blazers'),
    ('nba', '23', 'Sacramento Kings', 'kings'),
    ('nba', '24', 'San Antonio Spurs', 'spurs'),
    ('nba', '28', 'Toronto Raptors', 'raptors'),
    ('nba', '26', 'Utah Jazz', 'jazz'),
    ('nba', '27', 'Washington Wizards', 'wizards'),
    # NFL (32)
    ('nfl', '22', 'Arizona Cardinals', 'cardinals'),
    ('nfl', '1', 'Atlanta Falcons', 'falcons'),
    ('nfl', '33', 'Baltimore Ravens', 'ravens'),
    ('nfl', '2', 'Buffalo Bills', 'bills'),
    ('nfl', '29', 'Carolina Panthers', 'panthers'),
    ('nfl', '3', 'Chicago Bears', 'bears'),
    ('nfl', '4', 'Cincinnati Bengals', 'bengals'),
    ('nfl', '5', 'Cleveland Browns', 'browns'),
    ('nfl', '6', 'Dallas Cowboys', 'cowboys'),
    ('nfl', '7', 'Denver Broncos', 'broncos'),
    ('nfl', '8', 'Detroit Lions', 'lions'),
    ('nfl', '9', 'Green Bay Packers', 'packers'),
    ('nfl', '34', 'Houston Texans', 'texans'),
    ('nfl', '11', 'Indianapolis Colts', 'colts'),
    ('nfl', '30', 'Jacksonville Jaguars', 'jaguars'),
    ('nfl', '12', 'Kansas City Chiefs', 'chiefs'),
    ('nfl', '13', 'Las Vegas Raiders', 'raiders'),
    ('nfl', '24', 'Los Angeles Chargers', 'chargers'),
    ('nfl', '14', 'Los Angeles Rams', 'rams'),
    ('nfl', '15', 'Miami Dolphins', 'dolphins'),
    ('nfl', '16', 'Minnesota Vikings', 'vikings'),
    ('nfl', '17', 'New England Patriots', 'patriots'),
    ('nfl', '18', 'New Orleans Saints', 'saints'),
    ('nfl', '19', 'New York Giants', 'giants'),
    ('nfl', '20', 'New York Jets', 'jets'),
    ('nfl', '21', 'Philadelphia Eagles', 'eagles'),
    ('nfl', '23', 'Pittsburgh Steelers', 'steelers'),
    ('nfl', '25', 'San Francisco 49ers', '49ers'),
    ('nfl', '26', 'Seattle Seahawks', 'seahawks'),
    ('nfl', '27', 'Tampa Bay Buccaneers', 'buccaneers'),
    ('nfl', '10', 'Tennessee Titans', 'titans'),
    ('nfl', '28', 'Washington Commanders', 'commanders'),
    # MLB (30)
    ('mlb', '29', 'Arizona Diamondbacks', 'diamondbacks'),
    ('mlb', '11', 'Athletics', 'athletics'),
    ('mlb', '15', 'Atlanta Braves', 'braves'),
    ('mlb', '1', 'Baltimore Orioles', 'orioles'),
    ('mlb', '2', 'Boston Red Sox', 'red sox'),
    ('mlb', '16', 'Chicago Cubs', 'cubs'),
    ('mlb', '4', 'Chicago White Sox', 'white sox'),
    ('mlb', '17', 'Cincinnati Reds', 'reds'),
    ('mlb', '5', 'Cleveland Guardians', 'guardians'),
    ('mlb', '27', 'Colorado Rockies', 'rockies'),
    ('mlb', '6', 'Detroit Tigers', 'tigers'),
    ('mlb', '18', 'Houston Astros', 'astros'),
    ('mlb', '7', 'Kansas City Royals', 'royals'),
    ('mlb', '3', 'Los Angeles Angels', 'angels'),
    ('mlb', '19', 'Los Angeles Dodgers', 'dodgers'),
    ('mlb', '28', 'Miami Marlins', 'marlins'),
    ('mlb', '8', 'Milwaukee Brewers', 'brewers'),
    ('mlb', '9', 'Minnesota Twins', 'twins'),
    ('mlb', '21', 'New York Mets', 'mets'),
    ('mlb', '10', 'New York Yankees', 'yankees'),
    ('mlb', '22', 'Philadelphia Phillies', 'phillies'),
    ('mlb', '23', 'Pittsburgh Pirates', 'pirates'),
    ('mlb', '25', 'San Diego Padres', 'padres'),
    ('mlb', '26', 'San Francisco Giants', 'giants'),
    ('mlb', '12', 'Seattle Mariners', 'mariners'),
    ('mlb', '24', 'St. Louis Cardinals', 'cardinals'),
    ('mlb', '30', 'Tampa Bay Rays', 'rays'),
    ('mlb', '13', 'Texas Rangers', 'rangers'),
    ('mlb', '14', 'Toronto Blue Jays', 'blue jays'),
    ('mlb', '20', 'Washington Nationals', 'nationals'),
]


# ── Round 4: lectures, schedules, F1 alerts, network tools, screen time, files ──
F1_ALERT_MINUTES   = 15             # spoken heads-up this long before each F1 session
PRAYER_METHOD        = "ISNA"       # prayer-time angles: ISNA, MWL, Egypt, Makkah, Karachi, Tehran, Jafari
PRAYER_ASR           = "standard"   # "standard" (Shafi'i/Maliki/Hanbali) or "hanafi" (later Asr)
PRAYER_REMIND_BEFORE = 0            # minutes: extra heads-up before each prayer (0 = only at the time)
# Where to calculate for: {"name", "lat", "lon"} — set PRAYER_LOCATION in local_secrets.py (it's your
# city, so not committed). None = HOME_CITY / IP location, which a VPN can move to another city.
PRAYER_LOCATION      = getattr(_local_secrets, "PRAYER_LOCATION", None)
# Minutes added to each calculated athan time to match your mosque's printed timetable,
# e.g. {"fajr": 2, "isha": -3}. Also read from local_secrets.py.
PRAYER_OFFSETS       = getattr(_local_secrets, "PRAYER_OFFSETS", None) or {}
PRAYER_PAUSE_MUSIC   = True         # pause Spotify (music only, never videos) when a prayer begins;
                                    #   "don't pause music at prayer time" switches it off by voice
PRAYER_IN_GAMES      = True         # speak "It's time for Asr" (and pause music) even mid-game; False = hold it till the game ends
PRAYER_RESUME_MINUTES = 10          # start Spotify again this long after a prayer pause (0 = wait for "resume")
PRAYER_ATHAN_VOLUME  = 0.6          # athan recording volume (0–1); the file is athan.mp3 (athan_fajr.mp3 for
                                    #   Fajr) in %LOCALAPPDATA%\JARVIS — none = spoken reminder only
SUHOOR_REMIND_BEFORE = 30           # in Ramadan: "suhoor ends in 30 minutes" before Fajr (0 = off)
HIJRI_ADJUST         = 0            # days to shift the Hijri date if your mosque's moon sighting differs
SCREEN_TIME_SAMPLE = 5              # seconds between foreground-app samples
SCREEN_TIME_IDLE   = 300            # no keyboard/mouse this long → not counted
SCREEN_TIME_DAYS   = 35             # days of screen time kept
_DOCS = next((d for d in (os.path.join(os.path.expanduser("~"), "OneDrive", "Documents"),
                          os.path.join(os.path.expanduser("~"), "Documents")) if os.path.isdir(d)),
             os.path.expanduser("~"))
LECTURE_DIR        = os.path.join(_DOCS, "JARVIS Lectures")   # transcripts + summaries (yours, backed up)
LECTURE_QUIZ_SIZE  = 8              # questions in "quiz me on my lecture"
LECTURE_MAX_HOURS  = 4              # a forgotten recording stops itself
# Where "find my …" looks (missing folders are skipped)
FILE_SEARCH_DIRS = [os.path.join(os.path.expanduser("~"), d) for d in
                    ("Desktop", "Documents", "Downloads", "OneDrive\\Desktop", "OneDrive\\Documents",
                     "OneDrive\\Pictures", "Pictures", "Videos", "Music")]


# ── Round 6: deals, phone, lookups, Quran, offline voice ─────────────────────
DEAL_CHECK_HOURS = 4                # how often watched games are checked for a sale
# Phone reminders through ntfy ("send reminders to my phone"). By default a random topic on the
# public server, kept in the data folder; set these in local_secrets.py for your own server.
NTFY_SERVER = _secret("NTFY_SERVER", optional=True) or "https://ntfy.sh"
NTFY_TOPIC  = _secret("NTFY_TOPIC", optional=True)
NTFY_TOKEN  = _secret("NTFY_TOKEN", optional=True)
PHONE_PUSH  = {"bus", "prayer", "deadline"}      # what goes to the phone
TMDB_API_KEY = _secret("TMDB_API_KEY", optional=True)    # movies: free at themoviedb.org/settings/api
QURAN_TRANSLATION = "en.sahih"      # an edition id from api.alquran.cloud/v1/edition
# "is discord down": name you say → (label, status page). All Statuspage-style summaries.
STATUS_PAGES = {
    "discord": ("Discord", "discordstatus.com"),
    "github": ("GitHub", "www.githubstatus.com"),
    "cloudflare": ("Cloudflare", "www.cloudflarestatus.com"),
    "epic games": ("Epic Games", "status.epicgames.com"),
    "epic": ("Epic Games", "status.epicgames.com"),
    "fortnite": ("Epic Games", "status.epicgames.com"),
    "reddit": ("Reddit", "www.redditstatus.com"),
    "chatgpt": ("ChatGPT", "status.openai.com"),
    "openai": ("OpenAI", "status.openai.com"),
    "claude": ("Claude", "status.claude.com"),
    "zoom": ("Zoom", "status.zoom.us"),
    "dropbox": ("Dropbox", "status.dropbox.com"),
}
