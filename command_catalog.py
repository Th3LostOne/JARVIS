"""Voice-command catalog shown in the Command Center (hud_app.py).

Pure data — no project imports, so the standalone HUD process can load it.
Each entry is (phrase, description, expected_intent):
  • [brackets] mark a slot you fill in, e.g. "open [app]".
  • expected_intent is what intent_parser.parse_intent() must return for the
    phrase (with slots filled from SLOT_EXAMPLES). None = handled by the voice
    listener itself, not the parser. tests: .claude/skills/run-jarvis or
    `py -3.10 -c "import command_catalog as c; c.selftest()"`.
"""

# Accent per category: (accent colour, short glyph shown on the chip)
CATEGORIES = [
    ("Essentials", "#00d4ff", "◆", [
        ("jarvis",                        "Wake me — then say a command", None),
        ("jarvis, [command]",             "Wake word + command in one breath", None),
        ("[command] and [command]",       "Several at once — \"join gaming on discord and open league\"", None),
        ("show commands",                 "Open this Command Center", "hud"),
        ("close commands",                "Close this Command Center", "hud"),
        ("good morning",                  "Briefing — a dashboard here if open: weather, calendar, due, bus, F1, news", "briefing"),
        ("what time is it",               "Current time", "time"),
        ("what's the date",               "Today's date", "date"),
        ("repeat that",                   "Say the last reply again", "repeat_last"),
        ("stop",                          "Stop talking / cancel", "abort"),
        ("[command] while I'm talking",   "Cuts in — 'Jarvis, …' always; a clear command works without 'Jarvis'", None),
        ("carry on",                      "Finish the answer you cut off — also 'go on', 'keep going'", "resume_speech"),
        ("read it out",                   "Speak the card on screen", "card"),
        ("keep that up",                  "Pin the card on screen until dismissed", "card"),
        ("dismiss",                       "Hide the card — also 'hide that', or Esc / click", "card"),
        ("quiet mode",                    "Answers go on screen, not spoken — 'quiet mode off' to talk again", "quiet_mode"),
        ("thank you",                     "End the follow-up conversation", None),
        ("[any question]",                "Anything else goes to the AI (Ollama)", "ai"),
    ]),
    ("Apps & Modes", "#7c5cff", "▣", [
        ("open [app]",                    "Launch an app — spotify, discord, steam, iracing…", "open_app"),
        ("close [app]",                   "Close an app", "close_app"),
        ("work mode",                     "Discord + Brave + Spotify", "sequence"),
        ("gaming mode",                   "Discord + Spotify + Steam", "sequence"),
        ("movie mode",                    "Open the movie sites", "sequence"),
        ("anime mode",                    "Anime site + Discord", "sequence"),
        ("normal mode",                   "Brave + Discord", "sequence"),
        ("racing mode",                   "iRacing + Garage 61 + Crew Chief + Moza, race setup", "sequence"),
        ("close gaming mode",             "Close a mode's apps — also 'I'm done gaming'", "close_sequence"),
        ("make a [mode] mode with [apps]", "Your own mode — apps and sites, e.g. 'with spotify and youtube'", "mode_edit"),
        ("add [app] to [mode] mode",      "Also: remove [app] from [mode] mode", "mode_edit"),
        ("change [mode] mode to [apps]",  "Replace what a mode opens (built-ins too)", "mode_edit"),
        ("delete [mode] mode",            "Remove a mode you made", "mode_edit"),
        ("what modes do i have",          "List modes — 'what's in work mode' for one", "mode_edit"),
        ("save this layout as [mode]",    "Remember where every window sits — used when that mode opens", "layout"),
        ("restore my [mode] layout",      "Put the windows back; also 'what layouts do i have'", "layout"),
        ("open downloads",                "Open a folder — desktop, documents, pictures…", "open_folder"),
        ("find my [file]",                "Find a file by name in Documents, Desktop, Downloads… — then 'open it'", "find_file"),
        ("open it",                       "Open the file just found — 'show it in the folder' for its folder", "find_file"),
        ("summarise it",                  "AI summary of the file just found (PDF, Word, PowerPoint, text)", "summarize_file"),
        ("summarise my latest download",  "AI summary of the newest file in Downloads", "summarize_file"),
        ("open terminal in jarvis",       "Terminal / git bash in a folder", "open_terminal"),
    ]),
    ("Web & Search", "#3d9bff", "⌕", [
        ("search for [query]",            "Google search", "web_search"),
        ("search youtube for [query]",    "Also github, reddit, amazon, twitch, steam, maps…", "web_search"),
        ("find [query] on steam",         "Search a site directly", "web_search"),
        ("open youtube",                  "Open a saved site", "open_site"),
        ("go to github.com",              "Open any web address", "open_site"),
        ("who is [person]",               "Wikipedia summary", "wikipedia"),
        ("define [word]",                 "Dictionary definition", "define"),
    ]),
    ("Music & Audio", "#1ed760", "♫", [
        ("play music",                    "Resume — or shuffle Liked Songs if nothing's loaded", "media"),
        ("pause",                         "Pause only ('play' / 'resume' only plays)", "media"),
        ("next song",                     "Skip track", "media"),
        ("previous song",                 "Previous track", "media"),
        ("what's playing",                "Name the current song", "now_playing"),
        ("volume up",                     "Louder (10% steps) — also 'volume down'", "volume"),
        ("turn down discord",             "Per-app volume (any app, music, game, browser)", "app_volume"),
        ("set spotify to 30 percent",     "Exact per-app level; also mute / unmute [app]", "app_volume"),
        ("volume 30",                     "Set exact volume", "volume"),
        ("mute",                          "Mute / unmute toggle", "volume"),
        ("what song is this",             "Shazam whatever is playing", "identify_music"),
        ("what's the ost",                "Strip voices, identify background music", "anime_ost"),
        ("play [song]",                   "Play any song on Spotify (Premium)", "spotify_play"),
        ("play [song] by [artist]",       "Exact song by an artist", "spotify_play"),
        ("play my hype playlist",         "Your playlists, or any public one", "spotify_play"),
        ("shuffle my racing playlist",    "Shuffle a playlist or artist", "spotify_play"),
        ("play my liked songs",           "Your Liked Songs (shuffle works too)", "spotify_play"),
        ("play songs by [artist]",        "An artist (also: play the album [name])", "spotify_play"),
        ("queue [song]",                  "Add to the play queue", "spotify_play"),
        ("like this song",                "Save what's playing to Liked Songs", "spotify_ctl"),
        ("repeat this song",              "Also: repeat off / shuffle on / shuffle off", "spotify_ctl"),
        ("add this to my [playlist] playlist", "Save the identified song — hype, racing, japan", "add_to_playlist"),
        ("switch audio",                  "Cycle output device (SoundSwitch)", "audio_switch"),
        ("switch to my headphones",       "Pick an output by name — speakers, monitor, arctis…", "audio_switch"),
        ("what audio device am i using",  "Which output the sound is going to", "audio_which"),
        ("join [channel] on discord",     "Any voice channel in any server — \"join lounge\", \"join gaming in hell\"", "discord_join"),
    ]),
    ("Live Info", "#ffb020", "☀", [
        ("what's the weather",            "Now, feels-like, high/low, rain — card here if open", "weather"),
        ("weather tomorrow",              "Tomorrow's forecast — or 'this week'", "weather"),
        ("weather in [city]",             "Any city in the world", "weather"),
        ("when is sunset",                "Sunrise / sunset + daylight (any city)", "sun"),
        ("next holiday",                  "Next public holiday in your province/state", "holiday"),
        ("did the senators win",          "Score / result for any NHL, NBA, NFL, MLB team", "sports"),
        ("when do the leafs play next",   "Next game, in your time zone", "sports"),
        ("nhl scores",                    "Today's games (also nba / nfl / mlb scores)", "sports"),
        ("what's on my calendar today",   "Calendar: today / tomorrow / this week / next event", "calendar"),
        ("what's due this week",          "Assignment deadlines (Brightspace) — also today / tomorrow", "deadlines"),
        ("when's my next assignment due", "The next deadline", "deadlines"),
        ("will it rain in the next hour", "Rain / snow nowcast, 15-minute detail", "weather"),
        ("how many days until christmas", "Countdown to any holiday (or halloween, easter…)", "holiday"),
        ("what's the air quality",        "Air quality index (any city)", "air_quality"),
        ("convert 50 us dollars to euros", "Live exchange rates", "currency"),
        ("price of bitcoin",              "Crypto price + 24h change", "crypto"),
        ("how's [company] stock doing",   "Stock price + today's move", "stock"),
        ("how's the stock market doing",  "S&P 500 — also dow, nasdaq, tsx", "stock"),
        ("translate [phrase] to spanish", "Translate + copy to clipboard", "translate"),
        ("world news",                    "Headlines summarised", "world_news"),
        ("what time is it in [city]",     "World clock", "time_in"),
    ]),
    ("Messages & Travel", "#25d366", "✉", [
        ("message [contact] on whatsapp saying [text]", "Draft a WhatsApp — then 'send it' or 'cancel'", "whatsapp"),
        ("message [contact] on discord saying [text]", "Discord DM — or \"the general channel\" — then 'send it'", "discord_message"),
        ("open my chat with [contact] on discord", "Jump to a Discord DM", "discord_message"),
        ("send it",                       "Send the drafted message (WhatsApp or Discord)", "send_pending"),
        ("open my chat with [contact] on whatsapp", "Jump to a WhatsApp chat", "whatsapp"),
        ("when's the next bus",           "Live departures at your stop (Transit app)", "bus"),
        ("when's the [route] coming",     "Just one route — e.g. 'when's the 88 coming'", "bus"),
        ("next bus to [place]",           "Next trip there + arrival time (Google Maps)", "bus"),
        ("tell me when to leave for the bus", "Alert timed to your walk to the stop", "bus_leave"),
    ]),
    ("Formula 1", "#ff2d4a", "⚑", [
        ("turn on f1 alerts",             "Spoken heads-up 15 min before every session — 'turn off f1 alerts'", "f1_alerts"),
        ("when's the next race",          "Next Grand Prix + local start time", "f1_next"),
        ("who won the last race",         "Winner and podium", "f1_results"),
        ("f1 standings",                  "Drivers' championship top 3", "f1_standings"),
        ("constructor standings",         "Constructors' championship top 3", "f1_standings"),
        ("f1 news",                       "Latest paddock headlines", "f1_news"),
    ]),
    ("Timers & Notes", "#00e0b0", "◷", [
        ("set a timer for 10 minutes",    "Countdown in the timer app", "timer"),
        ("remind me in 20 minutes to [task]", "Reminder with a message", "reminder"),
        ("remind me to [task] in 20 minutes", "Same, either word order", "reminder"),
        ("remind me at 5:30 pm to [task]", "Reminder at a clock time", "reminder_at"),
        ("set an alarm for 7 am",         "Alarm (also: wake me up at 7)", "alarm"),
        ("list timers",                   "What's running", "list_timers"),
        ("cancel timer",                  "Stop the timer", "cancel_timer"),
        ("start stopwatch",               "Also stop / check / reset stopwatch", "stopwatch"),
        ("lap",                           "Record a stopwatch lap", "stopwatch"),
        ("pause the timer",               "Also: resume the timer", "timer_ctl"),
        ("add 5 minutes to the timer",    "Extend the running timer", "timer_ctl"),
        ("start a pomodoro",              "25 min focus + break; \"focus for 45 minutes\", \"stop focus\"", "focus"),
        ("record this lecture",           "Records what the PC plays; 'record this class from my mic' for the room", "lecture"),
        ("stop recording the lecture",    "Transcribe it locally + AI study notes → Documents\\JARVIS Lectures", "lecture"),
        ("open my lecture notes",         "Open the newest lecture transcript + summary", "lecture"),
        ("every weekday at 8 do [command]", "Run any command on a schedule — every day / weekends / on mondays", "schedule"),
        ("at 11 pm run goodnight",        "Run a command once, later today", "schedule"),
        ("what's scheduled",              "List scheduled commands — 'cancel the goodnight schedule'", "schedule"),
        ("open timer",                    "Show the timer window", "open_timer_app"),
        ("take a note [text]",            "Save a note", "note"),
        ("read my notes",                 "Read notes back", "read_notes"),
        ("remember my locker code is 4512", "Remember a personal fact (\"what's my locker code\")", "remember_fact"),
        ("what do you know about me",     "List what JARVIS remembers; \"forget my …\" removes one", "list_facts"),
        ("when is mother's day",          "Any holiday's date, incl. Mother's/Father's Day", "holiday"),
        ("clear my notes",                "Delete all notes", "clear_notes"),
    ]),
    ("Tools & Fun", "#c77dff", "✦", [
        ("what is 12 times 7",            "Calculator", "calculate"),
        ("convert 10 miles to km",        "Units — length, mass, volume, speed, temp", "unit_convert"),
        ("what's in my clipboard",        "Read the clipboard aloud", "clipboard_read"),
        ("summarize my clipboard",        "AI summary of whatever you copied", "clipboard_ai"),
        ("explain what i copied",         "AI explains copied text or code", "clipboard_ai"),
        ("what did i copy before that",   "Clipboard history (last 20, memory only)", "clip_history"),
        ("paste the second last thing",   "Paste an older copy — also 'copy back the 3rd thing'", "clip_history"),
        ("read my clipboard history",     "Your last 5 copies; 'clear clipboard history'", "clip_history"),
        ("read this window",              "Read the text in the focused window (OCR)", "screen_text"),
        ("copy the text from this window", "Grab text you can't select — also 'from my screen'", "screen_text"),
        ("explain this error",            "AI explains the error on your screen", "screen_text"),
        ("summarize this page",           "Summary of the open Brave tab", "summarize_tab"),
        ("summarize this video",          "YouTube video summary from its captions", "summarize_tab"),
        ("tell me a joke",                "Joke", "joke"),
        ("flip a coin",                   "Heads or tails — also 'roll a dice'", "random"),
        ("what's 15% of 80",              "Percentages; \"what percent is 30 of 120\"", "percent"),
        ("tip on 120 split between 4 people", "Tip, total and each share", "percent"),
        ("what's the moon phase",         "Phase, % lit, next full moon", "moon"),
        ("random number between 1 and 50", "Random number", "random"),
    ]),
    ("System", "#8fa3bf", "⚙", [
        ("system status",                 "CPU and RAM usage", "system_status"),
        ("run a speed test",              "Download / upload / ping (Cloudflare)", "speed_test"),
        ("what's my ping",                "Ping, jitter and packet loss", "ping_test"),
        ("tell me when the internet's back", "Watches the connection and tells you when it returns", "net_tool"),
        ("trace route to [host]",         "Hops and latency to a site or IP", "net_tool"),
        ("dns lookup [host]",             "What a name resolves to — also 'what's the ip of [host]'", "net_tool"),
        ("is port 443 open on [host]",    "Open / closed / filtered check", "net_tool"),
        ("who's on my network",           "Scan the LAN: devices, names and makers", "net_tool"),
        ("tell me when the download finishes", "Steam or browser downloads — 'is steam downloading' for status", "downloads"),
        ("what did i do today",           "Screen time by app — also yesterday / this week", "screen_time"),
        ("how long have i been on [app]", "Time in one app today", "screen_time"),
        ("how much storage do i have",    "Free space on every drive", "storage"),
        ("what's using my cpu",           "Top apps by CPU (also: what's eating my ram)", "top_processes"),
        ("screenshot",                    "Save to Desktop — 'screenshot named [name]'", "screenshot"),
        ("set brightness to 40",          "All monitors — also 'brightness up/down'", "brightness"),
        ("dark mode",                     "Windows dark theme — 'light theme' to undo", "theme"),
        ("keep this window on top",       "Pin the focused window above others — 'unpin' to undo", "pin_window"),
        ("read this",                     "Read the selected text aloud", "read_selection"),
        ("night mode",                    "Night light on — 'turn off night mode'", "night_light"),
        ("minimize window",               "Also maximize / close window", "window"),
        ("move this window to the other monitor", "Also: snap window left / right", "window_move"),
        ("clip that",                     "Save the last 30 s of your game (Game Bar)", "clip"),
        ("open my clips",                 "Open the Captures folder", "open_clips"),
        ("screenshot the game",           "Game Bar screenshot of the game", "game_capture"),
        ("start recording",               "Record gameplay (stop recording to save)", "game_capture"),
        ("launch [steam game]",           "Any installed Steam game by name", None),
        ("turn off my monitors",          "Screens off (move the mouse to wake)", "monitors_off"),
        ("goodnight",                     "Pause music, alarm + weather, lock PC", "goodnight"),
        ("type [text]",                   "Types into the focused window (say comma, new line…)", "type_text"),
        ("start dictation",               "Type everything you say until 'stop dictation' — 'Jarvis, …' still runs commands", "dictation"),
        ("press enter",                   "Also escape / tab / space / backspace", "press_key"),
        ("open my latest download",       "Opens it (installers are shown, never run)", "latest_download"),
        ("start jarvis with windows",     "Auto-start on login (also: don't start with windows)", "autostart"),
        ("close this tab",                "Also 'close other tabs', 'pop this tab'", "tab_close_current"),
        ("open sound settings",           "Also display, bluetooth, wifi, power…", "open_settings"),
        ("what's my ip",                  "Local IP — 'public ip' for external", "ip_address"),
        ("check my internet",             "Connection + latency", "internet_check"),
        ("party mode on",                 "Only respond to the wake word", "party_mode"),
        ("lock screen",                   "Lock the PC", "lock"),
        ("how long has my pc been on",    "Uptime", "uptime"),
        ("check for updates",             "Apps with updates (winget) — say 'yes' to install", "app_updates"),
        ("is discord running",            "Check whether an app is open", "is_running"),
        ("open my last screenshot",       "Newest screenshot or capture", "open_screenshot"),
        ("empty recycle bin",             "Asks to confirm first", "recycle_bin"),
        ("restart jarvis",                "Reload JARVIS", "restart_jarvis"),
    ]),
    ("Racing & Study", "#ff8a3d", "⚡", [
        ("what's my position",            "iRacing: position (class too in multiclass)", "race_info"),
        ("how much fuel do i have",       "Litres + how many laps it's good for", "race_info"),
        ("gap to the car ahead",          "Also: gap to the car behind / the leader", "race_info"),
        ("what was my last lap",          "Also: what's my best lap", "race_info"),
        ("how many laps are left",        "Or time left in the session", "race_info"),
        ("how many incidents do i have",  "Incident count (and the limit)", "race_info"),
        ("what's the subnet mask for a /27", "Mask, addresses and usable hosts", "subnet"),
        ("what's the cidr for 255.255.255.192", "Mask → prefix", "subnet"),
        ("network address of 10.1.2.77/20", "Network, broadcast and usable range", "subnet"),
        ("what's 192 in binary",          "Also hex, and binary/hex to decimal", "base_convert"),
        ("quiz me on subnetting",         "Spoken quiz — 'skip', 'stop the quiz'; also binary", "quiz"),
    ]),
    ("Diagnostics", "#3dffb0", "✚", [
        ("run diagnostics",               "Full system debug — ~40 checks, spoken summary + report", "diagnostics"),
        ("repair jarvis",                 "Diagnose and auto-fix safe problems", "diagnostics"),
        ("something's wrong",             "Same as run diagnostics", "diagnostics"),
        ("health check",                  "Same as run diagnostics", "diagnostics"),
        ("DIAGNOSE_JARVIS.bat",           "Double-click if JARVIS won't start at all", None),
    ]),
    ("Power", "#ff5a5a", "⏻", [
        ("shutdown",                      "10-second countdown — say 'abort' to cancel", "shutdown"),
        ("restart",                       "Reboot with countdown", "restart"),
        ("sleep",                         "Sleep with 5-second countdown", "sleep"),
        ("abort",                         "Cancel a pending power action", "abort"),
    ]),
]

# Values used to fill [slots] when self-testing the catalog against the parser.
SLOT_EXAMPLES = {
    "[app]": "spotify", "[query]": "lofi beats", "[person]": "lewis hamilton",
    "[word]": "serendipity", "[playlist]": "hype", "[channel]": "gaming",
    "[city]": "tokyo", "[company]": "nvidia", "[phrase]": "good morning",
    "[task]": "stretch", "[text]": "buy milk", "[any question]": "why is the sky blue",
    "[command]": "open spotify", "[song]": "blinding lights", "[artist]": "the weeknd",
    "[contact]": "mom", "[route]": "88", "[place]": "carleton university",
    "[mode]": "chill", "[apps]": "spotify and discord",
    "[host]": "google.com", "[file]": "subnetting assignment",
}


def iter_commands():
    """Yield (category, accent, glyph, phrase, description, intent)."""
    for cat, accent, glyph, rows in CATEGORIES:
        for phrase, desc, intent in rows:
            yield cat, accent, glyph, phrase, desc, intent


def fill_slots(phrase: str) -> str:
    for slot, val in SLOT_EXAMPLES.items():
        phrase = phrase.replace(slot, val)
    return phrase


def selftest() -> int:
    """Check every catalog phrase routes to its expected intent. Returns failures."""
    from intent_parser import parse_intent
    bad = 0
    for cat, _, _, phrase, _, want in iter_commands():
        if want is None:
            continue
        got = parse_intent(fill_slots(phrase))[0]
        if got != want:
            bad += 1
            print(f"FAIL [{cat}] {phrase!r}: expected {want}, got {got}")
    print(f"catalog selftest: {sum(1 for c in iter_commands() if c[5])} checked, {bad} failed")
    return bad
