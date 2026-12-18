# J.A.R.V.I.S — LINKS Mark II

<p align="center">
  <strong>Say the word. It handles the rest.</strong><br>
  A Windows voice assistant that lives in your system tray: apps, media, live info,
  timers, system control and a local AI, all hands-free.
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.10-3776AB?logo=python&logoColor=white" alt="Python 3.10">
  <img src="https://img.shields.io/badge/Platform-Windows%2010%20%7C%2011-0078D6?logo=windows&logoColor=white" alt="Windows 10 | 11">
  <img src="https://img.shields.io/badge/AI-Ollama%20(llama3)-000000?logo=ollama&logoColor=white" alt="Ollama llama3">
  <img src="https://img.shields.io/badge/Voice-edge--tts-0A84FF" alt="edge-tts">
  <img src="https://img.shields.io/badge/APIs-free%2C%20no%20keys-3DFFB0" alt="Free APIs, no keys">
</p>

<p align="center">
  <a href="#overview">Overview</a> ·
  <a href="#capabilities">Capabilities</a> ·
  <a href="#command-center">Command Center</a> ·
  <a href="#architecture">Architecture</a> ·
  <a href="#installation">Installation</a> ·
  <a href="#diagnostics-and-troubleshooting">Troubleshooting</a> ·
  <a href="#development">Development</a>
</p>

---

## Overview

JARVIS runs quietly in the Windows system tray and listens for its wake word. Say
**"Jarvis"** followed by a command, or say "Jarvis" alone and it waits for a follow-up.

- **Local first.** Speech is recognised on your PC (faster-whisper), matched to commands by a
  fast rule-based parser, and anything it doesn't recognise goes to a local Ollama model.
  Lectures, dictation, screen time and file summaries never leave the machine either.
- **Free live data.** Weather, currency, crypto, stocks, F1, translation, sunrise/sunset
  and air quality come from free public APIs with no sign-ups or keys.
- **Native system control.** Volume, per-monitor brightness, dark mode, night light,
  windows and power through Windows APIs, not fragile key presses.
- **Self-diagnosing.** Crashes are recorded automatically, and one voice command runs a
  full health check and repairs what it safely can.

> Built with a lot of AI-assisted ("vibe") coding. This is a personal project, shared as-is.

## Capabilities

### Apps, sites and modes

- Launch any installed Steam game by name ("launch monster hunter wilds", "play subnautica two").
- Open or close 40 auto-discovered apps: Spotify, Brave, Discord, Steam, VS Code,
  iRacing, Assetto Corsa, Wireshark, VMware and more.
- Open websites by name ("open youtube") or by domain ("go to twitch.tv").
- Site search: "search youtube for lo-fi", "search github for pystray".
- Modes launch several things at once: work, gaming, movie, anime, normal and racing mode.
  "Close gaming mode" / "I'm done gaming" closes them again.
- Make your own by voice: "make a mode called study with vs code, packet tracer and youtube",
  "add spotify to study mode", "delete study mode".

### Racing and gaming

- Racing setup on "racing mode", or automatically when the iRacing sim starts: companion apps
  (Garage 61, Crew Chief, Moza), party mode, Discord quieter, racing playlist; undone when
  the sim closes.
- Live iRacing info by voice: position, fuel and laps left, gap ahead/behind, last and best
  lap, laps or time left, incidents (pyirsdk, local).
- Do Not Disturb while any game runs: reminder pop-ups and deadline alerts wait, then are
  read out when you quit.
- "Tell me when the download finishes": Steam game updates or browser downloads;
  "is steam downloading" for the current state.
- Window layouts: "save this layout as study"; a layout named after a mode is restored
  whenever that mode opens.

### Screen, pages and clipboard

- "Read this window", "copy the text from this window", "explain this error": Windows'
  built-in OCR, on this PC.
- "Summarize this page" / "summarize this video": the open Brave tab (YouTube via captions),
  summarised by the local AI.
- Clipboard history: "what did I copy before that", "paste the second last thing"
  (memory only; password-manager copies skipped).

### Lectures, files and dictation

- **Lecture recorder:** "record this lecture" records what the PC is playing (or "from my mic"
  for a class in the room). "Stop recording" transcribes it locally with Whisper and the local AI
  writes study notes; transcript + summary land in `Documents\JARVIS Lectures`.
- **Dictation:** "start dictation" types everything you say into the focused window, with
  punctuation, until "stop dictation". "Jarvis, …" still runs commands meanwhile.
- **Find files:** "find my subnetting assignment" searches Desktop, Documents, Downloads and
  OneDrive by name; then "open it", "show it in the folder" or "summarise it".
- **Summarise documents:** "summarise my latest download": PDF, Word, PowerPoint or text,
  summarised by the local AI (long files are summarised part by part).

### Media

- "Play blinding lights", "play my hype playlist", "shuffle drake", "queue numb":
  any song, artist, album or playlist on Spotify (Premium), on whichever device is active.
- Play/pause, skip, previous and stop; launches Spotify if needed. "Play my liked songs".
- Music and videos dip while JARVIS talks and come back afterwards (Discord is never lowered).
- "Add this to my hype playlist": saves the current song to a named playlist.
- Volume up/down, set an exact level, mute/unmute; switch audio output via SoundSwitch.
- Per-app volume: "turn down discord", "set spotify to 30 percent", "mute the game".
- "Like this song", "repeat this song", "shuffle off" for what's playing on Spotify.
- "What song is this": recognises music playing on your PC (Shazam).
- Join a Discord voice channel by voice.

### Live info

- **Weather:** now, tomorrow or this week, for home or any city.
- **Money:** currency conversion, crypto prices, stocks and market indexes.
- **F1:** next race, last results, driver and constructor standings, and a spoken heads-up
  15 minutes before every session ("turn on f1 alerts"; skipped if you're away from the PC).
- **Sky:** sunrise, sunset and daylight length; air quality index.
- **Holidays:** next public holiday for your province or state, and countdowns
  ("how many days until christmas").
- **Sports:** "did the senators win", "when do the leafs play next", "nhl scores" (NHL, NBA, NFL, MLB).
- **Calendar:** "what's on my calendar today", "what's my next meeting" from any private iCal link
  (Google, Outlook, iCloud); included in the morning briefing.
- **Language:** translate a phrase (result is copied to the clipboard).
- **Morning briefing:** date, weather, next F1 race and note count in one go.
- **News:** live world headlines narrated by the AI.

### Time and productivity

- Timers, stopwatch with laps, and reminders: "remind me to stretch in 20 minutes".
  "Pause the timer", "add 5 minutes to the timer".
- Clock-time reminders and alarms: "remind me at 5:30 pm to call mom",
  "wake me up at 6:30 tomorrow".
- Voice notes: "note that…", "read my notes", "clear my notes".
- Personal memory: "remember my locker code is 4512" → "what's my locker code"
  (stored locally, answered without the AI).
- Rain nowcast: "will it rain in the next hour", "when will the rain stop".
- Forgiving wake word: "Jervis", "Javis" and other common mishearings still wake it.
- Focus sessions: "start a pomodoro" (25 min focus + break, long break every 4th).
- Scheduled commands: "every weekday at 8 do good morning", "at 11 pm run goodnight",
  "what's scheduled". Any voice command works; they wait while a game is running.
- Screen time: "what did I do today", "how long have I been on discord this week"
  (app names and minutes only, stored on this PC).
- Everyday math: "what's 15% of 80", "tip on 120 split between 4 people".
- "When is mother's day", "how many days until my birthday" (from saved facts), moon phase,
  uptime, "is discord running", "open my last screenshot".
- Quick maths, unit conversion, definitions, Wikipedia summaries, clipboard read-out.
- "Summarize my clipboard" / "explain what I copied": the local AI reads it for you.
- Deadlines from Brightspace: "what's due this week", in the morning briefing, and a spoken
  heads-up 24 hours before each one.
- Networking study: exact subnet maths ("subnet mask for a /27", "network address of
  10.1.2.77/20"), binary/hex conversion, and a spoken subnetting quiz.

### System

- Screenshots, named and saved to any folder.
- Brightness on every monitor, dark/light mode, night light.
- Window minimise/maximise/close, lock, sleep, hibernate.
- Shutdown and restart with a 10-second countdown you can cancel by saying "abort".
- System status, internet check, local and public IP; "tell me when the internet's back".
- Network tools: "trace route to google.com", "dns lookup github.com", "is port 443 open on …",
  and "who's on my network" (every device on your Wi-Fi with its name and maker).
- Internet speed test, ping/jitter/packet loss with a gaming verdict, free space on every drive.
- "Move this window to the other monitor", "snap window left".
- **"Clip that"** while gaming saves the last 30 seconds (Windows Game Bar background
  recording) and confirms the clip by game name. "Screenshot the game", "start/stop recording".
- "Goodnight": pauses music, tells you your alarm and tomorrow's weather, locks the PC.
- "Turn off my monitors".
- "Type [text]" into any window (spoken punctuation), "press enter", "open my latest download",
  "start jarvis with windows".
- "What's using my CPU / RAM": the top apps, grouped (all of Chrome counts as one).
- Party mode: follow-up listening switches off automatically during Discord calls.
- "Check for updates": apps with updates (winget), installed only after you say yes;
  Python is always skipped.
- "Switch to my headphones" / "use the speakers": output device by name.

### AI fallback

Anything that isn't a command is answered in character by **Ollama (llama3)** running
locally. Factual questions can optionally go to Wolfram|Alpha first if you add a free key.

The complete phrase list is in [`docs/JARVIS_COMMANDS.txt`](docs/JARVIS_COMMANDS.txt).

## Command Center

Say **"show commands"**, or left-click the tray icon, to open the Command Center: a
full-screen HUD with a rotating 3D neural-network globe and a searchable list of every
voice command. It opens only when you ask for it, never on the wake word.

- The globe pulses green while JARVIS is listening and glows amber while it speaks.
- A live activity log shows what was heard, the intent it matched and the reply.
- Search filters nearly 100 commands across 11 modules as you type.
- It opens on a chosen monitor (set in `hud_app.TARGET_MONITOR_IDS`). F11 toggles
  full screen; Esc or "close commands" closes it.

## Architecture

### High-level flow

```mermaid
flowchart TD
    MIC[Microphone] --> VL[voice_listener<br/>wake word + Google STT]
    VL --> IP[intent_parser<br/>text → intent, args]
    IP --> D[handlers/__init__<br/>process_command]
    D --> H[handlers/*<br/>apps · media · info · system · timers · …]
    D -->|no match| AI[ai_handler<br/>Ollama / Wolfram]
    H --> TTS[tts<br/>edge-tts → pygame]
    AI --> TTS
    TTS -.status.-> HB[hud_bridge] -.-> HUD[hud_app<br/>Command Center]
    H -.IPC.-> TA[timer_app]
```

### Main project areas

| Path | Responsibility |
|---|---|
| `jarvis.py` | Entry point: dependency check, crash-session marker, starts tray and listener |
| `voice_listener.py` | Microphone loop, wake word, speech-to-text, follow-up window |
| `intent_parser.py` | Pure function turning recognised text into `(intent, *args)` |
| `handlers/` | One module per feature area; `process_command()` is the single entry point |
| `tts.py` | Speech queue and worker, edge-tts with a cached MP3 store, pyttsx3 fallback |
| `config.py` | All constants: app discovery, sites, modes, playlists, API settings |
| `tray.py` | System tray icon and menu (runs on the main thread) |
| `hud_app.py`, `hud_bridge.py` | Command Center window and its file-based link to JARVIS |
| `timer_app.py` | Stand-alone timer, stopwatch and reminder window |
| `command_catalog.py` | Command list shown in the HUD, with a self-test against the parser |
| `logging_config.py` | Logging, crash reports and unclean-shutdown detection |
| `handlers/diagnostics.py`, `diagnose.py` | Health checks and safe self-repair |

### Free services used

| Service | Used for | Key needed |
|---|---|---|
| faster-whisper (runs locally) | Speech-to-text, lecture transcripts | No (Google only as a fallback if the local model can't load) |
| Microsoft Edge TTS | Neural voice | No |
| Open-Meteo | Weather, geocoding, sunrise/sunset, air quality | No |
| Frankfurter | Currency rates | No |
| CoinGecko | Crypto prices | No |
| Yahoo Finance (unofficial) | Stocks and indexes | No |
| Jolpica | Formula 1 data | No |
| Nager.Date | Public holidays | No |
| ESPN (public site API) | Sports scores and schedules | No |
| Your calendar's iCal link | Calendar (optional) | Private link, no account needed |
| Cloudflare speed test | Internet speed test | No |
| MyMemory | Translation | No |
| ipinfo.io | Home location | No |
| Wolfram\|Alpha | Factual answers (optional) | Free App ID |
| Spotify Web API | Playback and saving songs to playlists (optional) | Free developer app; playback needs Premium |
| Discord RPC | Joining voice channels (optional) | Free developer app |
| IEEE OUI list | Device makers in "who's on my network" (downloaded once) | No |

## Installation

### Requirements

- Windows 10 or 11 with a microphone.
- Python **3.10** exactly; newer versions break several audio dependencies.
- [Ollama](https://ollama.com) for the AI fallback.
- Optional: [SoundSwitch](https://soundswitch.aaflalo.me/) for "switch audio".

### Windows — PowerShell

```powershell
git clone https://github.com/Th3LostOne/JARVIS.git
cd JARVIS

# Install dependencies (or run setup.bat / installer.py)
py -3.10 -m pip install speechrecognition pyaudio pyttsx3 edge-tts pygame pystray pillow `
    requests psutil "numpy<2.0" pycaw screen-brightness-control pyperclip `
    spotipy shazamio pyaudiowpatch pypresence

# AI model
ollama pull llama3
```

`numpy` must stay below 2.0: the PyTorch build used for vocal removal crashes on numpy 2.
If PyAudio fails to install, run `py -3.10 -m pip install pipwin` then
`py -3.10 -m pipwin install pyaudio`.

### Optional keys

Optional integrations read their keys from `local_secrets.py`, which is gitignored and
never committed. Create it in the project folder:

```python
SPOTIFY_CLIENT_ID     = ""   # developer.spotify.com — for "add this to my playlist"
SPOTIFY_CLIENT_SECRET = ""
DISCORD_CLIENT_ID     = ""   # discord.com/developers — for joining voice channels
DISCORD_CLIENT_SECRET = ""
WOLFRAM_APP_ID        = ""   # developer.wolframalpha.com — factual answers
CALENDAR_ICS_URL      = ""   # your calendar's private iCal link(s), space-separated
BRIGHTSPACE_ICS_URL   = ""   # Brightspace → Calendar → Subscribe — for "what's due"
```

Environment variables with the same names override the file. Everything else works
without any keys.

### First launch

1. Double-click `START_JARVIS.bat`. A **J** icon appears in the system tray.
2. Say **"Jarvis, what time is it?"** to check the microphone and voice.
3. Say **"show commands"** to browse everything JARVIS can do.
4. Optionally say **"set up spotify"** to authorise playlist saving.
5. Say **"run diagnostics"** to confirm every subsystem is healthy.

For a console with live logs, run `py -3.10 jarvis.py` instead.

## System tray

Right-click the **J** icon:

| Item | Action |
|---|---|
| Status / System Info | Speaks status, CPU and RAM |
| Screenshot / Lock Screen | Quick actions |
| Open Downloads / Desktop / Notes | Opens the folder or notes file |
| View Log | Opens `jarvis.log` |
| Restart Ollama | Restarts the local AI server |
| Run Diagnostics | Full health check with a spoken summary |
| Open Crash Reports | Opens the `crash_reports` folder |
| Command Center | Opens the HUD (also the left-click action) |
| Restart JARVIS / Quit JARVIS | Reloads or exits cleanly |

## Diagnostics and troubleshooting

- **"Run diagnostics"** (or "something's wrong", "health check") runs about 40 checks:
  packages, microphone, speakers, voice engine, Ollama with a live answer test, internet,
  every web API, Spotify and Discord, app discovery, background threads, stuck states,
  CPU, RAM, disk, crash history and a routing test of every documented command. It speaks
  a summary and opens a full report from `diagnostics/`.
- **"Repair jarvis"** runs the same checks, then applies safe fixes: unmute speakers,
  start Ollama, re-initialise audio, reset the voice engine, clear stuck flags.
- **JARVIS won't start?** Double-click `DIAGNOSE_JARVIS.bat`. It loads each module in
  turn and names the exact file and line that fails.
- **Crashes** in any thread are saved with a full traceback to `crash_reports/`. If
  JARVIS didn't shut down cleanly, it tells you on the next start.

## Development

### Project conventions

- Python 3.10 only; imports are strictly one-way (see `CLAUDE.md` for the chain).
- Intent matching is whole-word. Power intents must match the whole phrase, so
  "shut down discord" can never power off the PC.
- Secrets live only in `local_secrets.py`; `config.py` is committed.
- No `eval()`. Maths uses a hand-written AST evaluator.

### Add a voice command

1. Add a rule in `intent_parser.py` that returns a new intent.
2. Write the handler in the matching `handlers/` module.
3. Dispatch it in `handlers/__init__.py`.
4. List it in `command_catalog.py` and `docs/JARVIS_COMMANDS.txt`.
5. Add a routing case to `tests/test_jarvis.py`, then run the tests:

```powershell
py -3.10 -m unittest discover tests -v
```

The suite needs no microphone, speakers or network. It checks command routing,
the power-safety rules ("shut down discord" must never power off the PC), every
phrase in the Command Center catalog, clock-time parsing and the calculator sandbox.

### Add an app

Add its name to `APP_NAMES` and its install paths to `APP_EXTRA_CANDIDATES` in
`config.py`. Apps are also found through the Windows uninstall registry and Start Menu.

## Documentation

| Guide | Description |
|---|---|
| [`docs/JARVIS_COMMANDS.txt`](docs/JARVIS_COMMANDS.txt) | Every voice command, grouped by feature |
| [`CLAUDE.md`](CLAUDE.md) | Architecture, file map and coding conventions |

---

<p align="center">
  <strong>J.A.R.V.I.S — LINKS Mark II</strong><br>
  <sub>Just A Rather Very Intelligent System, for Windows.</sub>
</p>
