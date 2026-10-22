# JARVIS — LINKS Mark II

Personal Windows voice assistant. Wake word → intent → handler.
Run with: `py -3.10 jarvis.py`

---

## Tech Stack

- **Language:** Python 3.10 (hard requirement — no 3.11+)
- **Voice input:** `speechrecognition` + Google Speech API
- **TTS:** `edge-tts` (primary, async) + `pyttsx3` (fallback), played via `pygame`
- **AI:** Ollama running locally (`llama3` model, `localhost:11434`)
- **System tray:** `pystray` + `Pillow`
- **Media:** `pygame`, `pyaudiowpatch` (WASAPI loopback), `demucs` (vocal removal), Shazamio
- **Spotify:** `spotipy` (OAuth2 PKCE)
- **Discord:** `pypresence` (Rich Presence / voice channel join)
- **Deps note:** `numpy<2.0` required — PyTorch 2.2.2 crashes on numpy 2.x

---

## File Tree

```
Jarvis/
│
# ── Entry & Wiring ──────────────────────────────────────────────────────────
├── jarvis.py              # Entry point (~68 lines): dep check, start tray + listener
├── tray.py                # pystray icon, menu callbacks (must run on main thread)
├── voice_listener.py      # listen_loop(): mic → Google STT → process_command()
│
# ── Core Infrastructure ──────────────────────────────────────────────────────
├── logging_config.py      # Logging setup, HourlyClearHandler, _NO_WINDOW, log=
├── config.py              # ALL constants: APP_MAP, SEQUENCES, SITE_MAP, paths
├── local_secrets.py       # Spotify/Discord client IDs + secrets (gitignored; env vars override)
├── state.py               # Shared mutable globals (convo, speaking flags, shutdown_flag)
├── tts.py                 # speak(), _stop_tts(), TTS worker thread, quip lists, cache
├── intent_parser.py       # parse_intent(text) → (intent, *args) — pure function
├── presence.py             # Auto party mode: polls Windows mic-usage registry to detect
│                            # live Discord calls, toggles state.party_mode on edge changes
│
# ── Command Handlers ─────────────────────────────────────────────────────────
├── handlers/
│   ├── __init__.py        # process_command() dispatcher — sole public API of package
│   ├── ai_handler.py      # ask_ai(), _ensure_ollama(), Ollama HTTP client
│   ├── apps.py            # open/close apps, sequences, web search, folders
│   ├── media.py           # Spotify, volume, Shazam, Demucs OST, Discord voice
│   ├── system.py          # shutdown/restart/sleep, screenshot, weather, brightness, etc.
│   ├── timers.py          # timer, stopwatch, reminder (IPC to timer_app.py via JSON)
│   ├── notes.py           # note/read/clear notes (plain text file)
│   └── misc.py            # math, unit convert, define, Wikipedia, news, jokes, random
│
# ── Companion App ────────────────────────────────────────────────────────────
├── timer_app.py           # Standalone tkinter timer UI (~903 lines); IPC via JSON queues
│
# ── Setup & Docs ─────────────────────────────────────────────────────────────
├── installer.py           # One-click pip installer script
├── START_JARVIS.bat        # Launcher: runs py -3.10 jarvis.py via pythonw
├── setup.bat              # First-time setup helper
├── docs/
│   └── JARVIS_COMMANDS.txt # User-facing command reference
├── assets/
│   └── jarvis.ico          # Tray icon fallback
│
# ── Runtime-generated (never edit) ──────────────────────────────────────────
├── .tts_cache/            # MD5-keyed edge-tts MP3 cache (max 300 files)
├── .spotify_token_cache   # Spotify OAuth token (JSON)
├── .discord_token_cache   # Discord OAuth token (JSON)
├── jarvis.log             # Rolling log (cleared hourly by HourlyClearHandler)
└── discord_utils.log      # Discord-specific log
```

---

## Entry Points

Read these first when starting a new task:

1. `jarvis.py` — startup sequence
2. `config.py` — all constants and APP_MAP (app discovery runs at import time)
3. `handlers/__init__.py` — full intent→handler dispatch table
4. `intent_parser.py` — all recognised phrases and intent names

---

## Import Dependency Chain (strictly one-way, no cycles)

```
logging_config  ← (nothing)
config          ← logging_config
state           ← config, logging_config
tts             ← config, state, logging_config
intent_parser   ← config
presence        ← state, logging_config
handlers/*      ← config, state, tts, logging_config  (never import each other)
handlers/__init__← all handlers, intent_parser, tts, state
voice_listener  ← config, state, tts, handlers
tray            ← config, state, tts, handlers, logging_config
jarvis          ← logging_config, tts, handlers.ai_handler, tray, voice_listener, presence
```

---

## Key Conventions

- **`BASE_DIR`** is defined only in `config.py` (`os.path.dirname(os.path.abspath(__file__))`). Import it from there — never use `__file__` inside `handlers/` (wrong directory).
- **Shared state** lives in `state.py`. Write via `state.xxx = value` (module-singleton pattern). Never use `global` across module boundaries.
- **`process_command(text)`** in `handlers/__init__.py` is the single entry point for all voice commands. Call it from anywhere; it's thread-safe.
- **pystray must run on the main thread** — `tray.run(setup=...)` is always the last call in `jarvis.py`.
- **App paths** are resolved at `config.py` import time via `APP_MAP`. To add a new app: add to `APP_NAMES`, add candidate paths to `APP_EXTRA_CANDIDATES`.
- **IPC with timer_app.py** uses JSON queue files under `BASE_DIR` — paths defined in `config.py` as `_TIMER_CMD_FILE` / `_TIMER_RESP_FILE`.
- **TTS caching**: `tts.py` caches edge-tts output by MD5 of the text string in `.tts_cache/`. Quips are pre-cached at startup.
- **Secrets** go in `local_secrets.py` (gitignored), read via `config._secret()`. Never hardcode keys in `config.py` — it's committed.
- **Intent matching is whole-word**: use `_has_any()` / `_verb_then_app()` in `intent_parser.py`, never bare `"x" in t` for short words (substring matching made "shut down discord" power off the PC). Power intents (`shutdown`/`restart`/`sleep`) must `fullmatch`.
- **No `eval()`**: `handlers/misc.py` uses a hand-rolled AST evaluator for math; includes DoS guard on exponent size.

---

## Off-Limits Paths

Never read or modify these — they are runtime-generated:

- `.tts_cache/` — auto-managed MP3 cache
- `.spotify_token_cache` — OAuth tokens (sensitive)
- `.discord_token_cache` — OAuth tokens (sensitive)
- `jarvis.log`, `discord_utils.log` — live logs
- `__pycache__/` — bytecode cache

---

## Currently Installed Apps (APP_NAMES, 38 entries)

`spotify`, `brave`, `chrome`, `edge`, `notepad`, `calculator`, `explorer`,
`task manager`, `paint`, `word`, `excel`, `powerpoint`, `vs code`, `discord`,
`steam`, `vlc`, `league of legends`, `soundswitch`,
`git bash`, `terminal`, `7-zip`, `qbittorrent`,
`iracing`, `assetto corsa`, `rocket league`, `wallpaper engine`, `garage 61`,
`crew chief`, `moza`, `riot client`, `proton vpn`, `steelseries`, `wireshark`,
`vmware`, `packet tracer`, `xampp`, `malwarebytes`, `revo uninstaller`
