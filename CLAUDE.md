# JARVIS — LINKS Mark II

Personal Windows voice assistant. Wake word → intent → handler.
Run with: `py -3.10 jarvis.py`

---

## Tech Stack

- **Language:** Python 3.10 (hard requirement — no 3.11+)
- **Voice input:** `speechrecognition` (mic + phrase detection) → `faster-whisper` on the CPU (`stt.py`, `STT_MODEL`); Google STT only if the local model can't load
- **TTS:** `edge-tts` (primary, async) + `pyttsx3` (fallback), played via `pygame`
- **AI:** Ollama running locally (`llama3.1:8b` model — `OLLAMA_MODEL`, `localhost:11434`)
- **System tray:** `pystray` + `Pillow`
- **Media:** `pygame`, `pyaudiowpatch` (WASAPI loopback), `demucs` (vocal removal), Shazamio
- **Spotify:** `spotipy` (OAuth2 PKCE)
- **Discord:** `pypresence` (Rich Presence / voice channel join)
- **System control:** `pycaw` (volume), `screen-brightness-control` (DDC/CI brightness), `pyperclip`; `nircmd` is only a fallback
- **Offline voices:** `sherpa-onnx==1.13.8` (pinned: 2.x can't phonemize) running Kokoro ("George") / Piper ("Alan")
- **Free web APIs (no key):** Epic free games (unofficial), CheapShark + Steam prices, TVmaze, LRCLIB, AlQuran Cloud, CISA KEV, NVD, ntfy, Open-Meteo, Frankfurter, CoinGecko, Yahoo Finance (unofficial), Jolpica F1, MyMemory, ipinfo.io
- **Optional keyed API:** Wolfram|Alpha (`WOLFRAM_APP_ID`) — factual questions before Ollama;
  TMDB movies (`TMDB_API_KEY`, attribution text required);
  Transit app / Google Routes (`TRANSIT_API_KEY`, `GOOGLE_MAPS_API_KEY`, `BUS_HOME`) — bus times
- **Documents:** `pypdf` (PDF text for "summarise"); Word/PowerPoint are read from their XML, no package
- **Deps note:** `numpy<2.0` required — PyTorch 2.2.2 crashes on numpy 2.x

---

## File Tree

```
Jarvis/
│
# ── Entry & Wiring ──────────────────────────────────────────────────────────
├── jarvis.py              # Entry point: dep check, start tray + listener
├── tray.py                # pystray icon, menu callbacks (must run on main thread)
├── voice_listener.py      # listen_loop(): mic → stt.transcribe() → process_command()
├── stt.py                 # local speech-to-text (faster-whisper); output shaped like Google's (lowercase, no punctuation)
│
# ── Core Infrastructure ──────────────────────────────────────────────────────
├── logging_config.py      # Logging setup, HourlyClearHandler, _NO_WINDOW, log=
├── config.py              # ALL constants: APP_MAP, SEQUENCES, SITE_MAP, paths
├── local_secrets.py       # Spotify/Discord client IDs + secrets (gitignored; env vars override)
├── state.py               # Shared mutable globals (convo, speaking flags, shutdown_flag)
├── offline_voice.py       # George/Alan voices on this PC: install() (SHA-256 checked), make(text) → WAV, choice()
├── tts.py                 # speak(), _stop_tts(), TTS worker thread, quip lists, cache
├── intent_parser.py       # parse_intent(text) → (intent, *args) — pure function
├── hud_bridge.py          # JARVIS ↔ Command Center IPC: open/close HUD, publish live status
├── ducking.py             # lower other apps' volume while JARVIS speaks; crash-safe journal
├── command_catalog.py     # Voice-command list shown in the HUD (data + selftest vs parser)
├── command_usage.py       # ★ FREQUENT: use counts per catalog phrase (never the words said); HUD reads it
├── presence.py             # Auto party mode: polls live microphone audio sessions (pycaw) for
│                            # Discord; in a call every command needs the wake word, no follow-ups
├── game_watch.py          # Detects a running game (GAME_PROCS / Steam RunningAppID): holds
│                          #   reminders + alerts, iRacing → race setup + telemetry
├── modes.py               # all_modes() = SEQUENCES + voice-made modes (custom_modes.json)
│
# ── Command Handlers ─────────────────────────────────────────────────────────
├── handlers/
│   ├── __init__.py        # process_command() dispatcher — sole public API of package
│   ├── ai_handler.py      # ask_ai(), _ensure_ollama(), Ollama HTTP client
│   ├── apps.py            # open/close apps, sequences, web search, folders
│   ├── media.py           # Spotify, volume (pycaw), Shazam, Demucs OST
│   ├── discord_voice.py   # "join X on discord": RPC (pypresence), OAuth token, fuzzy channel match
│   ├── system.py          # shutdown/restart/sleep, screenshot, brightness, theme, etc.
│   ├── hud.py             # "show commands" / "close commands" → hud_bridge
│   ├── diagnostics.py     # "run diagnostics" / "repair jarvis": ~40 checks, report, safe fixes
│   ├── prayer.py          # prayer times calculated locally (sun angles, PRAYER_METHOD/PRAYER_ASR) + athan
│   │                      #   reminders ("prayer-watch" thread, .prayer_alerts.json)
│   ├── session.py         # "where did I leave off": session-watch thread saves open apps + recent docs
│   │                      #   (session.json → last_session.json on a new boot / 3 h gap); yes = reopen
│   ├── deals.py           # Epic free games, "is X on sale", sale watch list ("deal-watch" thread, game_sales.json)
│   ├── lookups.py         # service status pages, next episode (TVmaze), movies (TMDB), security holes (KEV/NVD)
│   ├── quran.py           # verses by surah/ayah, verse of the day (AlQuran Cloud; read verbatim, never via the AI)
│   ├── lyrics.py          # synced lyrics card following Spotify ("lyrics" thread, LRCLIB)
│   ├── phone.py           # reminders to the phone via ntfy: push(kind, title, text); opt-in, random topic
│   ├── voice.py           # "use the George voice", "let me hear the voices"
│   ├── packages.py        # "track my package": tracking number (said / clipboard) → carrier page (packages.json)
│   ├── info.py            # live info via free APIs: weather, currency, crypto, stocks,
│   │                      #   F1 data, translate, morning briefing
│   ├── timers.py          # timer, stopwatch, reminder (IPC to timer_app.py via JSON)
│   ├── routines.py        # multi-step routines ("goodnight"); lazy-imports other handlers
│   ├── agenda.py          # calendar from private iCal links (CALENDAR_ICS_URL), used by briefing;
│   │                      #   deadlines (BRIGHTSPACE_ICS_URL) + 24 h alerts (deadline-watch thread)
│   ├── transit.py         # bus times: Transit app API → Google Routes API → Google Maps in browser;
│   │                      #   "show me the bus times" = HUD bus board, refreshed in place ("bus-board" thread);
│   │                      #   leave alerts use each stop's own walk (walk_seconds), "this bus" = _last_shown
│   ├── whatsapp.py        # WhatsApp Desktop: saved number → whatsapp://send; else search WhatsApp's own
│   │                      #   chats via UI Automation, verify the chat header; sent only on "send it"
│   ├── discord_msg.py     # Discord DMs/channels via the app's Ctrl+K switcher; draft, sent only on "send it"
│   ├── inbox.py           # "any new messages": Discord/WhatsApp toasts from wpndatabase.db (read-only),
│   │                      #   message-watch thread buffers them in memory only; text never logged;
│   │                      #   after "send it", announces the recipient's reply (await_reply, 3 h)
│   ├── morse.py           # "translate X to morse" / "decode dot dash…" → morse_app.py window + beeps
│   ├── memory.py          # personal facts ("remember my X is Y"); recall hooked into the AI fallback
│   ├── racing.py          # race setup/restore (RACE_* in config) + live iRacing info (pyirsdk)
│   ├── study.py           # subnet maths, binary/hex, spoken subnetting quiz (state.quiz)
│   ├── updates.py         # winget app updates; installs only after "yes" (state.pending_action)
│   ├── clipboard.py       # clipboard history (clipboard-watch thread, memory only, honours exclude flags)
│   ├── screen.py          # Windows OCR of window/screen; Brave tab URL (UIA) → page/captions → AI summary
│   ├── layouts.py         # save/restore window placements; auto-applied when a same-named mode opens
│   ├── notes.py           # note/read/clear notes (plain text file)
│   ├── lecture.py         # record PC audio (WASAPI loopback) or mic → local Whisper transcript + Ollama
│   │                      #   notes → LECTURE_DIR (Documents\JARVIS Lectures); "stop recording" ends it
│   ├── dictation.py       # dictation mode: voice_listener._dictate types phrases (stt raw=True) until "stop dictation"
│   ├── scheduler.py       # "every weekday at 8 do <command>": schedules.json + schedule-watch thread
│   ├── network.py         # traceroute, DNS, port check, LAN scan (ping sweep + arp + IEEE OUI), internet-back watch
│   ├── downloads.py       # Steam (appmanifest StateFlags) + browser (.crdownload) download status / finish alert
│   ├── screentime.py      # screen-time thread: foreground process every 5 s, idle/locked not counted
│   ├── files.py           # "find my X" (names in FILE_SEARCH_DIRS) + summarise PDF/Word/PowerPoint/text via Ollama
│   └── misc.py            # math, unit convert, define, Wikipedia, news, jokes, random
│
# ── Companion App ────────────────────────────────────────────────────────────
├── timer_app.py           # Standalone tkinter timer UI; IPC via JSON queues
├── morse_app.py           # Morse pop-out window (standalone tkinter; request file .morse_request.json)
├── morse_code.py          # pure morse encode/decode/spoken-dots/beep timing (no JARVIS imports)
├── hud_app.py             # Command Center: full-screen HUD (neural globe + command list);
│                          #   standalone tkinter, opened by "show commands" / tray left-click
│
# ── Setup & Docs ─────────────────────────────────────────────────────────────
├── diagnose.py            # Standalone diagnostics when JARVIS won't start (DIAGNOSE_JARVIS.bat)
├── installer.py           # One-click pip installer script
├── START_JARVIS.bat        # Launcher: runs py -3.10 jarvis.py via pythonw
├── setup.bat              # First-time setup helper
├── tests/
│   └── test_jarvis.py     # unittest suite: routing, power safety, catalog, clock parsing, calc
├── tools/
│   ├── make_icon.py       # draws assets/jarvis.ico (bold version ≤48 px, detailed above)
│   └── ai_bench.py        # benchmark Ollama models on the real AI prompt (routing, answers, speed)
├── docs/
│   └── JARVIS_COMMANDS.txt # User-facing command reference
├── assets/
│   └── jarvis.ico          # tray, taskbar, window + notification icon (drawn by tools/make_icon.py)
│
├── winfocus.py            # borrow foreground for WhatsApp/Discord typing, then hand focus back
├── paths.py               # DATA_DIR = %LOCALAPPDATA%\JARVIS + data(name), write_atomic(); moves old repo copies once
├── wording.py             # ordinal(), join_and() for spoken sentences
│
# ── User data (in the repo, so OneDrive backs it up) ────────────────────────
├── .jarvis_memory.json    # personal facts (user data, gitignored — don't read)
└── jarvis_notes.txt       # notes
```

Runtime files live in `%LOCALAPPDATA%\JARVIS` (via `paths.data()`), **not** the
OneDrive-synced repo — never build a runtime path from `BASE_DIR`:

```
%LOCALAPPDATA%\JARVIS\
├── .tts_cache/            # MD5-keyed edge-tts MP3 cache (max 300 files)
├── .spotify_token_cache   # Spotify OAuth token (JSON)
├── .discord_token_cache   # Discord OAuth token (JSON)
├── jarvis.log             # Rolling log (cleared hourly by HourlyClearHandler)
├── crash_reports/         # crash_*.txt — every CRITICAL-with-traceback (incl. thread crashes)
├── diagnostics/           # diag_*.txt reports (last 20)
├── .session_active        # present while running; left behind = last exit was a crash
├── .duck_state.json       # apps currently ducked; left behind = restored at next start
├── .timer_*.json, .reminders.json, .hud_*   # IPC (.hud_card.json = info card) with timer_app.py / hud_app.py
├── .game_active           # game_watch heartbeat; timer_app holds reminder pop-ups while it's fresh
├── .held_reminders.json   # reminders that fired mid-game, read out when the game closes
├── app_paths.json         # last scan's APP_MAP — loaded at import so modes work instantly at logon
├── .morse_pid, .morse_request.json   # Morse window single-instance + requests
├── custom_modes.json      # modes made by voice
├── layouts.json           # saved window layouts
├── .bus_alert.json        # the bus leave alert that's set (restored after a restart)
├── bus_chime.wav          # "time to leave" chime, generated once (transit._make_chime)
├── .bus_known.json        # bus routes + headsigns seen (last 20), so they're recognised after a restart
├── .deadline_alerts.json  # deadlines already announced
├── schedules.json         # scheduled commands
├── screen_time.json       # seconds per process per day (no window titles), SCREEN_TIME_DAYS kept
├── .f1_alerts.json        # F1 alerts on/off + sessions already announced
├── .prayer_alerts.json    # prayer reminders on/off, prayers already announced, last home location
├── oui.csv                # IEEE MAC-prefix → manufacturer list (LAN scan), refreshed every 90 days
├── lecture_*.wav          # a recording in progress / awaiting transcription (deleted once transcribed)
├── ai_misses.jsonl        # phrases the parser sent to the AI + what it made of them (AI_MISS_LOG)
├── command_usage.json     # catalog phrase → use count + recent times (Command Center ★ FREQUENT)
├── file_pins.json         # "make that my main resume": name → the file that comes first
├── session.json, last_session.json   # open apps + Recent-folder document shortcuts (session.py)
├── packages.json          # last 10 tracking numbers + carrier (no names/addresses)
├── game_sales.json        # games being watched for a sale
├── kev.json               # CISA's exploited-holes list, kept 3 h
├── phone.json             # phone reminders on/off + the ntfy topic (treat as a password: never log or commit it)
├── focus_log.json         # study rounds finished per day (weekly recap)
├── iracing_stats.json     # last seen iRating/licence per category + race results
├── voice.json, voices/    # chosen voice + downloaded offline voices (~400 MB)
├── athan.mp3, athan_fajr.mp3         # optional, user-supplied athan recordings (prayer.athan_file)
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
paths, wording  ← (nothing)
logging_config  ← paths
config          ← logging_config
state           ← config, logging_config
hud_bridge      ← config, logging_config
ducking         ← config
tts             ← config, state, logging_config, hud_bridge, ducking
command_catalog ← (nothing; selftest() lazily imports intent_parser)
command_usage   ← paths, command_catalog   (hud_app imports it too)
modes           ← config, paths
intent_parser   ← config, modes
presence        ← state, logging_config
handlers/*      ← config, state, tts, logging_config, modes  (never import each other at load;
                  racing.py lazy-imports media/apps helpers inside functions, like routines.py)
game_watch      ← config, state, tts, paths  (lazy: handlers.racing)
handlers/__init__← all handlers, intent_parser, tts, state
stt             ← config, logging_config
voice_listener  ← config, state, tts, handlers, stt
tray            ← config, state, tts, handlers, logging_config
jarvis          ← logging_config, tts, handlers.ai_handler, tray, voice_listener, presence, game_watch
```

---

## Key Conventions

- **`BASE_DIR`** is defined only in `config.py` (`os.path.dirname(os.path.abspath(__file__))`). Import it from there — never use `__file__` inside `handlers/` (wrong directory).
- **Shared state** lives in `state.py`. Write via `state.xxx = value` (module-singleton pattern). Never use `global` across module boundaries.
- **`process_command(text)`** in `handlers/__init__.py` is the single entry point for all voice commands. Call it from anywhere; it's thread-safe.
- **pystray must run on the main thread** — `tray.run(setup=...)` is always the last call in `jarvis.py`.
- **Steam games** are read from every Steam library at `config.py` import (`STEAM_GAMES`, name→appid) and launched via `steam://rungameid/`. `intent_parser.match_steam_game()` is deliberately strict — single words ("monster") must stay Spotify songs.
- **Game Bar** powers "clip that" / game screenshots / recording: hotkeys, then confirm by watching `captures_dir()` for a new file (snapshot diff, not mtimes).
- **Fast start**: `APP_MAP` is filled from `app_paths.json` at import, then refreshed by the `app-scan`
  thread; launches call `wait_for_apps()`. The process stays normal priority until 60 s after "Online."
  (`config.lower_priority`), and `jarvis.py` starts the Whisper load before the other imports.
- **App paths** are resolved at `config.py` import time via `APP_MAP`. To add a new app: add to `APP_NAMES`, add candidate paths to `APP_EXTRA_CANDIDATES`.
- **IPC with timer_app.py** uses JSON files in `%LOCALAPPDATA%\JARVIS` — `config.py` `_TIMER_QUEUE` (commands) / `_TIMER_STATE` (state) / `_TIMER_PID`.
- **TTS caching**: `tts.py` caches edge-tts output by MD5 of the text string in `.tts_cache/`. Quips are pre-cached at startup.
- **Secrets** go in `local_secrets.py` (gitignored), read via `config._secret()`. Never hardcode keys in `config.py` — it's committed. Keys for optional features use `_secret(name, optional=True)` so a missing key doesn't log a warning.
- **Jolpica (F1) returns 403** for fake browser User-Agents — send a plain one (`JARVIS/2.0`), not `INFO_UA`.
- **Intent matching is whole-word**: use `_has_any()` / `_verb_then_app()` in `intent_parser.py`, never bare `"x" in t` for short words (substring matching made "shut down discord" power off the PC). Power intents (`shutdown`/`restart`/`sleep`) must `fullmatch`, and the fuzzy fallback never returns them (`_FUZZY_BLOCKED`: "start" once meant "restart").
- **Tests**: run `py -3.10 -m unittest discover tests` after any parser/handler change. Add a case to `tests/test_jarvis.py` for every new intent (and a `TO_AI` case for phrases it must *not* steal).
- **AI command routing**: phrases the parser misses go to Ollama with the whole `command_catalog` in the system prompt; it may answer `CMD: <catalog phrase>`, which is re-parsed and dispatched. Intents in `ai_handler.ROUTE_BLOCKED` (power, recycle bin, send) are never run this way. The AI also scrubs Marvel role-play from replies (`_strip_lore`).
  `route_plausible()` runs a routed command if it shares a word with what was said
  (sharing only "open"/"show"/"file"/"folder", `_ROUTE_GENERIC`, doesn't count: that opened Downloads for "open folder")
  or if the request had 3+ content words and the intent isn't a known fallback pick (`_ROUTE_SUSPECT`: HUD, card, stop…).
  Routing calls use `OLLAMA_ROUTE_TEMPERATURE`. Benchmark models with phrases that reach the AI
  (`parse_intent(p)[0] == "ai"`), never ones the parser already handles: `py -3.10 tools/ai_bench.py <model>`.
- **Wolfram vs. routed lookups**: Wolfram (`/v1/spoken`, `WOLFRAM_APP_ID`) runs beside Ollama for factual
  questions. A routed command beats it — except `ai_handler.LOOKUP_INTENTS` (web_search, wikipedia, define):
  the AI often turns "how many calories in a banana" into a web search, so Wolfram's answer wins there.
  Wikipedia misses ("who is the prime minister of canada") fall back to Wolfram. `tidy_wolfram` drops the
  "at 1:34 P.M. Eastern Standard Time, Sunday, …" stamp from live values.
- **Reworded commands** (`intent_parser._REWORDS`, run just before fuzzy recovery): fullmatch patterns
  → a catalog phrase that is parsed again, so slots and safety checks stay the normal ones. Add one when
  `ai_misses.jsonl` keeps showing the same `routed` phrase. `tools/ai_bench.py` ROUTE must stay AI-bound;
  phrases that became rules move to the `Reworded` test.
- **Streamed answers**: `ask_ai(..., on_sentence=)` feeds `_SentenceFeed`, which speaks each finished
  sentence while Ollama is still writing (held back while it could be a `CMD:` line; stops at one).
  Not used when the answer belongs on a card (quiet mode / HUD visible). `tts.speak` prefetches the audio
  of text that has to wait its turn, so sentences play back to back.
- **AI-routed follow-ups**: a routed command is recorded in the history as *your words* + `CMD: <phrase>`
  + what was said (`_dispatch(heard=)`, `state.spoken_n`). Recording only the catalog phrase made the AI
  repeat the first sum for every "how about 30 an hour". A `CMD:` that doesn't parse (made-up command)
  is re-asked as a plain question (`invented` in the log). Cut-off phrases ("…c-") never run a guess.
- **Pay maths** (`wage`, `misc.handle_wage`): exact, never the AI; follow-ups ("how about 30 an hour",
  "what's monthly", "how about 35 hours a week") reuse `state.last_wage`. A full new question (amount +
  period) starts again at 40 h/week.
- **Main files** (`files.PINS_FILE` = `file_pins.json` in DATA_DIR, never the repo — it holds personal
  paths): "make that my main resume" pins `last_found`; `find_files` puts the pin first. `pin_key` folds
  cv/résumé into "resume". "open my resume" = find + open in one go.
- **"try again"** (`redo`) reruns `state.last_command`; `handlers._NO_REDO` (ROUTE_BLOCKED + one-shot
  replies) is never stored, so power/send/close/delete can't be rerun this way.
- **Missed-phrase log** (`ai_handler.log_miss` → `ai_misses.jsonl`, `AI_MISS_LOG` to turn off): every
  AI-fallback phrase as `routed` / `refused` / `answered`, with the picked `cmd`. Never store the AI's
  reply. Use it to add parser rules (routed/refused = the parser's gaps), and as real training data.
- **Fine-tuning (future option, not done)**: a LoRA on `llama3.1:8b` trained on a free Google Colab
  GPU — local training on the RX 9070 under Windows is unreliable (4-bit training tools are mostly
  NVIDIA/Linux) and must never share JARVIS's env (torch 2.2.2, numpy<2). Data: catalog phrases +
  paraphrases → `CMD: …`, plus questions that must stay answers, plus `ai_misses.jsonl`. Upload only
  synthetic/command phrases — ask before uploading anything from the log. Export GGUF → Ollama
  Modelfile, must stay ~5 GB VRAM (user's limit; qwen3:14b at 9.6 GB was rejected). Judge it with
  `tools/ai_bench.py` against llama3.1; retrain when commands change.
- **Command Center catalog**: when adding/renaming a voice command, update `command_catalog.py` too (the AI router learns it from there automatically) and run `py -3.10 -c "import command_catalog as c; raise SystemExit(c.selftest())"` — it checks every listed phrase routes to its declared intent.
- **★ FREQUENT** (HUD): `process_command` calls `command_usage.record(intent, text)`, which stores the
  closest catalog phrase for that intent, not the words. Ranking = sum of 0.5^(age/14 days) per use.
  The HUD re-reads `command_usage.json` after each heard command; a renamed catalog phrase just drops out.
- **HUD look**: keep it quiet — accent colour on the category glyph and the picked row only, `LABEL`/`TEXT_DIM`/
  `TEXT_FAINT` for secondary text (`CYAN_DIM` and `LINE*` are for lines, too dark to read), sentence case for
  captions. The globe dims (`CommandCenter.dim`) while a card is up. Both sides write IPC files with
  `paths.write_atomic`, which retries: `os.replace` fails on Windows while the other process is reading the file.
- **HUD full screen** is native (strip WS_CAPTION, SetWindowPos to the monitor rect). Tk 8.6's `-fullscreen` always fills the *primary* monitor. Target monitor = EDID code in `hud_app.TARGET_MONITOR_IDS` (HP = `HPN`/`HWP`).
- **Notification name**: `tray.name_app()` registers `Jarvis.Assistant` → "JARVIS" under
  `HKCU\Software\Classes\AppUserModelId`, before the tray icon exists; without it pop-ups say "Python".
- **Crash handling** lives in `logging_config.py`: `threading.excepthook` + `sys.excepthook` log CRITICAL with traceback → `_CrashReportHandler` writes `crash_reports/`. `recent_problems()` is an in-memory WARNING+ buffer (diagnostics reads that, never `jarvis.log`). Deliberate exits must call `end_session()` first, or the next start reports a crash.
- **Diagnostics**: a new subsystem should add a check to `handlers/diagnostics.py` (and a `rep.fix(...)` only if the repair is safe and reversible). Background threads must be *named* — the runtime check looks them up by name (`listen-watchdog`, `tts-worker`, `discord-presence`, `game-watch`, `deadline-watch`, `clipboard-watch`,
  `schedule-watch`, `f1-watch`, `deal-watch`, `prayer-watch`, `session-watch`, `screen-time`, `message-watch`).
- **Screen-first answers**: handlers answer with `tts.show_or_say(text, card)` — a Command Center card when
  the HUD is visible (or `state.quiet_mode`, which opens it; never while a game runs), else spoken. Card schema
  is in `hud_bridge.show_card` (rows, sections, colours, `{"until": epoch}` live countdowns); display time is
  `card_seconds()` (6–45 s by content). The HUD deletes `.hud_card.json` when a card times out/is dismissed,
  so `card_on_screen()` is reliable. `hud_bridge.update_card(card, seconds)` rewrites the card on screen with the
  same id (redrawn in place, no pop-in) — the bus board refreshes this way (never extending its `BUS_SCREEN_SECONDS`
  unless pinned), then closes the HUD if it was the one that opened it (`hud_bridge.opened_at`). Weather, currency, crypto, stocks, F1, sports, bus, calendar, deadlines,
  long AI answers (`handlers._say_answer`) and the briefing dashboard use it; card `text` is what "read it out" says.
- **Cut-in**: "Jarvis, <command>" while JARVIS speaks/thinks stops it and runs the new command
  (`voice_listener._cut_in`); a bare "Jarvis" stops it and asks "Yes?". Without the wake word a phrase
  cuts in only via `_barge_command`: not an echo of recent speech (`_is_echo` over `state.recent_spoken`),
  ≥2 words, parses to an intent outside `_NO_WAKE_BLOCKED`, not in party mode (`BARGE_IN_NO_WAKE`).
  `state.cut_in()` marks the old command thread superseded: its `speak()` calls are dropped and it must not
  act on a late AI reply (`state.superseded()`). `_stop_tts()` saves the unsaid rest in
  `state.resume_speech` for "carry on".
- **Follow-up window** is judged by when a phrase *started* (`_started_at`), never after transcription. The HUD's
  LISTENING / THINKING comes from `_sync_listening`, run per mic chunk: LISTENING must mean "a phrase without
  Jarvis would be taken now". A command cut off by a pause ("remind me") waits for the rest (`_finish_command`).
- **Dip**: `voice_listener._MicTap` wraps the mic stream; `_BargeDetector` compares each chunk's energy with
  JARVIS's own echo level and calls `tts.dip()` (undipped after 5 s or when the phrase wasn't a command).
  Tune with `BARGE_DIP_RATIO` / `BARGE_DIP_LEVEL` in config.
- **Boot greeting**: the first start after logon (`voice_listener.started_at_logon`: JARVIS started within
  `BOOT_START_MINUTES` of the user's explorer.exe — never boot time, Fast Startup keeps it) says
  `boot_greeting()` and opens a `BOOT_WINDOW` (20 s) no-wake window; otherwise "Online." + `STARTUP_WINDOW`.
  Once per run, so a listener restart doesn't greet again.
- **Command binding** is scoped: `process_command` restores the thread's previous `bind_command()` tag
  when it returns, so a reused thread is never left "superseded" by a later cut-in.
- **Home address** (`home_address`, `memory.handle_home_address`): `HOME_ADDRESS` / `HOME_POSTAL_CODE` from
  `local_secrets.py` (never commit them); a voice-saved "postal code"/"home address" fact wins.
  Only "my/our (home) postal code|address" — "ip address" / "email address" must not match.
- **Claude Code** (`claude_code`, `apps.handle_claude_code`): Windows Terminal `-d BASE_DIR` running the
  full path of `claude.exe`. Bare "open claude" stays the claude.ai site; "cloud code" (STT) counts.
- **Wake word** matching is whole-word over `config.WAKE_ALIASES` (common STT mishearings) via `voice_listener._wake_command()`. It keeps "jarvis" when it's the object ("open jarvis folder", `_OBJECT_AFTER_RX`).
- **Local secrets** (`open_secrets`) opens in Notepad. Script files are never `os.startfile`d: Windows would run them (`files._SCRIPT_EXT`).
- **Discord messages** drive the desktop app (no user-account API; never use a user token — against Discord ToS). Send only if the window title still matches the chat the draft was typed into. `send_pending` dispatches on `pending_message["app"]`.
- **Messaging apps need the foreground**: WhatsApp Desktop (WinUI + WebView2) and Discord ignore UIA `SetValue` and posted key messages while in the background (tested). Wrap typing in `winfocus.borrowed(hwnd)` so focus returns to the user's window/game. A true background path needs `--remote-debugging-port` on those apps, which exposes the logged-in session to any local process — not done without the user's say-so.
- **Reading messages** ("any new messages") uses only the Windows notification database, opened
  `mode=ro`, and only Discord/WhatsApp handlers (incl. Phone Link mirrors). Never read other apps'
  payloads, never write message text to disk or the log. `new_messages` is in `_NO_WAKE_BLOCKED`.
- **Outgoing messages need confirmation**: WhatsApp drafts go to `state.pending_message`; only "send it" sends, and only after the WhatsApp Desktop window (matched by *process*, `WhatsApp.Root.exe` — a WhatsApp Web tab has the same title) is verified to be in the foreground.
- **Autostart** is a logon scheduled task named `JARVIS` (`handlers/system.py`, no admin). Turning it on removes the older Run-key value and Startup-folder `jarvis_startup.vbs`, which Explorer delays. Never keep two entries: that starts two instances.
- **Spotify Smart Shuffle**: the Web API can't enable it (shuffle is true/false only); playback state
  reports `smart_shuffle`. `media._smart_shuffle_on` presses the desktop app's shuffle button (name says the
  next state: "Enable Smart Shuffle for X") inside `winfocus.borrowed` — UIA Invoke is ignored in the
  background (tested). Never in a game. Off = plain shuffle via the API. A "Disable shuffle" button means the
  context has no Smart Shuffle (album/artist): don't press it. Numbered playlists match by `_playlist_key`
  (name + version; bare name → newest).
- **Store apps** (new Outlook, WhatsApp) launch via `shell:AppsFolder\<AUMID>` entries in `APP_SHELL_ALIAS`.
- **Modes** come from `modes.all_modes()`, never `config.SEQUENCES` directly — voice-made modes
  (custom_modes.json) override built-ins of the same name. `modes.RESERVED` names ("dark", "party"…) can't be modes.
- **Games**: `state.game_active` is set by `game_watch`. Non-urgent spoken alerts go through
  `state.say_or_hold(text)` (returns True if held); user-requested answers are spoken normally.
- **Confirmations**: actions that need a spoken yes go in `state.pending_action`; "yes"/"do it"
  parse to `confirm`, which falls through to the AI when nothing is pending. A bare "yes" never
  sends a drafted message — only "send it" does.
- **Clipboard history** never touches disk and skips copies flagged ExcludeClipboardContentFromMonitorProcessing /
  CanIncludeInClipboardHistory=0 (password managers). Keep it that way.
- **Screen capture** (OCR, layouts) sets per-thread per-monitor DPI awareness first; without it rectangles are
  wrong on scaled monitors. Ollama prompts with page text stay under ~8,000 chars (default context).
- **No `eval()`**: `handlers/misc.py` uses a hand-rolled AST evaluator for math; includes DoS guard on exponent size.

---

## Off-Limits Paths

Never read or modify these — they are runtime-generated (in `%LOCALAPPDATA%\JARVIS`):

- `.tts_cache/` — auto-managed MP3 cache
- `.spotify_token_cache` — OAuth tokens (sensitive)
- `.discord_token_cache` — OAuth tokens (sensitive)
- `jarvis.log`, `discord_utils.log` — live logs
- `__pycache__/` — bytecode cache

---

## Currently Installed Apps (APP_NAMES, 40 entries)

`spotify`, `brave`, `chrome`, `edge`, `notepad`, `calculator`, `explorer`,
`task manager`, `paint`, `word`, `excel`, `powerpoint`, `vs code`, `discord`,
`steam`, `vlc`, `league of legends`, `soundswitch`,
`git bash`, `terminal`, `7-zip`, `qbittorrent`,
`iracing`, `assetto corsa`, `rocket league`, `wallpaper engine`, `garage 61`,
`crew chief`, `moza`, `riot client`, `proton vpn`, `steelseries`, `wireshark`,
`vmware`, `packet tracer`, `xampp`, `malwarebytes`, `revo uninstaller`,
`outlook`, `whatsapp`

---

## Round 6 notes (deals, lookups, Quran, lyrics, phone, voices)

- **Parser**: `_ROUND6` is a table of (pattern, → intent) run early in `parse_intent`; all fullmatch. "movie" must be
  said for a movie, "ayah"/"surah"/an al- name for the Quran, so ordinary questions still reach the AI.
- **Phone** (`phone.push`): called from `transit._ring` / `_bus_update`, `agenda._deadline_loop` and `prayer._announce`,
  there *before* the idle check, since being away from the PC is when the phone matters. Not hooked into `state.notify`
  (breaks and other pop-ups would go too). ntfy topics are readable by anyone who knows the name. `phone` is in `ROUTE_BLOCKED`.
- **Prices**: Steam's own price in `HOME_COUNTRY` when the game is on Steam, else CheapShark (US dollars, 25 %+ only,
  because key shops are always a bit off). A watched game is announced once, then dropped.
- **Quran**: translation only. Tk lays right-to-left words out left to right, which scrambles Arabic. Don't add it to a card.
- **AI prompt size**: the model runs with a 4,096-token context. `_command_list` cuts each description to its first part
  (3,557 tokens; the full list was 4,350 and got truncated). A test caps the length. A bigger `num_ctx` costs VRAM (8192: +0.7 GB).
- **Lecture quiz**: questions are kept only if their answer is in the notes; answers are compared locally first, and the AI only
  judges other wordings. A number in the answer must match exactly. While it runs, any phrase that isn't a command is an answer.
- **iRacing ratings/results** come from the sim's own feed (`racing.note_stats`), saved while you drive. iRacing's web API needs an
  OAuth client and new ones are paused (checked 2026-12-22), so older results aren't available.
- **Offline voice** order: chosen voice → edge-tts → `offline_voice.best()` → pyttsx3. Offline audio is never cached or prefetched.
- **Focus nudge**: `_Nudger` runs only in "Focus" rounds (`state.focus_session` stays True in breaks), once per round.

---

## Round 4 notes (lectures, dictation, schedules, network, downloads, screen time, files)

- **Scheduled commands** run through `process_command()` and must not open the follow-up window
  (`scheduler._run` ends it). Held while `state.game_active`; a missed time (PC off) is skipped.
  `schedule`/`dictation` are in `ROUTE_BLOCKED` — the AI router can't create them. Parsed before
  everything else (`_schedule_request`), and `schedule` is a `_TEXT_INTENTS` member so "… and …" stays one command.
- **Dictation** never types JARVIS's own voice (skipped inside `ECHO_GUARD`). A phrase runs as a command only if it
  *starts* with the wake word and parses to a non-`ai` intent — "I told Jarvis…" is typed.
- **Lecture transcription** shares `stt._model` with the listener (CTranslate2 serialises calls), so commands are a
  little slower while a lecture is being transcribed. Loopback delivers no frames during silence — poll
  `get_read_available()`, never block on `read()`. "stop recording" goes to the lecture when one is recording.
- **Prayer reminders** (`handlers/prayer.py`): times are computed offline (PrayTimes.org formulas; the test
  pins Toronto against api.aladhan.com). Spoken, with a pop-up unless a game is running, when a prayer begins (≤10 min late, once per day per prayer),
  optional heads-up `PRAYER_REMIND_BEFORE`; skipped when idle 15 min (not during games: a wheel/controller doesn't count as input), spoken mid-game
  with the music paused (`PRAYER_IN_GAMES`; False = held as "Asr began at …" until the game ends).
  Dhuhr on Friday is spoken as Jumu'ah. `PRAYER_LOCATION` / `PRAYER_OFFSETS` come from `local_secrets.py`
  (the user's city — never commit it): a fixed place, so a VPN can't move the times, and minutes per prayer
  to match the mosque. Mawaqit (where many mosques publish) obfuscates its timetable and its API is
  partner-only — don't scrape or decode it. `PRAYER_PAUSE_MUSIC` (voice toggle stored as `pause_music` in the
  state file) pauses Spotify via `media.pause_music()` — its own window, only if the title shows a track —
  never the global media key, which would also pause a browser video. Name matching is fullmatch over `intent_parser._PRAYER_NAMES` (STT
  spellings) — a bare 3-letter "asr" and names like "aisha" never match. Mishearings that are also ordinary words ("i issue", "asia" = Isha)
  live in `_PRAYER_HEARD` and count only after a prayer-time question ("how long till…"); the STT prompt
  (`stt._PROMPT`) lists the five names so Whisper spells them right in the first place.
- **Athan / Ramadan / Hijri** (`prayer.py`): the athan is a user-supplied file played through the speech
  queue (`tts.play_audio` → `("audio", path, vol)` items, stopped by "stop", never in games). After a prayer
  pause, `media.resume_music` restarts Spotify `PRAYER_RESUME_MINUTES` later only if it's still paused.
  Hijri dates use the tabular (arithmetic) calendar — matches Ramadan 1445–1447 starts; `HIJRI_ADJUST`
  shifts it for moon sighting, and answers say "about … depending on the moon sighting". Ramadan mode
  (`ramadan` in the state file: auto/on/off) adds a suhoor-ending heads-up and iftar wording at Maghrib.
- **Last session** (`session.py`): rotation on a new boot or a >3 h gap, so restarting JARVIS doesn't
  wipe it; an empty snapshot (everything closed at shutdown) never overwrites a real one. Documents are the
  `.lnk` shortcuts in `%APPDATA%\Microsoft\Windows\Recent` (opening the .lnk opens the file).
  Reopening goes through `state.pending_action` kind `reopen`.
- **Bus leave alerts**: "leave for the second 86 that's in 30 minutes" is parsed (`_bus_leave_request`) before
  reminders: the minutes say when the *bus* comes. If the AI routes a garbled phrase to a timer/reminder while a
  route from the last board is in it, `transit.misheard_leave` turns it back into a leave alert. The same function runs *before* the AI
  (`handlers._from_context`) on any "remind me / alert / to leave" phrase about a bus: it rebuilds the command from the parts
  (route, nth, headsign by sound, minutes). Extend that, not the regexes, for new wordings.
  Stop names are matched by `_asked_headsign`, which skips the request's own words (`_LEAVE_WORDS`: "remind me for the"
  sounds like "Riverside") — add new request wordings there too.
  With no recent board it falls back to `_known` (`.bus_known.json`), only when the phrase is clearly about a bus.
  No direction said: `BUS_USUAL` (`local_secrets.py`) is set at once and the other direction suggested; the reply
  ("the other one", its name, "yes") is read by `transit.offer_reply` for 2 minutes.
  "remind me at 950 instead" (`transit.move_request`, only while an alert is set) stores `leave_at` on the alert;
  `_leave_at` prefers it to the walk time, and `_fresh_time` pulls it earlier if the bus is early.
  `_leave_due` looks at the live time every 15/5/2 min (`_CHECK_EVERY`; free Transit key: 5 calls/min, 1,500/month),
  (always spoken: Windows may not be showing pop-ups) announces a move of `BUS_CHANGE_MINUTES` against `said` (the time last told), rings (`_ring`: chime + notification +
  voice), then with `told` set keeps looking until the bus is 90 s away; a bus late enough re-arms the ring.
- **Package tracking** (`packages.py`): carrier APIs need business accounts, so it opens the tracking page.
  A bare 10-digit number is only DHL if "DHL" is in the text (else it's a phone number).
- **F1 alerts** are skipped when the PC has been idle 15 min (overnight sessions), and held during games.
- **LAN scan** names makers from the MAC prefix; a "locally administered" MAC (phones with Wi-Fi privacy) has none.
