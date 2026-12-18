---
name: run-jarvis
description: Run, start, stop, restart, test or screenshot JARVIS (the Windows voice assistant in this repo). Drive voice commands without a microphone, check which intent a phrase maps to, launch/stop the tray app, screenshot the timer window or the Command Center HUD and its info cards.
---

# Run JARVIS

JARVIS is a tray app that listens on the mic, so a script can't "click" it. The agent
path is `driver.py`: it calls the same `parse_intent()` / `process_command()` the mic
listener calls, and manages the real tray process. Windows only, Python 3.10.
All paths are relative to the repo root; run every command from there.

## Run (agent path)

```bash
D=.claude/skills/run-jarvis/driver.py

py -3.10 $D parse "night mode" "shut down discord" "shutdown"   # intent only, no side effects
py -3.10 $D say "what time is it" --mute       # real handler, prints "JARVIS: 12:07 AM." instead of speaking
py -3.10 $D say "what is 12 times 7"           # same, spoken aloud; waits for TTS to finish
py -3.10 $D say "set a timer for 2 minutes" --mute
py -3.10 $D shot "Jarvis — Timer" "$TEMP/jarvis-timer.png"     # then Read the PNG
py -3.10 $D say "cancel timer" --mute

py -3.10 $D say "show commands" --mute         # opens the Command Center HUD (full screen)
py -3.10 $D say "what's the weather" --mute    # HUD open → answer becomes a card, not speech
py -3.10 $D shot "JARVIS — Command Center" "$TEMP/jarvis-hud.png"
py -3.10 $D say "close commands" --mute

py -3.10 $D status     # running jarvis.py pids
py -3.10 $D stop       # kill them
py -3.10 $D launch     # start like START_JARVIS.bat (pythonw, detached); exits 1 if already running
```

- **Intent/parser changes** (most edits): use `parse`. It returns quickly and touches nothing.
- **Handler changes**: `say ... --mute`. It is **live**: it opens apps, writes the registry,
  closes windows. Never `say` power phrases (`shutdown`, `restart`, `sleep`): they power
  off the PC after a 10s countdown.
- **Whole-app changes** (tray, listener, startup): `stop` then `launch`. The user usually has
  JARVIS running, so ask before `stop`.
- **Screenshots**: two real windows. The timer app (`timer_app.py`, title `Jarvis — Timer`;
  any timer command opens it) and the Command Center (`hud_app.py`, title
  `JARVIS — Command Center`; `say "show commands"`). Info cards (weather, crypto, bus, F1,
  calendar…) only appear on the HUD, so open it first to screenshot one. `shot` captures one
  window, not the whole desktop. It pops up on the user's screen, so close it again afterwards.

## Test

```bash
py -3.10 -m unittest discover tests                                       # prints OK
py -3.10 -c "import command_catalog as c; raise SystemExit(c.selftest())" # "191 checked, 0 failed"
```

## Run (human path)

Double-click `START_JARVIS.bat`, or `py -3.10 jarvis.py` for a console with live logs.
Tray icon → Quit to stop.

## Gotchas

- `say` runs in a **separate process** from the user's running JARVIS. Timer commands still
  reach the live timer app, and HUD commands/cards reach the live HUD (IPC through JSON
  files in `%LOCALAPPDATA%\JARVIS`; both apps are single-instance). Conversation state, party mode etc. are **not** shared.
- Handlers do `from tts import speak`, so muting has to patch `speak` in every
  `handlers.*` module. The driver does this; a new module that imports `speak` some
  other way would still talk.
- Two JARVIS instances fight over the mic and tray. `launch` refuses if one exists.
  `status` matches any python process whose command line contains `jarvis.py`, both
  `python.exe` (console run) and `pythonw.exe` (bat launcher).
- `shot` needs per-monitor DPI awareness plus the DWM frame bounds. Plain
  `GetWindowRect` crops wrong on scaled displays and lets the desktop bleed in at the edges.
- **Screen-first answers**: while the HUD is visible, `show_or_say()` answers (weather,
  prices, bus, calendar, long AI replies) become a card and print **no** `JARVIS:` line,
  only a log line `🖥 (card) <text>`. Close the HUD if you need the spoken/printed path.
  Silent commands like `close commands` print nothing but the `🎯` line either way.
- Every `say`/`parse` run imports `config`, which scans for apps in the background and logs
  dozens of `✓ appname` lines; filter with `grep "📥\|🎯\|JARVIS:\|🖥"`.
- Don't read `jarvis.log` to check results (CLAUDE.md puts it off-limits). The
  driver's stdout already includes the log lines (`[INFO] 📥 text`, `🎯 intent | args`, `🔊 reply`).

## Troubleshooting

- `[WARNING] ✗ pygame mixer init failed: deadlock detected by _ModuleLock('pygame.mixer')`
  after `say --mute`: the process exits while the TTS init thread is still importing
  pygame. Harmless. Leave out `--mute` if you need audio.
- `No window titled 'Jarvis — Timer'`: the timer app isn't open. Run `say "open timer" --mute`
  first; `shot` retries for 10s. The title uses an em dash (—), not a hyphen.
