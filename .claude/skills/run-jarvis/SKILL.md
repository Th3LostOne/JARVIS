---
name: run-jarvis
description: Run, start, stop, restart, test or screenshot JARVIS (the Windows voice assistant in this repo). Drive voice commands without a microphone, check which intent a phrase maps to, launch/stop the tray app, screenshot the timer window.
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
- **Screenshots**: the only real window is the timer app (`timer_app.py`, title
  `Jarvis — Timer`); `say "open timer"` or any timer command brings it up. `shot` captures
  that window only, not the whole desktop.

## Run (human path)

Double-click `START_JARVIS.bat`, or `py -3.10 jarvis.py` for a console with live logs.
Tray icon → Quit to stop.

## Gotchas

- `say` runs in a **separate process** from the user's running JARVIS. Timer commands still
  reach the live timer app (IPC through JSON queue files under the repo root, and the
  timer app is single-instance). Conversation state, party mode etc. are **not** shared.
- Handlers do `from tts import speak`, so muting has to patch `speak` in every
  `handlers.*` module. The driver does this; a new module that imports `speak` some
  other way would still talk.
- Two JARVIS instances fight over the mic and tray. `launch` refuses if one exists.
  `status` matches any python process whose command line contains `jarvis.py`, both
  `python.exe` (console run) and `pythonw.exe` (bat launcher).
- `shot` needs per-monitor DPI awareness plus the DWM frame bounds. Plain
  `GetWindowRect` crops wrong on scaled displays and lets the desktop bleed in at the edges.
- Don't read `jarvis.log` to check results (CLAUDE.md puts it off-limits). The
  driver's stdout already includes the log lines (`[INFO] 📥 text`, `🎯 intent | args`, `🔊 reply`).

## Troubleshooting

- `[WARNING] ✗ pygame mixer init failed: deadlock detected by _ModuleLock('pygame.mixer')`
  after `say --mute`: the process exits while the TTS init thread is still importing
  pygame. Harmless. Leave out `--mute` if you need audio.
- `No window titled 'Jarvis — Timer'`: the timer app isn't open. Run `say "open timer" --mute`
  first; `shot` retries for 10s. The title uses an em dash (—), not a hyphen.
