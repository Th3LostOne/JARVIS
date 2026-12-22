"""Voice recognition loop and conversational mode."""
import audioop
import re
import time
import logging
import threading
from collections import deque

import speech_recognition as sr

from config import (WAKE_WORD, WAKE_ALIASES, ECHO_GUARD, CONVO_TIMEOUT, _INTERRUPT_PHRASES,
                    _ABORT_SHUTDOWN_PHRASES, _DISMISS_PHRASES, BARGE_IN_NO_WAKE, BARGE_DIP,
                    BARGE_DIP_RATIO, PHRASE_PAUSE, STARTUP_WINDOW, BOOT_WINDOW,
                    BOOT_START_MINUTES)
import tts
from tts import speak, _stop_tts, _tts_queue, _init_pygame_mixer, _precache_quips
from handlers import process_command
from handlers.ai_handler import ROUTE_BLOCKED
from intent_parser import parse_intent
from wording import ordinal
import state
import hud_bridge
import stt

log = logging.getLogger("JARVIS")

_shown = None            # (listening, thinking) last published
_asked = False           # waiting for the answer to "Yes?" / the rest of a sentence
_greeted = False         # the boot greeting has been said this run


def started_at_logon() -> bool:
    """JARVIS started within BOOT_START_MINUTES of your Explorer shell: the PC was just
    turned on (or you just signed in), not JARVIS restarted mid-day. Explorer, not the
    boot time — Fast Startup keeps the boot time from the last full restart."""
    try:
        import os
        import psutil
        me = psutil.Process(os.getpid())
        user = me.username()
        shells = [p.info["create_time"] for p in psutil.process_iter(["name", "username", "create_time"])
                  if (p.info["name"] or "").lower() == "explorer.exe" and p.info["username"] == user]
        return bool(shells) and 0 <= me.create_time() - min(shells) < BOOT_START_MINUTES * 60
    except Exception as e:
        log.debug(f"Logon check failed: {e}")
        return False


def boot_greeting(now=None) -> str:
    """The fuller hello for the first start after the PC turns on."""
    import datetime
    now = now or datetime.datetime.now()
    h = now.hour
    part = "Good morning" if 5 <= h < 12 else "Good afternoon" if 12 <= h < 17 else "Good evening"
    return (f"{part}. It's {now:%A}, {now:%B} {ordinal(now.day)}. "
            "All systems are online, and I'm listening.")


def _set_listening(on: bool) -> None:
    """JARVIS is waiting for one particular phrase (after "Yes?", a correction)."""
    global _asked
    _asked = on
    _sync_listening()


def _sync_listening() -> None:
    """Tell the Command Center what would happen if you spoke now: LISTENING only when a
    phrase without "Jarvis" would be taken, THINKING while the AI works. Called for every
    mic chunk, because this changes in the middle of a blocking listen()."""
    global _shown
    thinking = bool(state.ai_processing)
    follow_up = (state.convo_active and time.time() < state.convo_expires
                 and not state.jarvis_speaking and not thinking)
    now = (bool(_asked or follow_up), thinking)
    if now != _shown:
        _shown = now
        hud_bridge.publish(listening=now[0], thinking=now[1])


def _started_at(audio, ended: float) -> float:
    """When a phrase began (its recording just ended). The follow-up window and the echo
    guard go by this: judged after recording + transcribing, a sentence begun with seconds
    to spare was silently dropped."""
    try:
        return ended - len(audio.frame_data) / (audio.sample_rate * audio.sample_width)
    except Exception:
        return ended


def _in_follow_up(started: float) -> bool:
    with state.convo_lock:
        return state.convo_active and started < state.convo_expires


def _is_busy(text: str, started: float) -> bool:
    """JARVIS is talking or thinking, or this may be the tail of its own voice."""
    if state.jarvis_speaking or state.ai_processing:
        return True
    return (time.time() - state.jarvis_spoke_time < ECHO_GUARD
            and (started < state.jarvis_spoke_time or _is_echo(text)))


# ── Sentences cut off by a pause: "remind me … to leave for the 86" ──────────
_CUT_OFF_RX = re.compile(
    r"(?:please\s+)?(?:(?:can|could|would)\s+you\s+)?(?:"
    r"remind\s+me(?:\s+(?:to|of|about|when|when\s+to|in|at|that|the))?"
    r"|(?:set|make|create|add|start)(?:\s+me)?(?:\s+(?:an?|the|my))?(?:\s+(?:reminder|timer|alarm|alert))?(?:\s+(?:to|for|at|in))?"
    r"|(?:tell|show|give)\s+me(?:\s+(?:the|when|when\s+to|an?|my|about))?"
    r"|(?:open|play|close|start|search|search\s+for|message)(?:\s+(?:the|my|an?))?"
    r"|(?:shut\s?down|restart|turn\s+(?:on|off))\s+(?:the|my))")
_DANGLING_RX = re.compile(r"\b(?:the|an?|my|for|to|in|at|of)$")


def _cut_off(command: str) -> bool:
    try:
        intent, *args = parse_intent(command)
    except Exception:
        return False
    c = command.strip()
    if _CUT_OFF_RX.fullmatch(c) and (intent == "ai" or _DANGLING_RX.search(c)):
        return True                  # "open the" is close enough to "open timer" to parse
    # "remind me to leave for the": parsed, but with no time and no end
    return (intent == "reminder_at" and args[0] is None
            and bool(_DANGLING_RX.search(c)))


def _finish_command(recognizer, source, command: str) -> str | None:
    """Wait for the rest of a cut-off command instead of running "remind me" on its own and
    ignoring what follows. Asks once if nothing comes. None = nothing to run."""
    asked = False
    for _ in range(4):
        if not _cut_off(command):
            return command
        log.info(f"\u2026 Cut off: '{command}' \u2014 waiting for the rest.")
        try:
            _set_listening(True)
            audio = recognizer.listen(source, timeout=8 if asked else 3, phrase_time_limit=12)
            rest = stt.transcribe(recognizer, audio).lower()
        except sr.UnknownValueError:
            continue
        except sr.WaitTimeoutError:
            if asked:
                break
            asked = True
            _set_listening(False)
            speak(f"I only caught, {command}. What's the rest?")
            _tts_queue.join()
            time.sleep(0.2)
            continue
        finally:
            _set_listening(False)
        log.info(f"\U0001f3a4 (rest) {rest}")
        woke = _wake_command(rest)
        if rest in _DISMISS_PHRASES or rest in _INTERRUPT_PHRASES:
            speak("Okay.")
            return None
        rest = woke or rest
        joined = f"{command} {rest}"
        # said again from the start, or something else instead
        alone = parse_intent(rest)[0] != "ai" or rest.startswith(command)
        command = rest if alone and (rest.startswith(command) or woke or parse_intent(joined)[0] == "ai") else joined
    if _cut_off(command):
        speak("No worries.")
        return None
    return command


def _launch(recognizer, source, command: str, label: str) -> None:
    """Run a command on its own thread, once all of it has been said."""
    command = _finish_command(recognizer, source, command)
    if not command:
        return
    log.info(f"\u26a1 {label}: {command}")
    with state.convo_lock:
        if state.convo_active:
            state.convo_expires = time.time() + CONVO_TIMEOUT
    threading.Thread(target=process_command, args=(command,), daemon=True).start()


def _said_any(text: str, phrases) -> bool:
    """Whole-word match — "no" must not fire on "now"/"know", "stop" not on "stopwatch"."""
    return any(re.search(rf"\b{re.escape(p)}\b", text) for p in phrases)


_WAKE_RX = re.compile(r"\b(?:(?:hey|ok|okay|yo)\s+)?(?:" + "|".join(map(re.escape, WAKE_ALIASES)) + r")\b")


def _wake_command(text: str):
    """None if the wake word (or a common mishearing of it) isn't in text, else the
    rest of the sentence ('' if only the wake word was said)."""
    m = _WAKE_RX.search(text)
    if not m:
        return None
    if m.start() > 0 and _OBJECT_BEFORE_RX.search(text[:m.start()]):
        # "open the file location of jarvis", "repair jarvis": JARVIS is what the command
        # is about, so it stays in the command. A leading "Jarvis, …" is still stripped.
        return _object_text(text)
    if _OBJECT_AFTER_RX.match(text[m.end():]) or (m.start() > 0 and _OPEN_JARVIS_RX.fullmatch(text)):
        return _object_text(text)               # "open jarvis folder" isn't "open folder"
    return " ".join((text[:m.start()] + " " + text[m.end():]).split()).strip(" ,.?!")


def _object_text(text: str) -> str:
    """The command with JARVIS kept in it, spelled "jarvis" however it was heard."""
    return " ".join(_WAKE_RX.sub(lambda m: "jarvis" + ("'s" if m[0].endswith("'s") else ""), text).split()).strip(" ,.?!")


# Words after "jarvis" that make it JARVIS's own folder, not the wake word.
_OBJECT_AFTER_RX = re.compile(r"(?:'?s)?\s+(?:(?:main|project|install(?:ation)?|source)\s+)?(?:folder|directory|repo|files|file\s+location|location)\s*[.?!]?$")
_OPEN_JARVIS_RX = re.compile(r"(?:open|show\s+me|go\s+to)\s+\S+[.?!]?")


# Words that make a following "jarvis" the object of the command, not the wake word.
_OBJECT_BEFORE_RX = re.compile(
    r"\b(?:of|to|for|in|into|from|about|on|repair|restart|reboot|reload|reset|refresh"
    r"|fix|debug|update|close|quit)\s*$")


def _words(text: str) -> list:
    return re.findall(r"[a-z0-9']+", (text or "").lower())


def _is_echo(text: str) -> bool:
    """The mic picking up JARVIS's own voice: most of what was heard is in what
    JARVIS last said (wake word ignored — a reply can say "Jarvis" too)."""
    heard = [w for w in _words(text) if w not in WAKE_ALIASES]
    if not heard:
        return False
    said = set(_words(state._last_spoken))
    for recent in list(state.recent_spoken)[-3:]:
        said.update(_words(recent))
    return sum(w in said for w in heard) / len(heard) >= 0.8


# Never run without the wake word, even when they parse: they act on something
# that isn't on screen (power, sends, closes) or are too easily misheard.
_NO_WAKE_BLOCKED = ROUTE_BLOCKED | {
    "abort", "card", "resume_speech", "quiz", "hud", "quiet_mode", "party_mode",
    "press_key", "type_text", "lock", "monitors_off", "goodnight", "whatsapp",
    "discord_message", "discord_join", "remember_fact", "note", "app_updates",
    "lecture", "net_tool", "find_file",
    "new_messages",          # reads your messages aloud — only when you asked
}


def _barge_command(text: str) -> bool:
    """Talking over JARVIS *without* "Jarvis": cut in only if it's clearly you (not
    JARVIS's own words coming back through the mic) and clearly a command."""
    if not BARGE_IN_NO_WAKE or state.party_mode or _is_echo(text):
        return False
    if len(_words(text)) < 2:
        return False
    try:
        intent = parse_intent(text)[0]
    except Exception:
        return False
    return intent not in _NO_WAKE_BLOCKED


def _dictate(recognizer, audio) -> bool:
    """Dictation mode: type the phrase into the focused window. "Jarvis, <command>"
    still runs the command; "stop dictation" ends it. True if the phrase was handled."""
    from handlers.dictation import is_stop, type_phrase, handle_dictation
    if state.jarvis_speaking or time.time() - state.jarvis_spoke_time < ECHO_GUARD:
        return False                            # JARVIS's own voice — normal handling below
    raw = stt.transcribe(recognizer, audio, raw=True)
    low = stt._clean(raw)
    if is_stop(low):
        log.info(f"\U0001f3a4 {low}")
        threading.Thread(target=handle_dictation, args=(False,), daemon=True).start()
        return True
    # Only a phrase that *starts* with the wake word and is a real command runs —
    # "I told Jarvis about it" is dictation, not a command.
    if _WAKE_RX.match(low):
        command = _wake_command(low)
        if not command:
            return True                         # a bare "Jarvis" isn't typed
        if parse_intent(command)[0] != "ai":
            log.info(f"\u26a1 Command (dictating): {command}")
            threading.Thread(target=process_command, args=(command,), daemon=True).start()
            return True
    type_phrase(raw)
    return True


def _idle_waiting_for_wake() -> bool:
    """Only the wake word can make JARVIS act right now (so a cheap pre-check is enough)."""
    if (state.power_pending or state.startup_mode or state.jarvis_speaking or state.ai_processing
            or time.time() - state.jarvis_spoke_time < ECHO_GUARD):
        return False
    with state.convo_lock:
        return not (state.convo_active and time.time() < state.convo_expires)


def _sounds_like_wake(text: str) -> bool:
    """Lenient on purpose: a miss here means a missed command, a false hit only costs CPU."""
    if _WAKE_RX.search(text):
        return True
    import difflib
    return any(difflib.SequenceMatcher(None, w, "jarvis").ratio() >= 0.6 for w in _words(text) if len(w) >= 4)


def _startup_command(text: str) -> bool:
    """The no-wake-word window right after "Online." only takes a clear command —
    not singing, the TV or someone talking ("what's up" once answered with the IP)."""
    try:
        intent = parse_intent(text)[0]
    except Exception:
        return False
    if intent == "ai" or intent in _NO_WAKE_BLOCKED:
        log.info(f"Startup window: ignoring non-command '{text}' (say 'Jarvis' first).")
        return False
    return True


class _BargeDetector:
    """Hears you over JARVIS's voice by energy alone and dips its volume at once
    (tts.dip); the transcript then decides whether it was a command.
    JARVIS's own echo sets the reference: the 75th-percentile mic energy over the
    last ~2.5 s. You talking = louder than BARGE_DIP_RATIO × that for 3 chunks."""
    WARMUP_S = 0.6        # each answer's first moments train the reference
    HOLD_CHUNKS = 3       # ~0.2 s at 1024-sample chunks / 16 kHz
    UNDIP_AFTER_S = 5.0   # no command came of it → full volume again

    def __init__(self):
        self.hist = deque(maxlen=40)
        self.hot = 0
        self.started = None
        self.fired_at = 0.0
        self.floor = 300.0       # ambient level (set after calibration)

    def feed(self, rms: float) -> None:
        now = time.time()
        if self.fired_at and now - self.fired_at > self.UNDIP_AFTER_S:
            self.fired_at = 0.0
            tts.undip()
        if not (BARGE_DIP and state.jarvis_speaking) or state.party_mode:
            self.hist.clear()
            self.hot, self.started = 0, None
            return
        if self.started is None:
            self.started = now
        self.hist.append(rms)
        if now - self.started < self.WARMUP_S or len(self.hist) < 10 or self.fired_at:
            return
        ref = sorted(list(self.hist)[:-self.HOLD_CHUNKS - 1])
        base = ref[int(len(ref) * 0.75)]
        if rms > max(base * BARGE_DIP_RATIO, self.floor * 1.5):
            self.hot += 1
        else:
            self.hot = 0
        if self.hot >= self.HOLD_CHUNKS:
            self.hot = 0
            self.fired_at = now
            log.debug(f"Barge-in energy {rms:.0f} vs echo {base:.0f} (floor {self.floor:.0f})")
            tts.dip()

    def settle(self) -> None:
        """The phrase was handled without a cut-in — restore the voice."""
        if self.fired_at:
            self.fired_at = 0.0
            tts.undip()


_barge = _BargeDetector()


class _MicTap:
    """Wraps the microphone stream so every chunk's energy reaches _barge."""
    def __init__(self, stream, width: int):
        self._s, self._w = stream, width

    def read(self, size):
        data = self._s.read(size)
        try:
            _sync_listening()
            _barge.feed(audioop.rms(data, self._w))
        except Exception:
            pass
        return data

    def __getattr__(self, name):
        return getattr(self._s, name)


def _cut_in(command: str) -> None:
    """A wake-word command spoken over JARVIS: stop talking/thinking, run it."""
    log.info(f"\u26a1 Cut-in command: {command}")
    state.cut_in()                    # the old command can no longer speak or act
    _stop_tts()
    state.ai_processing = False
    with state.convo_lock:
        if state.convo_active:
            state.convo_expires = time.time() + CONVO_TIMEOUT
    threading.Thread(target=process_command, args=(command,), daemon=True).start()


def _join_tts(timeout: float) -> None:
    """_tts_queue.join() with a time limit."""
    end = time.time() + timeout
    while _tts_queue.unfinished_tasks and time.time() < end:
        time.sleep(0.05)


def listen_loop() -> None:
    log.info("Voice listener thread started.")
    stt.load_async()                  # loads while the mic is set up and calibrated
    recognizer = sr.Recognizer()
    recognizer.dynamic_energy_threshold = True
    recognizer.pause_threshold          = PHRASE_PAUSE   # silence that ends a phrase
    recognizer.non_speaking_duration    = 0.4
    recognizer.energy_threshold         = 300

    mic_list = sr.Microphone.list_microphone_names()
    for i, name in enumerate(mic_list):
        log.info(f"  \U0001f3a4 [{i}] {name}")

    try:
        mic = sr.Microphone()
        default_idx = mic.device_index if mic.device_index is not None else 0
        log.info(
            f"  ➤ Using: [{default_idx}] "
            f"{mic_list[default_idx] if default_idx < len(mic_list) else 'unknown'}"
        )
    except Exception as e:
        log.critical(f"No microphone available: {e}")
        return

    with mic as source:
        for _wait in range(10):
            try:
                import pygame as _pg
                if _pg.mixer.get_init() or _init_pygame_mixer():
                    break
            except Exception:
                pass
            log.info(f"  ⏳ Waiting for audio service... ({_wait+1}/10)")
            time.sleep(1)

        log.info("\U0001f3d9  Calibrating mic...")
        recognizer.adjust_for_ambient_noise(source, duration=1)   # 1 s is plenty; dynamic threshold keeps adapting
        _barge.floor = recognizer.energy_threshold
        source.stream = _MicTap(source.stream, source.SAMPLE_WIDTH)
        stt.wait_ready(60)            # "Online." only once it can actually understand you
        log.info(f"✅  Listening for '{WAKE_WORD.upper()}' (speech: {stt.engine()})")
        global _greeted
        at_logon = not _greeted and started_at_logon()     # a listener restart says just "Online."
        _greeted = True
        if at_logon:
            log.info(f"🌅 First start since logon — {BOOT_WINDOW}-second no-wake-word window")
            speak(boot_greeting())
            _join_tts(8)          # the longer line; still don't let a slow voice service hold up listening
        else:
            speak("Online.")
            _join_tts(4)          # don't let a slow voice service at logon hold up listening
        state.start_startup_window(BOOT_WINDOW if at_logon else STARTUP_WINDOW)
        import config
        _prio = threading.Timer(60, config.lower_priority)
        _prio.daemon = True                     # never keeps JARVIS alive on exit
        _prio.start()
        _precache_quips()

        while True:
            try:
                with state.convo_lock:
                    still_speaking = state.jarvis_speaking
                    in_convo = state.convo_active and (
                        time.time() < state.convo_expires or still_speaking
                    )
                    if in_convo and still_speaking:
                        remaining = CONVO_TIMEOUT
                    elif in_convo:
                        remaining = max(1.0, state.convo_expires - time.time())
                    else:
                        remaining = None

                if not in_convo and state.convo_active:
                    state.convo_end()

                _set_listening(False)          # nothing asked for; the follow-up window shows itself
                listen_timeout = remaining if in_convo else None
                audio = recognizer.listen(source, timeout=listen_timeout, phrase_time_limit=12)
                started = _started_at(audio, time.time())
                if state.dictation and _dictate(recognizer, audio):
                    continue
                if _idle_waiting_for_wake() and not _in_follow_up(started) and not stt.maybe_wake(audio, _sounds_like_wake):
                    continue                    # music, singing, talk in the room: no "Jarvis" in it
                text  = stt.transcribe(recognizer, audio).lower()
                log.info(f"\U0001f3a4 {text}")

                # ── Pending shutdown/restart/sleep: abort needs no wake word ──
                if state.power_pending and _said_any(text, _ABORT_SHUTDOWN_PHRASES):
                    log.info(f"\U0001f6d1 Power action aborted: '{text}'")
                    state.shutdown_flag.set()
                    continue

                # ── Interrupt check ───────────────────────────────────────────
                # Window stays open while JARVIS is speaking, while Ollama is
                # thinking, and for ECHO_GUARD seconds after the last word.
                if _is_busy(text, started):
                    # "Jarvis, <command>" while it talks/thinks → takes over at once.
                    # Needs the wake word: without it the mic can't tell you from
                    # JARVIS's own voice.
                    command = _wake_command(text)
                    if (command and command not in _INTERRUPT_PHRASES
                            and not _is_echo(text)):
                        _cut_in(command)
                        continue
                    if command == "" and not _is_echo(text):
                        # Bare "Jarvis" over its own voice: stop and take a command.
                        log.info("\U0001f6d1 Wake word over speech — listening.")
                        state.cut_in()
                        _stop_tts()
                        state.ai_processing = False
                        time.sleep(0.2)
                        speak("Yes?")
                        _tts_queue.join()
                        try:
                            _set_listening(True)
                            audio2 = recognizer.listen(source, timeout=8, phrase_time_limit=12)
                            _set_listening(False)
                            command = stt.transcribe(recognizer, audio2).lower()
                            log.info(f"\u26a1 Command: {command}")
                            threading.Thread(target=process_command, args=(command,),
                                             daemon=True).start()
                        except (sr.WaitTimeoutError, sr.UnknownValueError):
                            _set_listening(False)
                            speak("No worries.")
                        continue
                    if command is None and _barge_command(text):
                        _cut_in(text)               # no wake word, but clearly a command
                        continue
                    if _said_any(text, _INTERRUPT_PHRASES):
                        log.info(f"\U0001f6d1 Interrupt detected: '{text}'")
                        _stop_tts()
                        state.ai_processing = False
                        time.sleep(0.25)
                        speak("What did you mean?")
                        _tts_queue.join()
                        try:
                            _set_listening(True)
                            audio_fix  = recognizer.listen(source, timeout=8, phrase_time_limit=12)
                            _set_listening(False)
                            correction = stt.transcribe(recognizer, audio_fix).lower()
                            log.info(f"⚡ Correction: {correction}")
                            threading.Thread(
                                target=process_command, args=(correction,), daemon=True
                            ).start()
                        except (sr.WaitTimeoutError, sr.UnknownValueError):
                            speak("No worries.")
                        continue
                    log.info("Echo guard / AI thinking: ignoring non-interrupt input.")
                    _barge.settle()
                    continue

                # ── Re-check convo state after recognition delay ───────────────
                if _in_follow_up(started):
                    if _said_any(text, _DISMISS_PHRASES):
                        state.convo_end()
                        speak("Okay.")
                        continue

                    command = _wake_command(text)
                    if command is not None:
                        if not command:
                            speak("Yes?")
                            try:
                                _set_listening(True)
                                audio2  = recognizer.listen(source, timeout=8, phrase_time_limit=12)
                                _set_listening(False)
                                command = stt.transcribe(recognizer, audio2).lower()
                            except (sr.WaitTimeoutError, sr.UnknownValueError):
                                speak("No worries.")
                                continue
                        _launch(recognizer, source, command, "Command (in convo)")
                        continue

                    if _said_any(text, _INTERRUPT_PHRASES):
                        log.info(f"\U0001f6d1 Interrupt (follow-up): '{text}' — ending convo.")
                        _stop_tts()
                        state.convo_end()
                        speak("Understood.")
                        continue

                    _launch(recognizer, source, text, "Follow-up")

                elif (state.startup_mode and not state.party_mode
                      and _wake_command(text) is None and _startup_command(text)):
                    state.startup_mode = False
                    log.info(f"⚡ Startup command: {text}")
                    threading.Thread(
                        target=process_command, args=(text,), daemon=True
                    ).start()

                elif _wake_command(text) is not None:
                    command = _wake_command(text)
                    if not command:
                        speak("Yes?")
                        try:
                            _set_listening(True)
                            audio2  = recognizer.listen(source, timeout=8, phrase_time_limit=12)
                            _set_listening(False)
                            command = stt.transcribe(recognizer, audio2).lower()
                        except (sr.WaitTimeoutError, sr.UnknownValueError):
                            speak("Didn't catch that.")
                            continue
                    _launch(recognizer, source, command, "Command")

            except sr.WaitTimeoutError:
                _set_listening(False)
                if state.convo_active:
                    # The window restarts when JARVIS stops talking: a wait that began while it
                    # talked can run out with seconds of the window left.
                    if (not state.jarvis_speaking and not state.ai_processing
                            and time.time() >= state.convo_expires):
                        state.convo_end()
                        log.info("Conversation ended: silence timeout.")
            except sr.UnknownValueError:
                pass
            except sr.RequestError as e:
                log.error(f"Speech API error: {e}")
                time.sleep(2)
            except KeyboardInterrupt:
                import sys
                sys.exit(0)
            except Exception as e:
                log.error(f"Listen loop error: {e}", exc_info=True)
                time.sleep(1)
