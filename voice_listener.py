"""Voice recognition loop and conversational mode."""
import re
import time
import logging
import threading

import speech_recognition as sr

from config import WAKE_WORD, WAKE_ALIASES, ECHO_GUARD, CONVO_TIMEOUT, _INTERRUPT_PHRASES, _ABORT_SHUTDOWN_PHRASES, _DISMISS_PHRASES
from tts import speak, _stop_tts, _tts_queue, _init_pygame_mixer, _precache_quips
from handlers import process_command
import state
import hud_bridge
import stt

log = logging.getLogger("JARVIS")

_listening = None


def _set_listening(on: bool) -> None:
    """Tell the Command Center whether JARVIS is waiting for a command (it pulses).
    Not the passive wake-word wait — only after "Jarvis", in the follow-up
    window, or while waiting for a correction."""
    global _listening
    if on != _listening:
        _listening = on
        hud_bridge.publish(listening=on)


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
    return (text[:m.start()] + " " + text[m.end():]).strip(" ,.?!")


def listen_loop() -> None:
    log.info("Voice listener thread started.")
    stt.load_async()                  # loads while the mic is set up and calibrated
    recognizer = sr.Recognizer()
    recognizer.dynamic_energy_threshold = True
    recognizer.pause_threshold          = 0.8   # silence that ends a phrase; was 1.2 (slow)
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
        stt.wait_ready(60)            # "Online." only once it can actually understand you
        log.info(f"✅  Listening for '{WAKE_WORD.upper()}' (speech: {stt.engine()})")
        speak("Online.")
        _tts_queue.join()
        state.start_startup_window()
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

                _set_listening(bool(in_convo and not still_speaking))
                listen_timeout = remaining if in_convo else None
                audio = recognizer.listen(source, timeout=listen_timeout, phrase_time_limit=12)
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
                if (state.jarvis_speaking or state.ai_processing
                        or time.time() - state.jarvis_spoke_time < ECHO_GUARD):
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
                    continue

                # ── Re-check convo state after recognition delay ───────────────
                with state.convo_lock:
                    in_convo = state.convo_active and time.time() < state.convo_expires

                if in_convo:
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
                        log.info(f"⚡ Command (in convo): {command}")
                        with state.convo_lock:
                            state.convo_expires = time.time() + CONVO_TIMEOUT
                        threading.Thread(
                            target=process_command, args=(command,), daemon=True
                        ).start()
                        continue

                    if _said_any(text, _INTERRUPT_PHRASES):
                        log.info(f"\U0001f6d1 Interrupt (follow-up): '{text}' — ending convo.")
                        _stop_tts()
                        state.convo_end()
                        speak("Understood.")
                        continue

                    log.info(f"⚡ Follow-up: {text}")
                    with state.convo_lock:
                        state.convo_expires = time.time() + CONVO_TIMEOUT
                    threading.Thread(
                        target=process_command, args=(text,), daemon=True
                    ).start()

                elif state.startup_mode and not state.party_mode:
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
                    log.info(f"⚡ Command: {command}")
                    threading.Thread(
                        target=process_command, args=(command,), daemon=True
                    ).start()

            except sr.WaitTimeoutError:
                _set_listening(False)
                if state.convo_active:
                    if not state.jarvis_speaking:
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
