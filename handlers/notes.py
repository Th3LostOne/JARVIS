"""Notes handlers."""
import os
import datetime
import logging

from config import NOTES_FILE
from tts import speak

log = logging.getLogger("JARVIS")


def handle_note(note_text: str) -> None:
    if not note_text:
        speak("What should I note?")
        return
    timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    with open(NOTES_FILE, "a", encoding="utf-8") as f:
        f.write(f"[{timestamp}] {note_text}\n")
    speak("Noted.")
    log.info(f"Note saved: {note_text}")


def handle_read_notes() -> None:
    if not os.path.exists(NOTES_FILE):
        speak("No notes saved.")
        return
    with open(NOTES_FILE, "r", encoding="utf-8") as f:
        lines = [l.strip() for l in f.readlines() if l.strip()]
    if not lines:
        speak("No notes.")
        return
    recent = lines[-3:]
    for line in recent:
        speak(line)
    log.info(f"Read {len(recent)} notes.")


def handle_clear_notes() -> None:
    if os.path.exists(NOTES_FILE):
        with open(NOTES_FILE, "w", encoding="utf-8"):
            pass
        speak("Cleared.")
        log.info("Notes file cleared.")
    else:
        speak("No notes to clear.")
