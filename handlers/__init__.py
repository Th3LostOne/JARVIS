"""Command dispatcher — maps parsed intents to domain handler functions."""
import re
import time
import logging

import threading

from intent_parser import parse_intent, split_compound
from tts import speak, show_or_say, _ai_cancelled, _tts_queue
import state
from config import TMDB_API_KEY

from handlers.apps import (
    handle_restart_app, handle_claude_code,
    handle_open_app, handle_close_app, handle_sequence, handle_multi_sequence,
    handle_close_sequence, handle_mode_edit,
    handle_open_site, handle_web_search, handle_open_folder, handle_open_terminal,
    handle_tab_close_current, handle_tab_close_others, handle_tab_close_named, handle_tab_pop,
    handle_steam_game,
    handle_latest_download,
)
from handlers.media import (
    handle_media, handle_volume, handle_now_playing,
    handle_identify_music, handle_anime_ost, handle_spotify_auth,
    handle_add_to_playlist, handle_spotify_play,
    handle_spotify_control, handle_app_volume,
)
from handlers.system import (
    handle_shutdown, handle_restart_jarvis, handle_restart, handle_sleep, handle_lock,
    handle_screenshot, handle_system_status, handle_battery,
    handle_brightness, handle_theme, handle_open_settings, handle_recycle_bin,
    handle_window, handle_ip_address, handle_internet_check, handle_audio_switch,
    handle_party_mode, handle_abort, handle_night_light, handle_top_processes,
    handle_speed_test, handle_ping_test, handle_storage, handle_window_move,
    handle_clip, handle_open_clips,
    handle_game_capture, handle_monitors_off,
    handle_type_text, handle_press_key, handle_autostart,
    handle_uptime, handle_is_running, handle_open_screenshot,
    handle_read_selection, handle_pin_window, handle_audio_which,
)
from handlers.timers import (
    handle_timer, handle_cancel_timer, handle_reminder, handle_alarm, handle_reminder_at,
    handle_timer_control, handle_focus,
    handle_open_timer_app, handle_list_timers, handle_list_reminders, handle_stopwatch,
    handle_cancel_reminder,
)
from handlers.notes import handle_note, handle_read_notes, handle_clear_notes
from handlers.misc import (
    handle_f1_news, handle_world_news, handle_joke, handle_repeat_last,
    handle_time_in, handle_unit_convert, handle_define, handle_wikipedia,
    handle_random, handle_clipboard_read, handle_calculate, handle_clipboard_ai,
    handle_percent, handle_moon, handle_wage,
)
from handlers.info import (
    handle_weather, handle_weather_web, handle_currency, handle_crypto, handle_stock,
    handle_f1_next, handle_f1_results, handle_f1_standings, handle_translate,
    handle_briefing, handle_sun, handle_air_quality, handle_holiday,
    handle_sports, handle_f1_alerts,
)
from handlers.network import (
    handle_traceroute, handle_dns_lookup, handle_port_check, handle_network_scan, handle_internet_watch,
    handle_open_ports,
)
from handlers.downloads import handle_download_watch, handle_download_status
from handlers.screentime import handle_screen_time
from handlers.files import (handle_find_file, handle_open_found, handle_summarize_file,
                            handle_open_named, handle_pin_file, handle_open_secrets)
from handlers.scheduler import handle_schedule
from handlers.prayer import handle_prayer_times, handle_prayer_alerts, handle_hijri, handle_fasting
from handlers.session import handle_leave_off
from handlers.packages import handle_track_package, handle_forget_packages
from handlers import lecture
from handlers.dictation import handle_dictation
from handlers.ai_handler import (
    ask_ai, ask_wolfram, command_from_reply, ROUTE_BLOCKED, route_plausible, log_miss, LOOKUP_INTENTS,
)
from handlers.hud import handle_hud, handle_card, handle_quiet_mode, handle_resume_speech
from handlers.diagnostics import handle_diagnostics
from handlers.routines import handle_goodnight, handle_daily_recap, handle_weekly_recap
from handlers.deals import handle_free_games, handle_game_sale
from handlers.lookups import handle_service_status, handle_next_episode, handle_movie, handle_security
from handlers.quran import handle_quran
from handlers.lyrics import handle_lyrics
from handlers.phone import handle_phone
from handlers.voice import handle_voice
from handlers.agenda import handle_calendar
from handlers.transit import (
    handle_bus, handle_bus_leave, handle_bus_screen, misheard_leave, leave_alert_set,
    heard_route, shown_route, pointed_when, offer_reply, move_request,
)
from handlers.whatsapp import handle_whatsapp_message, handle_send_pending
from handlers.discord_voice import handle_discord_join
from handlers.racing import handle_race_info, handle_race_setup, handle_race_stats
from handlers.study import (
    handle_subnet, handle_base_convert, handle_quiz, handle_quiz_reply, is_quiz_reply,
)
from handlers.updates import handle_app_updates, handle_confirm
from handlers.agenda import handle_deadlines
from handlers.clipboard import handle_clipboard_history, ordinal
from handlers.inbox import handle_new_messages
from handlers.morse import handle_morse
from handlers.screen import handle_screen_text, handle_summarize_tab
from handlers.layouts import handle_layout, apply_for_mode
from handlers.discord_msg import handle_discord_message, handle_discord_send_pending
from handlers.memory import (
    handle_remember_fact, handle_recall_fact, handle_forget_fact, handle_list_facts,
    recall_from_question, handle_home_address,
)
import hud_bridge
import command_usage

log = logging.getLogger("JARVIS")


_LONG_ANSWER_CHARS = 220


def _is_long(reply: str) -> bool:
    return len(reply) > _LONG_ANSWER_CHARS or len(re.findall(r"[.!?](?:\s|$)", reply)) > 2


def _say_answer(question: str, reply: str) -> None:
    """AI answers: long ones go on the Command Center as a card when it's open
    (every one in quiet mode), short ones are spoken."""
    if not (state.quiet_mode or _is_long(reply)):
        speak(reply)
        return
    q = question.strip()
    card = {"title": "JARVIS", "subtitle": "ANSWER", "body": reply, "text": reply}
    if 0 < len(q) <= 60:
        card["caption"] = f"\u201c{q[0].upper() + q[1:]}\u201d"
    show_or_say(reply, card)


def process_command(text: str) -> None:
    prev = state.bind_command()
    try:
        _process_command(text)
    finally:
        state.release_command(prev)


def _process_command(text: str) -> None:
    _ai_cancelled.clear()
    log.info(f"\U0001f4e5 {text}")
    if is_quiz_reply(text):
        # A subnetting quiz is waiting for an answer — "two fifty five dot…" isn't a command.
        hud_bridge.publish(heard=text, intent="quiz")
        try:
            handle_quiz_reply(text)
        except Exception as e:
            log.error(f"Quiz reply crashed: {e}", exc_info=True)
            state.quiz = None
        state.convo_record(text, None)          # keep the follow-up window open for the next answer
        return
    parts = split_compound(text)
    if parts:
        # "join gaming on discord and open league of legends" — each part runs on
        # its own thread, at the same time; speech still comes out one at a time.
        log.info(f"\U0001f500 Compound: {parts}")
        threads = [threading.Thread(target=process_command, args=(p,), daemon=True,
                                    name=f"compound-{i}") for i, p in enumerate(parts)]
        for th in threads:
            th.start()
        for th in threads:
            th.join(timeout=180)
        state.last_command = text             # "try again" reruns the whole thing
        return
    intent, *args = parse_intent(text)
    if _maybe_about_bus(text, intent, args):
        meant = _from_context(text)
        if meant:
            log.info(f"\U0001f68c {text!r} is about the bus: {meant!r}")
            text = meant
            intent, *args = parse_intent(text)
    if intent == "redo":
        last = state.last_command
        if not last:
            speak("There's nothing to run again yet.")
            return
        log.info(f"\U0001f501 Again: {last!r}")
        process_command(last)
        return
    log.info(f"\U0001f3af {intent} | {args}")
    hud_bridge.publish(heard=text, intent=intent)
    _count_use(intent, text)
    if intent not in _NO_REDO:
        state.last_command = text
    try:
        _dispatch(text, intent, args)
    except Exception as e:
        # Runs on a daemon thread under pythonw — without this a handler crash
        # is silent: no log line, no voice feedback.
        log.error(f"Handler for {intent!r} crashed: {e}", exc_info=True)
        speak("Something went wrong with that one.")


def _maybe_about_bus(text: str, intent: str, args: list) -> bool:
    """The parser had no good answer, or one that a bus alert or board could explain better."""
    t = text.lower()
    return (intent == "ai"
            or (intent == "confirm" and not state.pending_action)
            or (leave_alert_set() and bool(re.search(r"\binstead\b", t)))
            or (intent == "reminder_at" and args[0] is None
                and bool(re.search(r"\bto\s+(?:leave|catch|take)\b", t))))


def _from_context(text: str) -> str | None:
    """Phrases only the last bus board or alert explains, before the AI has to guess (it
    picked an 88 that doesn't exist for "the 16 minute Bunney's Meadow one")."""
    t = text.lower().strip()
    if leave_alert_set() and re.fullmatch(r"(?:cancel|stop|delete|remove|clear|turn\s+off)\s+(?:the\s+|my\s+|that\s+)?"
                                          r"(?:reminder|alert)", t):
        return "cancel the bus alert"
    if leave_alert_set() and re.fullmatch(r"when\s+(?:do|should)\s+i\s+(?:(?:need|have)\s+to\s+)?(?:leave|go)", t):
        return "what's my bus alert"
    picked = move_request(t) or offer_reply(t)
    if picked:
        return picked
    route = shown_route(t)
    return f"show me the {route} times" if route else pointed_when(t) or misheard_leave(t)


# Never rerun by "try again": power, deletes, sends, closes (ROUTE_BLOCKED), questions
# (the AI would only say the same), and replies that only make sense once.
_NO_REDO = ROUTE_BLOCKED | {"redo", "repeat_last", "abort", "resume_speech", "quiz", "card", "hud"}


def _count_use(intent: str, text: str) -> None:
    """Command Center ★ FREQUENT list: count the catalog command this was (never the words)."""
    try:
        command_usage.record(intent, text)
    except Exception as e:
        log.debug(f"Usage count failed: {e}")


def _is_play(intent: str, args: list) -> bool:
    """A command that starts a game or a game/watch mode — refused during focus mode."""
    from config import FOCUS_BLOCKED_APPS, FOCUS_BLOCKED_MODES
    if intent == "steam_game":
        return True
    if intent == "open_app":
        return str(args[0]).lower() in FOCUS_BLOCKED_APPS
    if intent == "sequence":
        return args[0] in FOCUS_BLOCKED_MODES
    if intent == "multi_sequence":
        return any(m in FOCUS_BLOCKED_MODES for m in args[0])
    return False


def _dispatch(text: str, intent: str, args: list, heard: str | None = None) -> None:
    """heard: what was actually said, when the AI turned it into `text` (a catalog phrase)."""
    spoken_before = state.spoken_n
    if intent == "movie" and args[0] != "playing" and heard is None and not TMDB_API_KEY:
        intent, args = "ai", [text]           # no key: the AI knows most films (not what's in theatres)
    if state.focus_session and _is_play(intent, args):
        log.info(f"Focus mode: refused {intent} {args}")
        speak("Focus mode's on, so that's a no. Study first, or say stop focus.")
        return
    if   intent == "abort":
        state.pending_action = None
        handle_abort()
        if state.pending_message:
            # "cancel" after "Say send it, or cancel" — delete the draft, don't just go quiet.
            if state.pending_message.get("app") == "discord":
                handle_discord_send_pending(False)
            else:
                handle_send_pending(False)
    elif intent == "open_app":        handle_open_app(args[0], args[1])
    elif intent == "close_app":       handle_close_app(args[0])
    elif intent == "restart_app":     handle_restart_app(args[0])
    elif intent == "sequence":
        handle_sequence(args[0])
        if args[0] == "racing mode":
            handle_race_setup(True)
        apply_for_mode(args[0])               # a saved layout with the mode's name, if any
    elif intent == "close_sequence":
        handle_close_sequence(args[0])
        if args[0] == "racing mode":
            handle_race_setup(False)
    elif intent == "mode_edit":       handle_mode_edit(args[0], args[1], args[2])
    elif intent == "race_info":       handle_race_info(args[0])
    elif intent == "race_stats":      handle_race_stats(args[0])
    elif intent == "free_games":      handle_free_games()
    elif intent == "game_sale":       handle_game_sale(args[0], args[1])
    elif intent == "service_status":  handle_service_status(args[0])
    elif intent == "next_episode":    handle_next_episode(args[0])
    elif intent == "movie":           handle_movie(args[0], args[1])
    elif intent == "security":        handle_security(args[0], args[1])
    elif intent == "quran":           handle_quran(*args)
    elif intent == "lyrics":          handle_lyrics(args[0])
    elif intent == "phone":           handle_phone(args[0])
    elif intent == "weekly_recap":    handle_weekly_recap()
    elif intent == "voice":           handle_voice(args[0])
    elif intent == "subnet":          handle_subnet(args[0], args[1])
    elif intent == "base_convert":    handle_base_convert(args[0], args[1])
    elif intent == "quiz":            handle_quiz(args[0], args[1])
    elif intent == "app_updates":     handle_app_updates(args[0])
    elif intent == "deadlines":       handle_deadlines(args[0])
    elif intent == "audio_which":     handle_audio_which()
    elif intent == "morse":           handle_morse(args[0], args[1] if len(args) > 1 else None)
    elif intent == "new_messages":    handle_new_messages(args[0] if args else None)
    elif intent == "clip_history":    handle_clipboard_history(args[0], ordinal(str(args[1])))
    elif intent == "screen_text":     handle_screen_text(args[0], args[1])
    elif intent == "summarize_tab":   handle_summarize_tab(args[0])
    elif intent == "layout":          handle_layout(args[0], args[1])
    elif intent == "confirm":
        # "yes" / "do it" answers a waiting action (never a drafted message — only
        # "send it" sends). Otherwise it's conversation: the AI may have asked something.
        if not handle_confirm(args[0]):
            _dispatch(text, "ai", [text])
            return
    elif intent == "multi_sequence":
        handle_multi_sequence(args[0])
        for name in args[0]:
            apply_for_mode(name)
    elif intent == "open_site":       handle_open_site(args[0], args[1])
    elif intent == "web_search":      handle_web_search(args[0], args[1] if len(args) > 1 else None)
    elif intent == "open_folder":     handle_open_folder(args[0])
    elif intent == "open_terminal":   handle_open_terminal(args[0], args[1])

    elif intent == "media":           handle_media(args[0])
    elif intent == "volume":          handle_volume(args[0], args[1])
    elif intent == "now_playing":     handle_now_playing()
    elif intent == "identify_music":  handle_identify_music()
    elif intent == "anime_ost":       handle_anime_ost()
    elif intent == "spotify_auth":    handle_spotify_auth()
    elif intent == "add_to_playlist": handle_add_to_playlist(args[0] if args else None)
    elif intent == "audio_switch":    handle_audio_switch(args[0] if args else None)
    elif intent == "discord_join":    handle_discord_join(args[0])

    elif intent in ("shutdown", "restart", "sleep") and not re.search(
            r"\b(?:computer|pc|system|machine|laptop|hibernate)\b", text.lower()):
        # "restart", "can you restart", "go to sleep" could mean JARVIS or a game: ask first.
        state.pending_action = {"kind": "power", "data": intent, "at": time.time()}
        verb = {"shutdown": "Shut down", "restart": "Restart", "sleep": "Put to sleep"}[intent]
        speak(f"{verb} the PC? Say yes to confirm.")
    elif intent == "shutdown":        handle_shutdown()
    elif intent == "restart_jarvis":  handle_restart_jarvis()
    elif intent == "restart":         handle_restart()
    elif intent == "sleep":           handle_sleep()
    elif intent == "lock":            handle_lock()
    elif intent == "screenshot":      handle_screenshot(args[0] if args else None,
                                                         args[1] if len(args) > 1 else None)
    elif intent == "weather":         handle_weather(args[0], args[1])
    elif intent == "weather_web":     handle_weather_web()
    elif intent == "system_status":   handle_system_status()
    elif intent == "battery":         handle_battery()
    elif intent == "brightness":      handle_brightness(args[0], args[1] if len(args) > 1 else None)
    elif intent == "theme":           handle_theme(args[0])
    elif intent == "night_light":     handle_night_light(args[0])
    elif intent == "party_mode":      handle_party_mode(args[0])
    elif intent == "open_settings":   handle_open_settings(args[0], args[1])
    elif intent == "recycle_bin":     handle_recycle_bin()
    elif intent == "window":          handle_window(args[0])
    elif intent == "tab_close_current": handle_tab_close_current()
    elif intent == "tab_close_others": handle_tab_close_others()
    elif intent == "tab_close_named":  handle_tab_close_named(args[0])
    elif intent == "tab_pop":          handle_tab_pop()
    elif intent == "ip_address":      handle_ip_address(args[0])
    elif intent == "internet_check":  handle_internet_check()

    elif intent == "timer":           handle_timer(args[0])
    elif intent == "cancel_timer":    handle_cancel_timer()
    elif intent == "reminder":        handle_reminder(args[0], args[1])
    elif intent == "reminder_at":     handle_reminder_at(args[0], args[1])
    elif intent == "alarm":           handle_alarm(args[0])
    elif intent == "sun":             handle_sun(args[0], args[1], args[2])
    elif intent == "air_quality":     handle_air_quality(args[0])
    elif intent == "holiday":         handle_holiday(args[0], args[1])
    elif intent == "spotify_play":    handle_spotify_play(args[0], args[1], args[2])
    elif intent == "spotify_ctl":     handle_spotify_control(args[0])
    elif intent == "app_volume":      handle_app_volume(args[0], args[1], args[2])
    elif intent == "speed_test":      handle_speed_test()
    elif intent == "ping_test":       handle_ping_test()
    elif intent == "storage":         handle_storage()
    elif intent == "window_move":     handle_window_move(args[0])
    elif intent == "clip":            handle_clip()
    elif intent == "open_clips":      handle_open_clips()
    elif intent == "game_capture" and args[0] == "record_stop" and lecture.active():
        lecture.handle_lecture("stop")         # "stop recording" during a lecture recording
    elif intent == "game_capture":    handle_game_capture(args[0])
    elif intent == "lecture":         lecture.handle_lecture(args[0], args[1] or "pc")
    elif intent == "dictation":       handle_dictation(args[0])
    elif intent == "schedule":        handle_schedule(*args)
    elif intent == "net_tool":
        what, a, b = args
        if   what == "trace": handle_traceroute(a)
        elif what == "dns":   handle_dns_lookup(a)
        elif what == "port":  handle_port_check(a, b)
        elif what == "scan":  handle_network_scan()
        elif what == "listening": handle_open_ports()
        else:                 handle_internet_watch()
    elif intent == "downloads":
        handle_download_watch() if args[0] == "watch" else handle_download_status()
    elif intent == "screen_time":     handle_screen_time(args[0], args[1])
    elif intent == "find_file":
        if   args[0] == "find":       handle_find_file(args[1])
        elif args[0] == "open_named": handle_open_named(args[1])
        elif args[0] == "pin":        handle_pin_file(args[1])
        else:                         handle_open_found(args[0])
    elif intent == "summarize_file":  handle_summarize_file(args[0])
    elif intent == "f1_alerts":       handle_f1_alerts(args[0])
    elif intent == "prayer_times":    handle_prayer_times(args[0], args[1])
    elif intent == "prayer_alerts":   handle_prayer_alerts(args[0])
    elif intent == "hijri":           handle_hijri(args[0])
    elif intent == "fasting":         handle_fasting(args[0], args[1])
    elif intent == "leave_off":       handle_leave_off()
    elif intent == "track_package":   handle_track_package(args[0])
    elif intent == "forget_packages": handle_forget_packages()
    elif intent == "daily_recap":     handle_daily_recap()
    elif intent == "monitors_off":    handle_monitors_off()
    elif intent == "goodnight":       handle_goodnight()
    elif intent == "steam_game":      handle_steam_game(args[0], args[1])
    elif intent == "type_text":       handle_type_text(args[0])
    elif intent == "press_key":       handle_press_key(args[0])
    elif intent == "latest_download": handle_latest_download(args[0])
    elif intent == "autostart":       handle_autostart(args[0])
    elif intent == "sports":          handle_sports(args[0], args[1], args[2])
    elif intent == "timer_ctl":       handle_timer_control(args[0], args[1])
    elif intent == "calendar":        handle_calendar(args[0])
    elif intent == "bus":             handle_bus(*args)
    elif intent == "bus_screen":      handle_bus_screen(args[0])
    elif intent == "bus_leave":       handle_bus_leave(*args)
    elif intent == "read_selection":
        if not (hud_bridge.card_on_screen() and handle_card("read")):   # "read that" with a card up
            handle_read_selection()
    elif intent == "card":
        if not handle_card(args[0]) and args[0] == "read":
            handle_read_selection()            # "read it out loud" with no card → selected text
    elif intent == "quiet_mode":      handle_quiet_mode(args[0])
    elif intent == "resume_speech":   handle_resume_speech()
    elif intent == "pin_window":      handle_pin_window(args[0])
    elif intent == "whatsapp":        handle_whatsapp_message(args[0], args[1])
    elif intent == "discord_message": handle_discord_message(args[0], args[1])
    elif intent == "send_pending":
        # One "send it" for whichever app drafted the waiting message.
        if (state.pending_message or {}).get("app") == "discord":
            handle_discord_send_pending(args[0])
        else:
            handle_send_pending(args[0])
    elif intent == "percent":         handle_percent(*args)
    elif intent == "focus":           handle_focus(args[0], args[1])
    elif intent == "moon":            handle_moon()
    elif intent == "uptime":          handle_uptime()
    elif intent == "is_running":      handle_is_running(args[0])
    elif intent == "open_screenshot": handle_open_screenshot(args[0])
    elif intent == "remember_fact":   handle_remember_fact(args[0], args[1])
    elif intent == "forget_fact":     handle_forget_fact(args[0])
    elif intent == "list_facts":      handle_list_facts()
    elif intent == "home_address":    handle_home_address(args[0], args[1])
    elif intent == "claude_code":     handle_claude_code()
    elif intent == "open_secrets":    handle_open_secrets()
    elif intent == "recall_fact":
        if not handle_recall_fact(args[0]):
            speak(f"You haven't told me your {args[0]} yet.")
    elif intent == "top_processes":   handle_top_processes(args[0])
    elif intent == "clipboard_ai":    handle_clipboard_ai(args[0])
    elif intent == "open_timer_app":  handle_open_timer_app()
    elif intent == "list_timers":     handle_list_timers()
    elif intent == "list_reminders":  handle_list_reminders()
    elif intent == "cancel_reminder": handle_cancel_reminder(args[0] if args else None)
    elif intent == "stopwatch":       handle_stopwatch(args[0])

    elif intent == "note":            handle_note(args[0])
    elif intent == "read_notes":      handle_read_notes()
    elif intent == "clear_notes":     handle_clear_notes()

    elif intent == "time":
        speak(f"{time.strftime('%I:%M %p')}.")
    elif intent == "date":
        import datetime
        off = args[0] if args and args[0] else 0
        d = datetime.date.today() + datetime.timedelta(days=off)
        when = {1: "Tomorrow is ", -1: "Yesterday was "}.get(off, "")
        speak(f"{when}{d:%A, %B} {d.day}.")

    elif intent == "f1_news":         handle_f1_news()
    elif intent == "world_news":      handle_world_news()
    elif intent == "joke":            handle_joke()
    elif intent == "repeat_last":     handle_repeat_last()
    elif intent == "time_in":         handle_time_in(args[0])
    elif intent == "unit_convert":    handle_unit_convert(args[0], args[1], args[2])
    elif intent == "define":          handle_define(args[0])
    elif intent == "wikipedia":       handle_wikipedia(args[0])
    elif intent == "random":          handle_random(args[0], *args[1:])
    elif intent == "clipboard_read":  handle_clipboard_read()
    elif intent == "calculate":       handle_calculate(args[0])

    elif intent == "currency":        handle_currency(args[0], args[1], args[2])
    elif intent == "crypto":          handle_crypto(args[0], args[1])
    elif intent == "stock":           handle_stock(args[0], args[1])
    elif intent == "f1_next":         handle_f1_next()
    elif intent == "f1_results":      handle_f1_results()
    elif intent == "f1_standings":    handle_f1_standings(args[0])
    elif intent == "translate":       handle_translate(args[0], args[1])
    elif intent == "briefing":        handle_briefing()
    elif intent == "hud":             handle_hud(args[0])
    elif intent == "diagnostics":     handle_diagnostics(args[0])
    elif intent == "wage":            handle_wage(*args)

    elif intent == "ai" and recall_from_question(args[0]):
        pass                              # "what's my locker code" — answered from memory
    elif intent == "ai":
        state.ai_processing = True
        try:
            _tts_queue.join()
            if _ai_cancelled.is_set() or state.superseded():
                log.info("AI query cancelled — interrupted before Ollama was contacted.")
                return
            history = state.convo_get_history() or None
            # Wolfram (facts) runs alongside Ollama (which may recognise a reworded
            # command). A recognised command wins; otherwise Wolfram's answer beats
            # Ollama's. Running Wolfram first sent commands to it as questions.
            wolf: dict = {}
            wt = threading.Thread(target=lambda: wolf.update(r=ask_wolfram(args[0])),
                                  daemon=True, name="wolfram")
            wt.start()
            # Spoken answers start at the first finished sentence, not the last. Not when
            # the answer belongs on the Command Center (quiet mode / HUD open: a card).
            streamed: list = []

            def _on_sentence(s: str) -> None:
                if not streamed and wt.is_alive():
                    wt.join(timeout=8)    # a Wolfram answer beats Ollama's: check first
                if wolf.get("r") or _ai_cancelled.is_set() or state.superseded():
                    return
                streamed.append(s)
                speak(s)

            stream = not (state.quiet_mode or hud_bridge.hud_visible())
            reply = ask_ai(args[0], history=history, route=True,
                           on_sentence=_on_sentence if stream else None)
            cmd = command_from_reply(reply) if reply else None
            if cmd is None and not streamed:
                wt.join(timeout=8)
                reply = wolf.get("r") or reply
            if _ai_cancelled.is_set() or not reply or state.superseded():
                return
            if cmd is None and not streamed and re.match(r"\s*CMD:", reply):
                # "CMD: remind me to [task] in 20 minutes": it knew the command, not the details.
                log_miss(text, "refused")
                speak("I didn't get all of that. Say the whole thing again?")
            elif cmd is None:
                log_miss(text, "answered")
                if streamed:
                    log.info(f"\U0001f50a (streamed {len(streamed)} parts) AI answer done.")
                    with state.state_lock:
                        state._last_spoken = reply     # "repeat that" = the whole answer
                else:
                    _say_answer(args[0], reply)
            else:
                routed, *rargs = parse_intent(cmd)
                if routed == "bus_screen" and not rargs[0]:
                    route = heard_route(text)          # the AI dropped the number: "show bus times"
                    if route:
                        cmd = f"show me the {route} times"
                        routed, *rargs = parse_intent(cmd)
                if routed in ("timer", "reminder", "reminder_at", "alarm"):
                    bus_cmd = misheard_leave(text, from_ai=True)     # "the 86th … in 30 minutes": the bus, not a timer
                    if bus_cmd:
                        log.info(f"AI picked {cmd!r}, but that's about a bus on the board: {bus_cmd!r}")
                        cmd = bus_cmd
                        routed, *rargs = parse_intent(cmd)
                if routed in LOOKUP_INTENTS and not streamed:
                    wt.join(timeout=8)
                if routed in LOOKUP_INTENTS and wolf.get("r"):
                    # A factual question the AI would only have searched for: Wolfram answered it.
                    log.info(f"AI picked {cmd!r} → {routed}; Wolfram has the answer, saying that instead.")
                    log_miss(text, "answered", cmd)
                    _say_answer(args[0], wolf["r"])
                elif routed == "ai":
                    # A made-up command ("convert 35 dollars per hour to yearly salary"):
                    # nothing to run, so ask for a plain answer instead of "Didn't catch that".
                    log.info(f"AI named a command that doesn't exist ({cmd!r}); asking for an answer.")
                    log_miss(text, "invented", cmd)
                    answer = ask_ai(args[0], history=history, route=False)
                    if _ai_cancelled.is_set() or state.superseded():
                        return
                    if answer and not command_from_reply(answer):
                        _say_answer(args[0], answer)
                    else:
                        speak("Didn't catch that.")
                elif routed in ROUTE_BLOCKED or not route_plausible(text, cmd, routed):
                    log.info(f"AI suggested {cmd!r} → {routed} for {text!r}; not running it.")
                    log_miss(text, "refused", cmd)
                    speak("Didn't catch that.")
                else:
                    log.info(f"\U0001f9ed AI understood {text!r} as {cmd!r} → {routed} | {rargs}")
                    log_miss(text, "routed", cmd)
                    hud_bridge.publish(heard=text, intent=routed)
                    _count_use(routed, cmd)
                    if routed not in _NO_REDO:
                        state.last_command = cmd
                    state.ai_processing = False
                    _dispatch(cmd, routed, rargs, heard=text)
                    return
        finally:
            state.ai_processing = False

    else:
        log.warning(f"Unhandled intent: {intent!r} | args={args}")
        speak("Didn't catch that.")

    if heard is not None:
        # The follow-up needs your words and what was done, not the catalog phrase alone:
        # "how about 30 an hour" after "salary at 35 an hour" → CMD: what's 30 times 2080.
        # (Recording only "what's 35 times 2080" made the AI repeat it for every follow-up.)
        said = state._last_spoken if state.spoken_n != spoken_before else None
        state.convo_record(heard, f"CMD: {text}" + (f"\n{said}" if said else ""))
        return
    record_reply = state._last_spoken if intent == "ai" else None
    state.convo_record(text, record_reply)
