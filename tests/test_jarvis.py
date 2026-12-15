"""JARVIS test suite — no microphone, speakers, network or side effects.

    py -3.10 -m unittest discover tests -v

Covers intent routing (including the power-safety rules), the Command Center
catalog, clock-time parsing, holiday maths and the sandboxed calculator.
"""
import datetime
import logging
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
logging.disable(logging.CRITICAL)

from intent_parser import parse_intent  # noqa: E402


class PowerSafety(unittest.TestCase):
    """A misrouted power intent turns the PC off — these must never regress."""

    def test_power_phrases_route(self):
        for phrase, intent in [("shutdown", "shutdown"), ("shut down the computer", "shutdown"),
                               ("turn off the pc", "shutdown"), ("restart", "restart"),
                               ("sleep", "sleep"), ("go to sleep", "sleep")]:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase)[0], intent)

    def test_app_names_never_power_off(self):
        for phrase in ["shut down discord", "close discord", "shut down spotify",
                       "restart jarvis", "restart spotify", "sleep timer for 10 minutes",
                       "turn off the night light", "shut down the music"]:
            with self.subTest(phrase=phrase):
                self.assertNotIn(parse_intent(phrase)[0], ("shutdown", "restart", "sleep"))


class Routing(unittest.TestCase):
    CASES = [
        ("set an alarm for 7 am", ("alarm", "7 am")),
        ("remind me to stretch in 20 minutes", ("reminder", "20 minutes", "stretch")),
        ("remind me in 10 minutes to stretch", ("reminder", "10 minutes", "stretch")),
        ("remind me at 5:30 pm to call mom", ("reminder_at", "5:30 pm", "call mom")),
        ("remind me to take the pizza out at 7", ("reminder_at", "7", "take the pizza out")),
        ("cancel timer", ("cancel_timer", None)),
        ("cancel my timer", ("cancel_timer", None)),
        ("how much time is left on my timer", ("list_timers", None)),
        ("lap", ("stopwatch", "lap")),
        ("what time is it", ("time", None)),
        ("what time is sunrise tomorrow", ("sun", "sunrise", None, True)),
        ("when does the sun go down in tokyo", ("sun", "sunset", "tokyo", False)),
        ("air quality in toronto", ("air_quality", "toronto")),
        ("how many days until christmas", ("holiday", "until", "christmas")),
        ("next holiday", ("holiday", "next", None)),
        ("is today a holiday", ("holiday", "today", None)),
        ("what's using my cpu", ("top_processes", "cpu")),
        ("what's eating all my ram", ("top_processes", "memory")),
        ("system status", ("system_status", None)),
        ("summarize my clipboard", ("clipboard_ai", "summarize")),
        ("what's in my clipboard", ("clipboard_read", None)),
        ("run diagnostics", ("diagnostics", False)),
        ("repair jarvis", ("diagnostics", True)),
        ("show commands", ("hud", "open")),
        ("what is 12 times 7", ("calculate", "12 * 7")),
        ("play blinding lights", ("spotify_play", "track", "blinding lights", "play")),
        ("can you play numb by linkin park please",
         ("spotify_play", "track", "numb by linkin park", "play")),
        ("play my hype playlist", ("spotify_play", "playlist", "hype", "play")),
        ("shuffle my racing playlist", ("spotify_play", "playlist", "racing", "shuffle")),
        ("play the album after hours", ("spotify_play", "album", "after hours", "play")),
        ("play some drake songs", ("spotify_play", "artist", "drake", "play")),
        ("queue numb by linkin park", ("spotify_play", "track", "numb by linkin park", "queue")),
        ("add this to my hype playlist", ("add_to_playlist", "hype")),
        ("play", ("media", "play")),
        ("play some music", ("media", "play_music")),
        ("play music", ("media", "play_music")),
        ("pause", ("media", "pause")),
        ("pause the music", ("media", "pause")),
        ("resume", ("media", "play")),
        ("unpause", ("media", "play")),
        ("play pause", ("media", "playpause")),
        ("play it", ("media", "play")),
        ("play the next song", ("media", "next")),
        ("play previous song", ("media", "prev")),
        ("put on a timer for 5 minutes", ("timer", "put on a timer for 5 minutes")),
        ("turn down discord", ("app_volume", "discord", "down", None)),
        ("set spotify to 30 percent", ("app_volume", "spotify", "set", 30)),
        ("mute discord", ("app_volume", "discord", "mute", None)),
        ("mute", ("volume", "mute", None)),
        ("unmute", ("volume", "unmute", None)),
        ("set volume to 50", ("volume", "set", 50)),
        ("turn down the volume", ("volume", "down", None)),
        ("turn down the brightness", ("brightness", "down")),
        ("like this song", ("spotify_ctl", "like")),
        ("repeat this song", ("spotify_ctl", "repeat_track")),
        ("repeat that", ("repeat_last", None)),
        ("shuffle on", ("spotify_ctl", "shuffle_on")),
        ("turn off shuffle", ("spotify_ctl", "shuffle_off")),
        ("run a speed test", ("speed_test", None)),
        ("what's my ping", ("ping_test", None)),
        ("check my internet", ("internet_check", None)),
        ("how much storage do i have", ("storage", None)),
        ("open storage settings", ("open_settings", "storage settings", "ms-settings:storagesense")),
        ("move this window to the other monitor", ("window_move", "right")),
        ("clip that", ("clip", None)),
        ("yo clip that", ("clip", None)),
        ("save that", ("clip", None)),
        ("save the replay", ("clip", None)),
        ("save this song", ("spotify_ctl", "like")),
        ("open my clips", ("open_clips", None)),
        ("what's in my clipboard", ("clipboard_read", None)),
        ("screenshot the game", ("game_capture", "screenshot")),
        ("take a screenshot", ("screenshot", None, None)),
        ("start recording", ("game_capture", "record_start")),
        ("stop recording", ("game_capture", "record_stop")),
        ("turn off my monitors", ("monitors_off", None)),
        ("goodnight", ("goodnight", None)),
        ("i'm going to bed", ("goodnight", None)),
        ("go to sleep", ("sleep", None)),
        ("play numb", ("spotify_play", "track", "numb", "play")),
        ("play my liked songs", ("spotify_play", "liked", None, "play")),
        ("shuffle my liked songs", ("spotify_play", "liked", None, "shuffle")),
        ("type out see you at 5", ("type_text", "see you at 5")),
        ("press enter", ("press_key", "enter")),
        ("open my latest download", ("latest_download", "open")),
        ("what did i just download", ("latest_download", "say")),
        ("open downloads", ("open_folder", "downloads")),
        ("start jarvis with windows", ("autostart", "on")),
        ("stop launching on startup", ("autostart", "off")),
        ("does jarvis start with windows", ("autostart", "status")),
        ("did the senators win", ("sports", "result", "senators", None)),
        ("did the sens win last night", ("sports", "result", "sens", None)),
        ("when's the next leafs game", ("sports", "next", "leafs", None)),
        ("did the kings basketball win", ("sports", "result", "kings", "nba")),
        ("nhl scores", ("sports", "scoreboard", None, "nhl")),
        ("pause the timer", ("timer_ctl", "pause", None)),
        ("add 5 minutes to the timer", ("timer_ctl", "add", "5 minutes")),
        ("what's on my calendar tomorrow", ("calendar", "tomorrow")),
        ("what's my next meeting", ("calendar", "next")),
        ("am i free today", ("calendar", "today")),
        ("when's the bus coming", ("bus", None, None)),
        ("when's the 88 coming", ("bus", "88", None)),
        ("when is the next 88 bus", ("bus", "88", None)),
        ("what time is the next bus to carleton university", ("bus", None, "carleton university")),
        ("bus times", ("bus", None, None)),
        ("message mom on whatsapp saying i'm on my way", ("whatsapp", "mom", "i'm on my way")),
        ("send a whatsapp to dad saying open spotify", ("whatsapp", "dad", "open spotify")),
        ("send john a whatsapp saying hi", ("whatsapp", "john", "hi")),
        ("whatsapp mom i'll be late", ("whatsapp", "mom", "i'll be late")),
        ("open my chat with mom on whatsapp", ("whatsapp", "mom", None)),
        ("send it", ("send_pending", True)),
        ("don't send it", ("send_pending", False)),
        ("tell me when to leave for the bus", ("bus_leave", "start", None)),
        ("remind me when to leave for the 88", ("bus_leave", "start", "88")),
        ("cancel the bus alert", ("bus_leave", "cancel", None)),
        ("read this", ("read_selection",)),
        ("read that out loud", ("read_selection",)),
        ("keep this window on top", ("pin_window", True)),
        ("unpin this window", ("pin_window", False)),
        ("will it rain in the next hour", ("weather", None, "rain")),
        ("do i need an umbrella", ("weather", None, "rain")),
        ("will it rain tomorrow", ("weather", None, "tomorrow")),
        ("remember my locker code is 4512", ("remember_fact", "locker code", "4512")),
        ("forget my locker code", ("forget_fact", "locker code")),
        ("forget everything about me", ("forget_fact", "everything")),
        ("what do you know about me", ("list_facts",)),
        ("do you remember my locker code", ("recall_fact", "locker code")),
        ("remember that buy milk", ("note", "buy milk")),
        ("what's 15% of 80", ("percent", "of", 15.0, 80.0, None)),
        ("tip on 120 split between 4 people", ("percent", "tip", 0.0, 120.0, 4)),
        ("split 90 dollars three ways", ("percent", "split", 90.0, None, 3)),
        ("set volume to 30 percent", ("volume", "set", 30)),
        ("start a pomodoro", ("focus", "start", None)),
        ("focus for 45 minutes", ("focus", "start", 45)),
        ("stop the pomodoro", ("focus", "stop", None)),
        ("cancel the timer", ("cancel_timer", None)),
        ("what's the moon phase", ("moon",)),
        ("when is christmas", ("holiday", "until", "christmas")),
        ("what day is mother's day", ("holiday", "until", "mother's day")),
        ("what day is it", ("date", None)),
        ("how long has my pc been on", ("uptime",)),
        ("is discord running", ("is_running", "discord")),
        ("lock my computer", ("lock", None)),
        ("open my last screenshot", ("open_screenshot", "file")),
        ("take a screenshot", ("screenshot", None, None)),
        ("who sings this", ("identify_music", None)),
        ("normal mode", ("sequence", "normal mode")),
        ("normal setup", ("sequence", "normal mode")),
    ]
    # Things that must fall through to the AI rather than hijack a command.
    TO_AI = ["lock", "what day is my birthday", "when is my birthday", "forget everything", "forget it", "did you win", "how did i do", "when do i play next", "what type of music is this", "what's wrong with my code", "explain quantum physics", "lapse of judgement",
             "how long until it's done", "is something wrong with the car",
             "how many days till the weekend", "what is email", "how do i take the bus",
             "the bus driver was rude", "text mom saying hi", "keep the music on",
             "read the room", "what's on top of mount everest",
             "is it normal to be this cold at this time of year"]

    def test_routes(self):
        for phrase, expected in self.CASES:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase), expected)

    def test_falls_through_to_ai(self):
        for phrase in self.TO_AI:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase)[0], "ai")


class SpotifyRelevance(unittest.TestCase):
    def test_relevance_filter(self):
        from handlers.media import _relevant, _query_words
        weeknd = {"name": "The Weeknd", "artists": []}
        self.assertTrue(_relevant(weeknd, _query_words("the weekend")))       # STT spelling
        song = {"name": "Numb", "artists": [{"name": "Linkin Park"}]}
        self.assertTrue(_relevant(song, _query_words("numb by linkin park")))
        self.assertFalse(_relevant({"name": "Woodstock", "artists": [{"name": "Vagabond Mafia"}]},
                                   _query_words("zzqxjv nonexistent song")))


class SteamMatching(unittest.TestCase):
    GAMES = {"Monster Hunter Wilds": "2246340", "Subnautica 2": "1962700",
             "Enshrouded": "1203620", "Rocket League": "252950"}

    def setUp(self):
        import intent_parser
        self._saved = intent_parser.STEAM_GAMES
        intent_parser.STEAM_GAMES = self.GAMES

    def tearDown(self):
        import intent_parser
        intent_parser.STEAM_GAMES = self._saved

    def test_matches(self):
        from intent_parser import match_steam_game
        for spoken, name in [("monster hunter wilds", "Monster Hunter Wilds"),
                             ("monster hunter", "Monster Hunter Wilds"),
                             ("hunter wilds", "Monster Hunter Wilds"),
                             ("subnautica two", "Subnautica 2"), ("enshrouded", "Enshrouded")]:
            with self.subTest(spoken=spoken):
                self.assertEqual(match_steam_game(spoken)[0], name)

    def test_songs_are_not_games(self):
        from intent_parser import match_steam_game
        for spoken in ["numb", "blinding lights", "the game", "rocket", "hunter", "monster"]:
            with self.subTest(spoken=spoken):
                self.assertIsNone(match_steam_game(spoken))

    def test_launch_phrase(self):
        self.assertEqual(parse_intent("launch subnautica two"),
                         ("steam_game", "Subnautica 2", "1962700"))


class Typing(unittest.TestCase):
    def test_spoken_punctuation(self):
        from handlers.system import _spoken_punctuation
        self.assertEqual(_spoken_punctuation("hi comma how are you question mark"),
                         "hi, how are you?")
        self.assertEqual(_spoken_punctuation("line one new line line two period"),
                         "line one\nline two.")

    def test_sendinput_struct_size(self):
        import ctypes
        from handlers.system import _INPUT
        self.assertEqual(ctypes.sizeof(_INPUT), 40 if ctypes.sizeof(ctypes.c_void_p) == 8 else 28)


class Clips(unittest.TestCase):
    def test_game_name_from_game_bar_filename(self):
        from handlers.system import _clip_game_name
        self.assertEqual(_clip_game_name(
            "Rocket League (64-bit, DX11, Cooked) 11_29_2026 2_12_04 PM.mp4"), "Rocket League")
        self.assertEqual(_clip_game_name("Monster Hunter Wilds 11_28_2026 11_02_36 AM.mp4"),
                         "Monster Hunter Wilds")


class Catalog(unittest.TestCase):
    def test_every_documented_phrase_routes(self):
        import contextlib
        import io
        import command_catalog
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            failed = command_catalog.selftest()
        self.assertEqual(failed, 0, buf.getvalue())


class ClockParsing(unittest.TestCase):
    NOW = datetime.datetime(2026, 12, 9, 15, 0)     # 3 pm

    def at(self, text):
        from handlers.timers import parse_clock
        return parse_clock(text, self.NOW)

    def test_ambiguous_hour_picks_next_occurrence(self):
        self.assertEqual(self.at("7"), datetime.datetime(2026, 12, 9, 19, 0))

    def test_explicit_meridiem(self):
        self.assertEqual(self.at("7 am"), datetime.datetime(2026, 12, 10, 7, 0))
        self.assertEqual(self.at("7:30 p.m."), datetime.datetime(2026, 12, 9, 19, 30))
        self.assertEqual(self.at("12 am"), datetime.datetime(2026, 12, 10, 0, 0))

    def test_words(self):
        self.assertEqual(self.at("noon"), datetime.datetime(2026, 12, 10, 12, 0))
        self.assertEqual(self.at("9 tonight"), datetime.datetime(2026, 12, 9, 21, 0))
        self.assertEqual(self.at("6:30 tomorrow"), datetime.datetime(2026, 12, 10, 6, 30))
        self.assertEqual(self.at("7 in the morning"), datetime.datetime(2026, 12, 10, 7, 0))

    def test_24_hour_and_invalid(self):
        self.assertEqual(self.at("13:45"), datetime.datetime(2026, 12, 10, 13, 45))
        self.assertIsNone(self.at("25"))
        self.assertIsNone(self.at("banana"))


class Holidays(unittest.TestCase):
    def test_easter(self):
        from handlers.info import _easter
        known = {2024: (3, 31), 2025: (4, 20), 2026: (4, 5), 2027: (3, 28), 2028: (4, 16)}
        for year, (m, d) in known.items():
            self.assertEqual(_easter(year), datetime.date(year, m, d))

    def test_regional_holidays_only_apply_in_region(self):
        from handlers.info import _applies
        family_day = {"global": False, "counties": ["CA-ON", "CA-BC"]}
        self.assertTrue(_applies(family_day, "CA-ON"))
        self.assertFalse(_applies(family_day, "CA-QC"))
        self.assertFalse(_applies(family_day, None))
        self.assertTrue(_applies({"global": True, "counties": None}, None))


class Calculator(unittest.TestCase):
    def test_arithmetic(self):
        from handlers.misc import _safe_eval
        self.assertEqual(_safe_eval("12 * 7"), 84)
        self.assertEqual(_safe_eval("(2 + 3) ** 2"), 25)

    def test_refuses_code_and_huge_exponents(self):
        from handlers.misc import _safe_eval
        for expr in ["__import__('os')", "9 ** 999999", "open('x')"]:
            with self.subTest(expr=expr):
                with self.assertRaises(Exception):
                    _safe_eval(expr)



class WakeWordTests(unittest.TestCase):
    def test_wake_variants(self):
        import voice_listener as V
        self.assertEqual(V._wake_command("hey jervis open spotify"), "open spotify")
        self.assertEqual(V._wake_command("what time is it jarvis"), "what time is it")
        self.assertEqual(V._wake_command("javis"), "")
        self.assertIsNone(V._wake_command("travis scott"))
        self.assertIsNone(V._wake_command("open spotify"))


class MemoryTests(unittest.TestCase):
    def test_remember_recall_forget(self):
        import tempfile, os
        import handlers.memory as M
        said = []
        old_file, old_speak = M._FILE, M.speak
        M._FILE = os.path.join(tempfile.mkdtemp(), "mem.json")
        M.speak = said.append
        try:
            M.handle_remember_fact("locker code", "4512")
            self.assertTrue(M.recall_from_question("what's my locker code"))
            self.assertFalse(M.recall_from_question("what's my favourite colour"))
            M.handle_forget_fact("locker code")
            self.assertIsNone(M.recall("locker code"))
            self.assertIn("4512", said[1])
        finally:
            M._FILE, M.speak = old_file, old_speak


class DateMathTests(unittest.TestCase):
    def test_parse_day(self):
        from handlers.memory import parse_day
        self.assertEqual(parse_day("june 4th"), (6, 4))
        self.assertEqual(parse_day("the 4th of july"), (7, 4))
        self.assertEqual(parse_day("1990-06-04"), (6, 4))
        self.assertIsNone(parse_day("blue"))

    def test_floating_holidays(self):
        import datetime
        from handlers.info import _FLOATING
        self.assertEqual(_FLOATING["mother's day"](2027), datetime.date(2027, 5, 9))
        self.assertEqual(_FLOATING["father's day"](2027), datetime.date(2027, 6, 20))
        self.assertEqual(_FLOATING["black friday"](2026), datetime.date(2026, 11, 27))

    def test_moon(self):
        import datetime
        from handlers.misc import moon_age
        utc = datetime.timezone.utc     # known: new moon 2026-12-09, full moon 2026-12-24
        self.assertLess(min(moon_age(datetime.datetime(2026, 12, 9, 12, tzinfo=utc)),
                            29.53 - moon_age(datetime.datetime(2026, 12, 9, 12, tzinfo=utc))), 1.0)
        self.assertLess(abs(moon_age(datetime.datetime(2026, 12, 24, 12, tzinfo=utc)) - 14.77), 1.2)


class LoreFilter(unittest.TestCase):
    def test_strips_marvel_roleplay(self):
        from handlers.ai_handler import _strip_lore
        out = _strip_lore("Of course, Mr. Stark. Paris is the capital of France. "
                          "Shall I power up the arc reactor?", "what's the capital of france")
        self.assertEqual(out, "Of course. Paris is the capital of France.")

    def test_keeps_normal_words_and_asked_topics(self):
        from handlers.ai_handler import _strip_lore
        self.assertEqual(_strip_lore("See you Friday.", "hi"), "See you Friday.")
        self.assertEqual(_strip_lore("It's in stark contrast.", "hi"), "It's in stark contrast.")
        reply = "Iron Man came out in 2008."
        self.assertEqual(_strip_lore(reply, "when did iron man come out"), reply)

    def test_command_from_reply(self):
        from handlers.ai_handler import command_from_reply
        self.assertEqual(command_from_reply("CMD: Volume up."), "volume up")
        self.assertEqual(command_from_reply("CMD: open [app]"), None)
        self.assertIsNone(command_from_reply("Canberra is the capital."))

    def test_ai_can_never_route_to_power(self):
        from handlers.ai_handler import ROUTE_BLOCKED, _command_list
        for cmd in ("shut down", "shutdown", "restart", "sleep", "empty recycle bin"):
            self.assertIn(parse_intent(cmd)[0], ROUTE_BLOCKED, cmd)
        self.assertNotIn("shutdown", _command_list())


class Compound(unittest.TestCase):
    def test_splits_real_commands(self):
        from intent_parser import split_compound as s
        self.assertEqual(s("join gaming on discord and open league of legends"),
                         ["join gaming on discord", "open league of legends"])
        self.assertEqual(s("open spotify and discord"), ["open spotify", "open discord"])
        self.assertEqual(s("open discord, spotify and steam"),
                         ["open discord", "open spotify", "open steam"])
        self.assertEqual(s("open discord and then play music"), ["open discord", "play music"])

    def test_keeps_text_and_blocks_power(self):
        from intent_parser import split_compound as s
        for phrase in ("search for salt and pepper", "message alex on discord saying rock and roll",
                       "random number between 1 and 50", "what is 5 and 3", "tom and jerry",
                       "close discord and shut down", "work mode and gaming mode", "open discord"):
            self.assertIsNone(s(phrase), phrase)


class DiscordJoin(unittest.TestCase):
    CHANS = [("1", "Hell", "10", "Gaming"), ("2", "Last Round", "20", "🚗Vibin'🚗"),
             ("3", "Volleyball", "30", "Lounge"), ("4", "Other", "40", "Gaming")]

    def test_phrases_route_to_join(self):
        for phrase, chan in [("join party chat", "party chat"),
                             ("join me on the party chat", "party chat"),
                             ("hop in the lounge on discord", "lounge"),
                             ("join the gaming channel", "gaming")]:
            self.assertEqual(parse_intent(phrase), ("discord_join", chan), phrase)
        for phrase in ("party mode on", "join the meeting", "what is a group chat"):
            self.assertNotEqual(parse_intent(phrase)[0], "discord_join", phrase)

    def test_message_phrases(self):
        cases = [
            ("message alex on discord saying on in 5", ("discord_message", "alex", "on in 5")),
            ("send a discord message to jake saying open spotify", ("discord_message", "jake", "open spotify")),
            ("dm sam on discord saying gg", ("discord_message", "sam", "gg")),
            ("message alex on discord hop on", ("discord_message", "alex", "hop on")),
            ("tell the general channel on discord saying hi all",
             ("discord_message", "the general channel", "hi all")),
            ("open my chat with alex on discord", ("discord_message", "alex", None)),
        ]
        for phrase, want in cases:
            self.assertEqual(parse_intent(phrase), want, phrase)
        for phrase, want in [("open discord", "open_app"), ("join gaming on discord", "discord_join"),
                             ("message mom on whatsapp saying hi", "whatsapp")]:
            self.assertEqual(parse_intent(phrase)[0], want, phrase)

    def test_switcher_targets(self):
        from handlers.discord_msg import switcher_query
        self.assertEqual(switcher_query("alex"), ("@alex", "alex"))
        self.assertEqual(switcher_query("the general channel"), ("#general", "general"))
        self.assertEqual(switcher_query("#off topic"), ("#off-topic", "off-topic"))

    def test_channel_matching(self):
        from handlers.discord_voice import _match_voice_channel as m
        self.assertEqual(m("vibin", self.CHANS)[2], "20")          # emoji stripped
        self.assertEqual(m("lounge chat", self.CHANS)[2], "30")    # "chat" ignored
        self.assertEqual(m("gaming on other", self.CHANS)[2], "40")  # server named
        self.assertIsNone(m("xyz nonsense", self.CHANS))


class WhatsAppChatMatch(unittest.TestCase):
    """The opened chat must be the person asked for before anything is typed."""

    def test_name_matches(self):
        from handlers.whatsapp import name_matches as m
        self.assertTrue(m("alex", "Alex Smith 🙂"))
        self.assertTrue(m("my mom", "Mom ❤️"))
        self.assertTrue(m("sara", "Sarah"))               # STT spelling slip
        self.assertFalse(m("john", "Johnny's Pizza"))
        self.assertFalse(m("bob", "Rob"))
        self.assertFalse(m("alex", "Gaming Squad"))
        self.assertFalse(m("alex", ""))


class LocalSpeechText(unittest.TestCase):
    """Whisper writes "Jarvis, open Spotify." — the parser was built on Google's bare text."""

    def test_clean_matches_google_style(self):
        from stt import _clean
        cases = {
            "Jarvis, open Spotify.": "jarvis open spotify",
            "Set a timer for 2.5 minutes!": "set a timer for 2.5 minutes",
            "Remind me at 12:30 to eat.": "remind me at 12:30 to eat",
            "What's the weather?": "what's the weather",
            "Note: buy milk": "note buy milk",
        }
        for raw, want in cases.items():
            self.assertEqual(_clean(raw), want)

    def test_cleaned_text_routes(self):
        from stt import _clean
        self.assertEqual(parse_intent(_clean("Jarvis, open Spotify."))[0], "open_app")
        self.assertEqual(parse_intent(_clean("What time is it?"))[0], "time")


if __name__ == "__main__":
    unittest.main()
