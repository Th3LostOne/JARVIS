"""JARVIS test suite — no microphone, speakers, network or side effects.

    py -3.10 -m unittest discover tests -v

Covers intent routing (including the power-safety rules), the Command Center
catalog, clock-time parsing, holiday maths and the sandboxed calculator.
"""
import datetime
import logging
import os
import sys
import time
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
        ("play my hype playlist", ("spotify_play", "my_playlist", "hype", "play")),
        ("shuffle my racing playlist", ("spotify_play", "my_playlist", "racing", "shuffle")),
        ("shuffle my hype", ("spotify_play", "mine", "hype", "shuffle")),
        ("play the chill playlist", ("spotify_play", "playlist", "chill", "play")),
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
        ("save this song", ("spotify_ctl", "save")),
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
        ("show me the bus times", ("bus_screen", None)),
        ("i want to take this bus", ("bus_leave", "this", None)),
        ("i want to take this bus notify me when to leave", ("bus_leave", "this", None)),
        ("i want to take the 88", ("bus_leave", "start", "88")),
        ("i'll take the 12 to downtown", ("bus_leave", "start", "12", "downtown")),
        ("i'm gonna catch the 34 bus and tell me when to leave", ("bus_leave", "start", "34")),
        ("show me the buses", ("bus_screen", None)),
        ("put the bus times on the screen", ("bus_screen", None)),
        ("show me the 88 times", ("bus_screen", "88")),
        ("show me the 111 bus times", ("bus_screen", "111")),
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


class VersionedPlaylists(unittest.TestCase):
    """H&C, H&C 2.0, H&C 3.0: the bare name plays the newest; a number picks that one."""
    OWN = [("H&C", "u1"), ("H&C 2.0", "u2"), ("H&C 3.0", "u3"), ("Hype", "uh")]

    def test_keys(self):
        from handlers.media import _playlist_key
        for heard in ("H&C 3.0", "hnc three", "h and c 3.0", "h n c three point oh", "hnc version 3"):
            with self.subTest(heard=heard):
                self.assertEqual(_playlist_key(heard), ("hnc", 3))
        self.assertEqual(_playlist_key("H&C"), ("hnc", None))
        self.assertEqual(_playlist_key("hype"), ("hype", None))

    def test_match(self):
        from handlers.media import _match_versioned
        pick = lambda q: (_match_versioned(self.OWN, q) or (None, None))[1]  # noqa: E731
        self.assertEqual(pick("hnc"), "u3")
        self.assertEqual(pick("h and c"), "u3")
        self.assertEqual(pick("hnc two"), "u2")
        self.assertEqual(pick("hnc one"), "u1")
        self.assertIsNone(pick("hnc five"))
        self.assertEqual(pick("hype"), "uh")
        self.assertIsNone(pick("racing"))


class CommandUsage(unittest.TestCase):
    """★ FREQUENT in the Command Center: catalog phrases counted, never what was said."""

    def test_entry_for_picks_the_closest_catalog_phrase(self):
        from command_usage import entry_for
        self.assertEqual(entry_for("spotify_play", "smart shuffle my hnc playlist"),
                         "smart shuffle my hype playlist")
        self.assertEqual(entry_for("spotify_play", "queue sicko mode"), "queue [song]")
        self.assertEqual(entry_for("focus", "focus for 45 minutes"), "start a pomodoro")
        self.assertIsNone(entry_for("ai", "who wrote dune"))
        self.assertIsNone(entry_for("confirm", "yes"))

    def test_record_and_rank(self):
        import json
        import tempfile
        from unittest import mock
        import command_usage as cu
        now = 1_800_000_000
        with tempfile.TemporaryDirectory() as d:
            with mock.patch.object(cu, "USAGE_FILE", os.path.join(d, "u.json")):
                for _ in range(3):                                 # three weeks ago, 3×
                    cu.record("weather", "what's the weather", now=now - 21 * 86400)
                cu.record("focus", "start a pomodoro", now=now - 60)   # once, just now
                cu.record("ai", "my secret question", now=now)
                with open(cu.USAGE_FILE, encoding="utf-8") as f:
                    raw = f.read()
                self.assertNotIn("secret", raw)                   # the words are never stored
                self.assertEqual(json.loads(raw)["what's the weather"]["n"], 3)
                ranked = cu.top(5, now=now)
                self.assertEqual([p for p, *_ in ranked], ["what's the weather", "start a pomodoro"])
                self.assertEqual(ranked[0][1], 3)
                # recent use outweighs old: 2 uses today beat 3 from three weeks ago
                cu.record("focus", "start a pomodoro", now=now - 30)
                self.assertEqual(cu.top(1, now=now)[0][0], "start a pomodoro")
        self.assertEqual(cu.ago(now - 30, now=now), "just now")
        self.assertEqual(cu.ago(now - 2 * 86400, now=now), "2 days ago")


class SmartShuffle(unittest.TestCase):
    def test_phrases(self):
        cases = {
            "smart shuffle my hnc playlist": ("spotify_play", "my_playlist", "hnc", "smart"),
            "play my hype playlist on smart shuffle": ("spotify_play", "my_playlist", "hype", "smart"),
            "play my hnc playlist with smart shuffle": ("spotify_play", "my_playlist", "hnc", "smart"),
            "smart shuffle my liked songs": ("spotify_play", "liked", None, "smart"),
            "turn on smart shuffle": ("spotify_ctl", "smart_on"),
            "smart shuffle": ("spotify_ctl", "smart_on"),
            "smart shuffle off": ("spotify_ctl", "smart_off"),
            "turn off smart shuffle": ("spotify_ctl", "smart_off"),
            "shuffle my racing playlist": ("spotify_play", "my_playlist", "racing", "shuffle"),
            "shuffle on": ("spotify_ctl", "shuffle_on"),
        }
        for phrase, want in cases.items():
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase), want)

    def _press(self, names, smart_after=True, game=None):
        """Run _smart_shuffle_on against a fake Spotify window whose button cycles `names`."""
        from unittest import mock
        from handlers import media
        seq = list(names)

        class Btn:
            @property
            def Name(self):
                return seq[0]

            def GetPattern(self, _):
                return self

            def Invoke(self):
                seq.pop(0)
        sp = mock.Mock()
        sp.current_playback.side_effect = [{"smart_shuffle": False}] + [{"smart_shuffle": smart_after}] * 9
        with mock.patch.object(media, "_spotify_window", return_value=(object(), 1)), \
             mock.patch.object(media, "_shuffle_button", lambda w: Btn()), \
             mock.patch.object(media.state, "game_active", game), \
             mock.patch("winfocus.borrowed") as borrowed, mock.patch("winfocus.focus"), \
             mock.patch("win32gui.GetForegroundWindow", return_value=2), \
             mock.patch("win32gui.IsIconic", return_value=False), \
             mock.patch("win32gui.IsWindow", return_value=True), \
             mock.patch.object(media.time, "sleep"):
            borrowed.return_value.__enter__.return_value = True
            return media._smart_shuffle_on(sp), seq

    def test_button_cycle(self):
        on = "Disable Smart Shuffle for H&C 3.0"
        self.assertEqual(self._press(["Enable Smart Shuffle for H&C 3.0", on])[0], "on")
        res, left = self._press(["Enable shuffle for H&C 3.0", "Enable Smart Shuffle for H&C 3.0", on])
        self.assertEqual((res, left), ("on", [on]))
        # an album: shuffle is on and the next press would turn it off — don't press
        res, left = self._press(["Disable shuffle for Some Album"], smart_after=False)
        self.assertEqual((res, left), ("unavailable", ["Disable shuffle for Some Album"]))
        self.assertEqual(self._press([on], game="Rocket League")[0], "game")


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


class FocusMode(unittest.TestCase):
    """Focus mode is for studying: game launches and game/watch modes are refused."""

    def test_play_commands_blocked(self):
        from handlers import _is_play
        for phrase in ("open steam", "gaming mode", "racing mode", "open league of legends"):
            intent, *args = parse_intent(phrase)
            self.assertTrue(_is_play(intent, args), f"{phrase!r} → {intent} {args}")
        self.assertTrue(_is_play("steam_game", ["Enshrouded", "1203620"]))

    def test_study_commands_allowed(self):
        from handlers import _is_play
        for phrase in ("open word", "open brave", "start a quiz", "what's 2 plus 2", "work mode"):
            intent, *args = parse_intent(phrase)
            self.assertFalse(_is_play(intent, args), f"{phrase!r} → {intent} {args}")

    def test_dispatch_refuses_during_session(self):
        import state
        import handlers
        from unittest import mock
        state.focus_session = True
        try:
            with mock.patch.object(handlers, "handle_sequence") as seq, \
                 mock.patch.object(handlers, "speak") as said:
                handlers._dispatch("gaming mode", "sequence", ["gaming mode"])
            seq.assert_not_called()
            self.assertIn("Focus mode", said.call_args[0][0])
        finally:
            state.focus_session = False


class FocusLoop(unittest.TestCase):
    """Study → break → study … until stop focus or the timer is closed; notify at each switch."""

    def _wait(self, readings, secs=999):
        import threading
        from unittest import mock
        from handlers import timers
        seq = iter(readings)
        with mock.patch.object(timers, "_FOCUS_POLL", 0.001), \
             mock.patch.object(timers, "_focus_timer", lambda label: next(seq)):
            return timers._focus_wait(threading.Event(), "Focus", secs)

    def test_wait_follows_the_timer_window(self):
        from handlers.timers import _UNKNOWN
        live, done = {"label": "Focus", "done": False}, {"label": "Focus", "done": True}
        self.assertEqual(self._wait([live, live, done]), "done")
        self.assertEqual(self._wait([live, None, None]), "closed")
        # a half-written state file or one missing read doesn't end focus mode
        self.assertEqual(self._wait([live, _UNKNOWN, None, live, done]), "done")
        # the window never showed the timer: go by the clock
        self.assertEqual(self._wait([None] * 5, secs=0), "done")

    def test_rounds_repeat_and_notify(self):
        import threading
        from unittest import mock
        from handlers import timers
        stop = threading.Event()
        results = iter(["done", "done", "done", "stopped"])   # focus, break, focus, (stop)
        sent, notes = [], []
        with mock.patch.object(timers, "_focus_wait", lambda *a: next(results)), \
             mock.patch.object(timers, "_timer_send", sent.append), \
             mock.patch.object(timers, "speak"), \
             mock.patch.object(timers.state, "notify", lambda t, m: notes.append(t)):
            timers._focus_stop = stop
            timers._focus_worker(stop, 1500, 300)
        self.assertEqual(notes, ["Break time", "Break's over", "Break time"])
        new = [c["label"] for c in sent if c["cmd"] == "timer"]
        self.assertEqual(new, ["Break", "Focus", "Break"])

    def test_closing_the_timer_ends_focus_mode(self):
        import threading
        import state
        from unittest import mock
        from handlers import timers
        stop = threading.Event()
        state.focus_session = True
        try:
            with mock.patch.object(timers, "_focus_wait", lambda *a: "closed"), \
                 mock.patch.object(timers, "_timer_send"), \
                 mock.patch.object(timers, "speak") as said:
                timers._focus_stop = stop
                timers._focus_worker(stop, 1500, 300)
            self.assertFalse(state.focus_session)
            self.assertTrue(stop.is_set())
            self.assertIn("Focus mode stopped", said.call_args[0][0])
        finally:
            state.focus_session = False
            timers._focus_stop = None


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


class NewFeatureRouting(unittest.TestCase):
    CASES = [
        ("close gaming mode", ("close_sequence", "gaming mode")),
        ("i'm done gaming", ("close_sequence", "gaming mode")),
        ("end work mode", ("close_sequence", "work mode")),
        ("racing mode", ("sequence", "racing mode")),
        ("make a mode called study with vs code, packet tracer and youtube",
         ("mode_edit", "create", "study", "vs code, packet tracer and youtube")),
        ("create a chill mode with spotify and discord", ("mode_edit", "create", "chill", "spotify and discord")),
        ("change work mode to brave and spotify", ("mode_edit", "create", "work", "brave and spotify")),
        ("add spotify to normal mode", ("mode_edit", "add", "normal", "spotify")),
        ("remove discord from normal mode", ("mode_edit", "remove", "normal", "discord")),
        ("delete chill mode", ("mode_edit", "delete", "chill", None)),
        ("what modes do i have", ("mode_edit", "list", None, None)),
        ("what's my position", ("race_info", "position")),
        ("how much fuel do i have", ("race_info", "fuel")),
        ("gap to the car ahead", ("race_info", "ahead")),
        ("gap to the car behind", ("race_info", "behind")),
        ("what was my last lap", ("race_info", "last_lap")),
        ("how many laps are left", ("race_info", "laps_left")),
        ("how many incidents do i have", ("race_info", "incidents")),
        ("what's the subnet mask for a /27", ("subnet", "mask", 27)),
        ("how many hosts in a slash 26", ("subnet", "mask", 26)),
        ("what's the cidr for 255.255.255.192", ("subnet", "cidr", "255.255.255.192")),
        ("what's the network address of 192.168.10.77/26", ("subnet", "net", "192.168.10.77/26")),
        ("what's 192 in binary", ("base_convert", "192", "bin")),
        ("convert 11000000 to decimal", ("base_convert", "11000000", "dec_from_bin")),
        ("quiz me on subnetting", ("quiz", "start", "subnetting")),
        ("stop the quiz", ("quiz", "stop", None)),
        ("check for updates", ("app_updates", "check")),
        ("update my apps", ("app_updates", "update")),
        ("yes", ("confirm", True)),
        ("do it", ("confirm", True)),
        ("no thanks", ("confirm", False)),
        ("what's due this week", ("deadlines", "week")),
        ("what's due tomorrow", ("deadlines", "tomorrow")),
        ("when is my next assignment due", ("deadlines", "next")),
    ]
    # Must keep routing where they did before.
    UNCHANGED = [
        ("shuffle my racing playlist", "spotify_play"), ("turn off night mode", "night_light"),
        ("party mode on", "party_mode"), ("how much time is left on the timer", "list_timers"),
        ("what time is it", "time"), ("gaming session", "sequence"), ("send it", "send_pending"),
        ("what is 5 times 3", "calculate"),
    ]

    def test_routes(self):
        for phrase, want in self.CASES:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase), want)

    def test_unchanged(self):
        for phrase, want in self.UNCHANGED:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase)[0], want)

    def test_reserved_and_unknown_modes_not_closed(self):
        for phrase in ("close dark mode", "i'm done eating", "stop focus mode", "end the call"):
            with self.subTest(phrase=phrase):
                self.assertNotEqual(parse_intent(phrase)[0], "close_sequence")

    def test_never_in_compounds(self):
        from intent_parser import split_compound
        self.assertIsNone(split_compound("make a chill mode with spotify and discord"))
        self.assertIsNone(split_compound("yes and open spotify"))


class CustomModes(unittest.TestCase):
    def setUp(self):
        import tempfile
        import modes
        self.modes = modes
        self._old = modes.MODES_FILE
        modes.MODES_FILE = os.path.join(tempfile.mkdtemp(), "custom_modes.json")
        modes._cache, modes._mtime = {}, None

    def tearDown(self):
        self.modes.MODES_FILE = self._old
        self.modes._cache, self.modes._mtime = {}, None

    def test_create_route_close_delete(self):
        import handlers.apps as A
        said = []
        old = A.speak
        A.speak = said.append
        try:
            A.handle_mode_edit("create", "chill", "spotify, youtube and the discord app")
            self.assertEqual(self.modes.custom_modes()["chill mode"],
                             ["spotify", "https://www.youtube.com", "discord"])
            self.assertEqual(parse_intent("chill mode"), ("sequence", "chill mode"))
            self.assertEqual(parse_intent("close chill mode"), ("close_sequence", "chill mode"))
            A.handle_mode_edit("remove", "chill", "youtube")
            self.assertEqual(self.modes.custom_modes()["chill mode"], ["spotify", "discord"])
            A.handle_mode_edit("create", "chill", "flurbo")          # nothing recognised: unchanged
            self.assertIn("flurbo", said[-1])
            A.handle_mode_edit("delete", "chill")
            self.assertNotIn("chill mode", self.modes.all_modes())
            A.handle_mode_edit("create", "dark", "spotify")          # reserved name
            self.assertNotIn("dark mode", self.modes.all_modes())
        finally:
            A.speak = old

    def test_custom_overrides_builtin(self):
        self.modes.save_mode("work mode", ["brave"])
        self.assertEqual(self.modes.all_modes()["work mode"], ["brave"])
        self.modes.delete_mode("work mode")
        self.assertNotEqual(self.modes.all_modes()["work mode"], ["brave"])


class Study(unittest.TestCase):
    def test_subnet_maths(self):
        from handlers.study import mask_of, usable_hosts, prefix_of
        self.assertEqual(mask_of(27), "255.255.255.224")
        self.assertEqual(usable_hosts(26), 62)
        self.assertEqual(usable_hosts(31), 2)
        self.assertEqual(prefix_of("255.255.240.0"), 20)
        self.assertIsNone(prefix_of("255.0.255.0"))

    def test_spoken_answers(self):
        from handlers.study import _normalise, _words_to_digits
        self.assertEqual(_words_to_digits("two fifty five"), "255")
        self.assertEqual(_words_to_digits("two hundred and twenty four"), "224")
        self.assertEqual(_normalise("255.255.255.224", "255.255.255.224"), "255.255.255.224")
        self.assertEqual(_normalise("two fifty five dot two fifty five dot two fifty five dot two twenty four",
                                    "255.255.255.224"), "255.255.255.224")
        self.assertEqual(_normalise("one one zero zero zero zero zero zero", "11000000"), "11000000")
        self.assertEqual(_normalise("slash 27", "27"), "27")
        self.assertEqual(_normalise("it's 62 hosts", "62"), "62")

    def test_quiz_flow(self):
        import state
        import handlers.study as S
        said = []
        old = S.speak
        S.speak = said.append
        try:
            S.handle_quiz("start", "subnetting")
            self.assertTrue(S.is_quiz_reply(state.quiz["current"]["a"]))
            self.assertFalse(S.is_quiz_reply("open spotify"))
            S.handle_quiz_reply(state.quiz["current"]["a"])
            self.assertEqual((state.quiz["right"], state.quiz["asked"]), (1, 1))
            S.handle_quiz_reply("skip")
            self.assertEqual(state.quiz["asked"], 2)
            S.handle_quiz_reply("stop the quiz")
            self.assertIsNone(state.quiz)
            self.assertIn("1 out of 2", said[-1])
        finally:
            S.speak, state.quiz = old, None


class AppUpdates(unittest.TestCase):
    SAMPLE = ("   - \r  \\ \r"
              "Name                          Id                        Version   Available Source\r\n"
              "------------------------------------------------------------------------------------\r\n"
              "7-Zip 25.01 (x64)             7zip.7zip                 25.01     26.06     winget\r\n"
              "Python 3.10.8 (64-bit)        Python.Python.3.10        3.10.8    3.10.11   winget\r\n"
              "Wireshark 4.6.3 x64           WiresharkFoundation.Wire… 4.6.3     4.6.10    winget\r\n"
              "3 upgrades available.\r\n")

    def test_parse_and_skip(self):
        from handlers.updates import parse_upgrades, _skipped, _short
        pkgs = parse_upgrades(self.SAMPLE)
        self.assertEqual([p["id"] for p in pkgs], ["7zip.7zip", "Python.Python.3.10", "WiresharkFoundation.Wire…"])
        self.assertEqual(pkgs[0]["available"], "26.06")
        self.assertEqual([_skipped(p) for p in pkgs], [False, True, False])
        self.assertEqual(_short(pkgs[0]["name"]), "7-Zip")

    def test_confirm_needs_pending(self):
        import time
        import state
        from handlers.updates import handle_confirm
        state.pending_action = None
        self.assertFalse(handle_confirm(True))
        state.pending_action = {"kind": "app_updates", "data": [], "at": time.time() - 999}
        self.assertFalse(handle_confirm(True))                # expired
        self.assertIsNone(state.pending_action)


class Deadlines(unittest.TestCase):
    def test_titles_and_alerts(self):
        import tempfile
        import handlers.agenda as G
        now = datetime.datetime(2026, 12, 14, 10, 0).astimezone()
        evs = [{"start": now + datetime.timedelta(hours=5), "end": now, "all_day": False, "where": "",
                "title": "Lab 3 - Due"},
               {"start": now + datetime.timedelta(days=3), "end": now, "all_day": False, "where": "",
                "title": "Assignment 2 - Availability Ends"}]
        old = (G.deadlines_between, G._ALERTED_FILE)
        G._ALERTED_FILE = os.path.join(tempfile.mkdtemp(), "alerts.json")
        G.deadlines_between = lambda s, e: [dict(x, title=G._TITLE_TAIL.sub("", x["title"]))
                                            for x in evs if s <= x["start"] <= e]
        try:
            first = G.check_deadline_alerts(now)
            self.assertEqual(first, ["Heads up: Lab 3 is due today at 3 PM."])
            self.assertEqual(G.check_deadline_alerts(now), [])          # only once
        finally:
            G.deadlines_between, G._ALERTED_FILE = old

    def test_hold_during_game(self):
        import state
        state.game_active, state.held_messages = "iRacing", []
        try:
            self.assertTrue(state.say_or_hold("Heads up"))
            self.assertEqual(state.held_messages, ["Heads up"])
        finally:
            state.game_active, state.held_messages = None, []
        self.assertFalse(state.say_or_hold("x"))


class RaceSetup(unittest.TestCase):
    def test_apply_and_restore(self):
        import state
        import presence
        import handlers.racing as R

        class Vol:
            level = 1.0
            def GetMasterVolume(self): return self.level
            def SetMasterVolume(self, v, _): self.level = v

        class Sess:
            SimpleAudioVolume = Vol()

        sess = Sess()
        old = (R._discord_sessions, R._spotify, presence.in_discord_call, state.party_mode)
        R._discord_sessions, R._spotify = (lambda: [sess]), (lambda: None)
        presence.in_discord_call = lambda: False
        state.party_mode = False
        try:
            R.apply_setup()
            self.assertTrue(state.party_mode)
            self.assertAlmostEqual(sess.SimpleAudioVolume.level, R.RACE_DISCORD_VOLUME / 100)
            R.apply_setup()                                    # idempotent
            self.assertTrue(R.restore_setup())
            self.assertFalse(state.party_mode)
            self.assertEqual(sess.SimpleAudioVolume.level, 1.0)
            self.assertFalse(R.restore_setup())                # nothing left to undo
        finally:
            R._discord_sessions, R._spotify, presence.in_discord_call, state.party_mode = old
            R._setup = None

    def test_fuel_per_lap_drops_pit_laps(self):
        import handlers.racing as R
        old = R._sampler.fuel_per_lap
        R._sampler.fuel_per_lap = [2.0, 2.1, 1.9, 0.4, 2.0]   # 0.4 = a lap under caution
        try:
            self.assertAlmostEqual(R.fuel_per_lap(), 2.0)
        finally:
            R._sampler.fuel_per_lap = old


class Round2Routing(unittest.TestCase):
    CASES = [
        ("switch to my headphones", ("audio_switch", "headphones")),
        ("use the speakers", ("audio_switch", "speakers")),
        ("play audio through the monitor", ("audio_switch", "monitor")),
        ("what audio device am i using", ("audio_which",)),
        ("what did i copy before that", ("clip_history", "read", 2)),
        ("read my clipboard history", ("clip_history", "list", 1)),
        ("paste the second last thing", ("clip_history", "paste", "second")),
        ("copy back the 3rd thing i copied", ("clip_history", "restore", "3rd")),
        ("clear clipboard history", ("clip_history", "clear", 1)),
        ("read what's on my screen", ("screen_text", "read", "screen")),
        ("read this window", ("screen_text", "read", "window")),
        ("copy the text from this window", ("screen_text", "copy", "window")),
        ("explain this error", ("screen_text", "explain", "window")),
        ("summarize this page", ("summarize_tab", "page")),
        ("what's this video about", ("summarize_tab", "video")),
        ("save this layout as study", ("layout", "save", "study")),
        ("restore my study layout", ("layout", "restore", "study")),
        ("restore my layout", ("layout", "restore", "default")),
        ("delete the study layout", ("layout", "delete", "study")),
        ("what layouts do i have", ("layout", "list", None)),
    ]
    UNCHANGED = [
        ("play music on spotify", "media"), ("switch to light mode", "theme"),
        ("summarize my clipboard", "clipboard_ai"), ("read this", "read_selection"),
        ("what's in my clipboard", "clipboard_read"), ("switch audio", "audio_switch"),
    ]

    def test_routes(self):
        for phrase, want in self.CASES:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase), want)

    def test_unchanged(self):
        for phrase, want in self.UNCHANGED:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase)[0], want)
        self.assertNotEqual(parse_intent("play music on spotify"), ("audio_switch", "spotify"))


class Round2Units(unittest.TestCase):
    def test_audio_matching(self):
        from handlers.system import match_output_device, _device_label
        devs = [("a", "2 - MSI MAG275CQF (AMD High Definition Audio Device)"),
                ("b", "Speakers (Realtek(R) Audio)"),
                ("c", "Headphones (SteelSeries Arctis Pro Game)"),
                ("d", "Headphones (DGM20 USB Microphone)"),
                ("e", "Headset Earphone (SteelSeries Arctis Pro Chat)")]
        for spoken, want in [("headphones", "c"), ("my headset", "c"), ("speakers", "b"),
                             ("the monitor", "a"), ("chat", "e"), ("dgm20", "d")]:
            with self.subTest(spoken=spoken):
                self.assertEqual(match_output_device(spoken, devs)[0], want)
        self.assertIsNone(match_output_device("toaster", devs))
        self.assertEqual(_device_label(devs[0][1]), "MSI MAG275CQF monitor")
        self.assertEqual(_device_label(devs[1][1]), "speakers")

    def test_clipboard_history(self):
        import handlers.clipboard as C
        with C._lock:
            C._history.clear()
        for x in ("one", "two", "three", "two"):
            C.record(x)
        self.assertEqual(C.history(), ["two", "three", "one"])     # re-copy moves to front
        self.assertEqual([C.ordinal(w) for w in ("last", "second", "3rd", "4", None)], [1, 2, 3, 4, 1])
        said, old = [], C.speak
        C.speak = said.append
        try:
            C.handle_clipboard_history("read", 2)
            self.assertIn("three", said[-1])
            C.handle_clipboard_history("read", 9)
            self.assertIn("only have 3", said[-1])
            C.handle_clipboard_history("clear")
            self.assertEqual(C.history(), [])
        finally:
            C.speak = old

    def test_youtube_ids_and_sampling(self):
        from handlers.screen import youtube_id, _sample
        self.assertEqual(youtube_id("https://www.youtube.com/watch?v=dQw4w9WgXcQ&t=5"), "dQw4w9WgXcQ")
        self.assertEqual(youtube_id("https://youtu.be/abc123XYZ"), "abc123XYZ")
        self.assertEqual(youtube_id("https://youtube.com/shorts/abcDEF12345"), "abcDEF12345")
        self.assertIsNone(youtube_id("https://example.com/watch?v=x"))
        long = "a" * 5000 + "MIDDLE" + "b" * 5000 + "END"
        out = _sample(long, 3000)
        self.assertLessEqual(len(out), 3010)
        self.assertIn("MIDDLE", out)
        self.assertTrue(out.endswith("END"))

    def test_layout_names_and_matching(self):
        from handlers.layouts import layout_key, _match
        self.assertEqual(layout_key("my study mode"), "study")
        self.assertEqual(layout_key(None), "default")
        saved = [{"exe": "brave.exe", "title": "YouTube - Brave"}, {"exe": "brave.exe", "title": "Gmail - Brave"},
                 {"exe": "code.exe", "title": "jarvis"}]
        current = [(1, "brave.exe", "Inbox - Gmail - Brave"), (2, "brave.exe", "Lofi - YouTube - Brave")]
        pairs = {h: s["title"] for h, s in _match(saved, current)}
        self.assertEqual(pairs, {2: "YouTube - Brave", 1: "Gmail - Brave"})

class ReviewFixes(unittest.TestCase):
    def test_stt_keeps_ampm_and_domains(self):
        from stt import _clean
        self.assertEqual(_clean("Set an alarm for 7 p.m."), "set an alarm for 7 pm")
        self.assertEqual(_clean("Open example.com."), "open example.com")
        self.assertEqual(_clean("It's 3.5, ok?"), "it's 3.5 ok")
        self.assertEqual(parse_intent(_clean("Set an alarm for 7 p.m."))[0], "alarm")

    def test_lore_filter_keeps_real_tonys(self):
        from handlers.ai_handler import _strip_lore
        reply = "Tony Blair was prime minister in 1999."
        self.assertEqual(_strip_lore(reply, "who was uk prime minister in 1999"), reply)
        self.assertIn("marvel", _strip_lore("The bridge is a marvel of engineering.", "tell me about the bridge"))
        self.assertNotIn("Stark", _strip_lore("As Tony Stark would say, hi. It is sunny.", "weather"))

    def test_ai_router_cannot_close_or_forget(self):
        from handlers.ai_handler import ROUTE_BLOCKED
        for i in ("close_app", "close_sequence", "forget_fact", "tab_close_others"):
            self.assertIn(i, ROUTE_BLOCKED)

    def test_quiz_ignores_commands_with_numbers(self):
        import time
        import state
        from handlers import study
        old = state.quiz
        try:
            state.quiz = {"topic": "hosts", "current": {"q": "?", "a": "62"}, "at": time.time(),
                          "asked": 1, "right": 0}
            for cmd in ("set a timer for 5 minutes", "volume to 10", "remind me in 20 minutes to stretch"):
                self.assertFalse(study.is_quiz_reply(cmd), cmd)
            for ans in ("62", "sixty two", "I think it's 62 hosts", "62 usable hosts", "skip"):
                self.assertTrue(study.is_quiz_reply(ans), ans)
            state.quiz["current"]["a"] = "/26"
            self.assertTrue(study.is_quiz_reply("slash 26"))
        finally:
            state.quiz = old

    def test_discord_chat_match_is_exact(self):
        from handlers.discord_msg import chat_from_title, _same_chat
        self.assertEqual(chat_from_title("@alex - Discord"), "alex")
        self.assertEqual(chat_from_title("Discord | @alex"), "alex")
        self.assertEqual(chat_from_title("(2) #general | Alex's Server - Discord"), "general")
        self.assertTrue(_same_chat("alex", "@Alex - Discord"))
        self.assertFalse(_same_chat("alex", "@alexander - Discord"))
        self.assertFalse(_same_chat("alex", "#general | Alex's Server - Discord"))
        self.assertFalse(_same_chat("alex", "Discord"))

    def test_cancel_deletes_pending_draft(self):
        from unittest import mock
        import state
        import handlers
        old = state.pending_message
        try:
            for app, fn in (("discord", "handle_discord_send_pending"), ("whatsapp", "handle_send_pending")):
                state.pending_message = {"app": app, "to": "x", "text": "hi", "at": 0}
                with mock.patch.object(handlers, fn) as send, mock.patch.object(handlers, "handle_abort"):
                    handlers._dispatch("cancel", *parse_intent("cancel")[:1], [None])
                send.assert_called_once_with(False)
        finally:
            state.pending_message = old

    def test_closing_explorer_never_kills_the_shell(self):
        from unittest import mock
        from handlers import apps
        with mock.patch.object(apps.subprocess, "run") as run, \
                mock.patch.object(apps, "_close_explorer_windows", return_value=0):
            self.assertFalse(apps._close_quietly("explorer"))
        run.assert_not_called()



class WeatherCardAndCutIn(unittest.TestCase):
    _DATA = {
        "current": {"temperature_2m": -3.4, "apparent_temperature": -8.0,
                    "weather_code": 71, "wind_speed_10m": 14.6},
        "daily": {"time": ["2026-12-17", "2026-12-18", "2026-12-19"],
                  "weather_code": [71, 3, 61],
                  "temperature_2m_max": [-1.0, 2.2, 5.0],
                  "temperature_2m_min": [-6.0, -2.0, 1.0],
                  "precipitation_probability_max": [80, None, 40]},
    }

    def test_weather_card_now(self):
        from handlers import info
        card = info._weather_card(self._DATA, "Halifax", "now", "sentence")
        self.assertEqual(card["big"], "\u22123\u00b0")
        self.assertEqual(card["caption"], "Light snow")
        self.assertIn(["FEELS", "\u22128\u00b0"], card["details"])
        self.assertIn(["RAIN", "80%"], card["details"])
        self.assertEqual(len(card["rows"]), 3)
        self.assertEqual(card["rows"][0][0], "TODAY")
        self.assertEqual(card["rows"][1][4], "\u2014")      # missing rain chance
        self.assertEqual(card["text"], "sentence")

    def test_weather_card_tomorrow(self):
        from handlers import info
        card = info._weather_card(self._DATA, "Halifax", "tomorrow", "s")
        self.assertEqual(card["big"], "2\u00b0")
        labels = [d[0] for d in card["details"]]
        self.assertNotIn("FEELS", labels)
        self.assertNotIn("RAIN", labels)                    # tomorrow's chance is unknown

    def test_weather_spoken_when_hud_closed(self):
        from unittest import mock
        from handlers import info
        import hud_bridge
        import tts
        with mock.patch.object(info, "_home_location", return_value={"name": "Halifax", "lat": 1, "lon": 2}), \
                mock.patch.object(info, "_fetch_weather", return_value=self._DATA), \
                mock.patch.object(hud_bridge, "hud_visible", return_value=False), \
                mock.patch.object(tts, "speak") as speak:
            info.handle_weather()
        speak.assert_called_once()

    def test_weather_silent_when_hud_open(self):
        from unittest import mock
        from handlers import info
        import hud_bridge
        with mock.patch.object(info, "_home_location", return_value={"name": "Halifax", "lat": 1, "lon": 2}), \
                mock.patch.object(info, "_fetch_weather", return_value=self._DATA), \
                mock.patch.object(hud_bridge, "hud_visible", return_value=True), \
                mock.patch.object(hud_bridge, "_write_atomic") as write, \
                mock.patch.object(hud_bridge, "publish"), \
                mock.patch("tts.speak") as speak:
            info.handle_weather()
        speak.assert_not_called()
        self.assertTrue(write.call_args[0][0].endswith(".hud_card.json"))

    def test_echo_detection(self):
        import state
        import voice_listener as V
        state._last_spoken = "Minus 3 degrees and light snow in Halifax. High of minus 1."
        self.assertTrue(V._is_echo("light snow in halifax"))
        self.assertTrue(V._is_echo("jarvis light snow in halifax"))
        self.assertFalse(V._is_echo("jarvis play some music"))

    def test_cut_in_supersedes_old_command_thread(self):
        import threading
        import state
        seen = {}

        def old():
            state.bind_command()
            seen["before"] = state.superseded()
            go.wait(2)
            seen["after"] = state.superseded()

        go = threading.Event()
        t = threading.Thread(target=old)
        t.start()
        while "before" not in seen:
            pass
        state.cut_in()
        go.set()
        t.join()
        self.assertFalse(seen["before"])
        self.assertTrue(seen["after"])
        self.assertFalse(state.superseded())     # threads outside a command never are



class ScreenFirstAndBargeIn(unittest.TestCase):
    def test_new_intents(self):
        cases = {
            "read it out": ("card", "read"), "read the card": ("card", "read"),
            "keep that up": ("card", "pin"), "pin that": ("card", "pin"),
            "dismiss": ("card", "hide"), "hide that": ("card", "hide"),
            "close the card": ("card", "hide"),
            "quiet mode": ("quiet_mode", True), "turn on silent mode": ("quiet_mode", True),
            "quiet mode off": ("quiet_mode", False), "talk to me again": ("quiet_mode", False),
            "carry on": ("resume_speech",), "go on": ("resume_speech",),
            "keep going": ("resume_speech",), "continue": ("resume_speech",),
        }
        for phrase, want in cases.items():
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase), want)

    def test_old_meanings_kept(self):
        self.assertEqual(parse_intent("close that"), ("tab_close_current", None))
        self.assertEqual(parse_intent("read that out loud"), ("read_selection",))
        self.assertEqual(parse_intent("pin this window"), ("pin_window", True))
        self.assertEqual(parse_intent("continue playing")[0], "media")
        self.assertEqual(parse_intent("resume the timer")[0], "timer_ctl")

    def test_card_seconds_scale_with_content(self):
        import hud_bridge
        short = hud_bridge.card_seconds({"big": "42"})
        table = hud_bridge.card_seconds({"rows": [["a"]] * 7})
        essay = hud_bridge.card_seconds({"body": "word " * 400})
        self.assertEqual(short, hud_bridge.CARD_MIN_S)
        self.assertGreater(table, short)
        self.assertEqual(essay, hud_bridge.CARD_MAX_S)

    def test_unspoken_part(self):
        import tts
        text = "First sentence here. Second one is a bit longer. Third and last."
        self.assertEqual(tts._unspoken_part(text, 0), text)
        self.assertTrue(tts._unspoken_part(text, 1.6).startswith("Second"))
        self.assertEqual(tts._unspoken_part(text, 60), "")

    def test_barge_command_rules(self):
        import state
        import voice_listener as V
        state._last_spoken = "It is minus three degrees and overcast in Ottawa."
        state.recent_spoken.clear()
        state.party_mode = False
        self.assertTrue(V._barge_command("what's the weather tomorrow"))
        self.assertTrue(V._barge_command("next song"))
        self.assertFalse(V._barge_command("overcast in ottawa"))          # its own echo
        self.assertFalse(V._barge_command("shut down"))                   # power: wake word only
        self.assertFalse(V._barge_command("why is the sky blue"))         # AI question, not a command
        self.assertFalse(V._barge_command("weather"))                     # one word: too easy to mishear
        state.party_mode = True
        self.assertFalse(V._barge_command("what's the weather tomorrow"))  # in a Discord call
        state.party_mode = False

    def test_barge_detector_dips_on_loud_speech(self):
        from unittest import mock
        import state
        import voice_listener as V
        d = V._BargeDetector()
        d.floor = 100
        with mock.patch.object(V.tts, "dip") as dip, mock.patch.object(V.time, "time") as now:
            state.jarvis_speaking = True
            try:
                t = 1000.0
                for _ in range(30):                     # JARVIS's echo ~ 400
                    now.return_value = t
                    d.feed(400)
                    t += 0.064
                dip.assert_not_called()
                for _ in range(3):                      # you, much louder
                    now.return_value = t
                    d.feed(2000)
                    t += 0.064
                dip.assert_called_once()
            finally:
                state.jarvis_speaking = False

    def test_long_ai_answer_goes_to_card(self):
        from unittest import mock
        import handlers
        long = "One. Two. Three. Four sentences make this a long answer."
        with mock.patch.object(handlers, "show_or_say") as show, mock.patch.object(handlers, "speak") as speak:
            handlers._say_answer("why", long)
            handlers._say_answer("why", "Short answer.")
        show.assert_called_once()
        speak.assert_called_once_with("Short answer.")


class Round4Routing(unittest.TestCase):
    CASES = [
        ("record this lecture", ("lecture", "start", "pc")),
        ("record this class from my mic", ("lecture", "start", "mic")),
        ("stop recording the lecture", ("lecture", "stop", None)),
        ("how long have i been recording", ("lecture", "status", None)),
        ("open my lecture notes", ("lecture", "open", None)),
        ("start dictation", ("dictation", True)),
        ("take dictation", ("dictation", True)),
        ("stop dictation", ("dictation", False)),
        ("every weekday at 8 do good morning", ("schedule", "add", "every weekday", "8", "good morning")),
        ("every day at 11 pm run goodnight", ("schedule", "add", "every day", "11 pm", "goodnight")),
        ("at 11 pm run goodnight", ("schedule", "add", None, "11 pm", "goodnight")),
        ("on mondays and fridays at 9 am open discord",
         ("schedule", "add", "on mondays and fridays", "9 am", "open discord")),
        ("what's scheduled", ("schedule", "list", None, None, None)),
        ("cancel the goodnight schedule", ("schedule", "delete", "goodnight", None, None)),
        ("trace route to google.com", ("net_tool", "trace", "google.com", None)),
        ("traceroute 1.1.1.1", ("net_tool", "trace", "1.1.1.1", None)),
        ("dns lookup github.com", ("net_tool", "dns", "github.com", None)),
        ("what's the ip of google dot com", ("net_tool", "dns", "google dot com", None)),
        ("is port 22 open on 192.168.2.1", ("net_tool", "port", "22", "192.168.2.1")),
        ("is port 443 open on google.com", ("net_tool", "port", "443", "google.com")),
        ("who's on my network", ("net_tool", "scan", None, None)),
        ("scan my network", ("net_tool", "scan", None, None)),
        ("tell me when the internet's back", ("net_tool", "watch", None, None)),
        ("tell me when the download finishes", ("downloads", "watch")),
        ("tell me when steam is done downloading", ("downloads", "watch")),
        ("is steam downloading", ("downloads", "status")),
        ("what did i do today", ("screen_time", "today", None)),
        ("screen time this week", ("screen_time", "week", None)),
        ("how long have i been on discord", ("screen_time", "today", "discord")),
        ("find my subnetting assignment", ("find_file", "find", "subnetting assignment")),
        ("where's my resume", ("find_file", "find", "resume")),
        ("search my files for lab report", ("find_file", "find", "lab report")),
        ("open it", ("find_file", "open", None)),
        ("summarise it", ("summarize_file", "last")),
        ("summarise my latest download", ("summarize_file", "latest")),
        ("summarize my subnetting assignment", ("summarize_file", "subnetting assignment")),
        ("turn on f1 alerts", ("f1_alerts", "on")),
        ("f1 alerts off", ("f1_alerts", "off")),
    ]
    UNCHANGED = [
        ("stop recording", "game_capture"), ("start recording", "game_capture"),
        ("resume", "media"), ("find elden ring on steam", "web_search"), ("what's my ping", "ping_test"),
        ("what's my ip", "ip_address"), ("open discord", "open_app"), ("summarize this page", "summarize_tab"),
        ("what did i download", "latest_download"), ("type hello there", "type_text"),
        ("remind me at 5 pm to call mom", "reminder_at"), ("set an alarm for 7 am", "alarm"),
        ("good morning", "briefing"), ("what's the next f1 race", "f1_next"),
        ("how long has my pc been on", "uptime"),
    ]
    TO_AI = ["find my phone", "where's my bus going", "every day is a gift", "what's the capital of france",
             "what's up", "hey", "how are you", "what's good"]

    def test_routes(self):
        for phrase, want in self.CASES:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase), want)

    def test_unchanged(self):
        for phrase, want in self.UNCHANGED:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase)[0], want)

    def test_to_ai(self):
        for phrase in self.TO_AI:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase)[0], "ai")

    def test_schedule_is_never_split(self):
        from intent_parser import split_compound
        self.assertIsNone(split_compound("every day at 8 do good morning and open spotify"))

    def test_ai_cannot_schedule_or_dictate(self):
        from handlers.ai_handler import ROUTE_BLOCKED
        self.assertIn("schedule", ROUTE_BLOCKED)
        self.assertIn("dictation", ROUTE_BLOCKED)


class MissedPhrases(unittest.TestCase):
    """Phrases from the missed-phrase log that now have a rule."""
    CASES = [
        ("what's on this week", ("calendar", "week")),
        ("what do i have today", ("calendar", "today")),
        ("what's on tomorrow", ("calendar", "tomorrow")),
        ("open the budget spreadsheet", ("find_file", "open_named", "budget")),
    ]

    def test_routes(self):
        for phrase, want in self.CASES:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase), want)

    def test_named_file_route_needs_the_name(self):
        from handlers.ai_handler import route_plausible
        self.assertFalse(route_plausible("open the tax return file", "open my resume", "find_file"))
        self.assertTrue(route_plausible("where is the essay i wrote on lincoln", "find my lincoln essay", "find_file"))


class NextEvent(unittest.TestCase):
    def test_wording(self):
        import datetime as dt
        from handlers.agenda import next_event_when
        now = dt.datetime(2026, 12, 20, 13, 0).astimezone()
        ev = lambda d, h=0, all_day=False: {"start": (now.replace(hour=h, minute=0) + dt.timedelta(days=d)),
                                            "all_day": all_day}
        self.assertEqual(next_event_when(ev(8, all_day=True), now), "on Monday December 28, all day")
        self.assertEqual(next_event_when(ev(1, all_day=True), now), "tomorrow, all day")
        self.assertEqual(next_event_when(ev(1, 9), now), "tomorrow at 9 AM")
        self.assertEqual(next_event_when(ev(3, 14), now), "Wednesday at 2 PM")
        self.assertEqual(next_event_when(ev(10, 14), now), "on Wednesday December 30 at 2 PM")
        self.assertEqual(next_event_when({"start": now + dt.timedelta(minutes=20), "all_day": False}, now), "in 20 minutes")


class WolframAnswers(unittest.TestCase):
    def test_tidy_drops_the_timestamp(self):
        from handlers.ai_handler import tidy_wolfram
        self.assertEqual(tidy_wolfram("The distance from Earth to the Moon at 1:34 P.M. Eastern Standard Time, "
                                      "Sunday, December 20, 2026 is about 368295 kilometers"),
                         "The distance from Earth to the Moon is about 368295 kilometers.")
        self.assertEqual(tidy_wolfram("There are about 105 dietary Calories in a banana"),
                         "There are about 105 dietary Calories in a banana.")

    def test_lookup_intents_are_real_intents(self):
        from handlers.ai_handler import LOOKUP_INTENTS, ROUTE_BLOCKED
        self.assertEqual(parse_intent("search for calories in a banana")[0], "web_search")
        self.assertLessEqual(LOOKUP_INTENTS, {"web_search", "wikipedia", "define"})
        self.assertFalse(LOOKUP_INTENTS & ROUTE_BLOCKED)


class BusBoard(unittest.TestCase):
    def test_board_groups_routes_and_directions(self):
        from handlers.transit import bus_board_card
        now = 1_800_000_000.0
        dep = lambda r, h, s, mins, live=True: {"route": r, "headsign": h, "stop": s,
                                                "time": now + mins * 60, "live": live}
        deps = sorted([dep("12", "Downtown", "Main / First", 6), dep("12", "Westgate", "Main / First", 14),
                       dep("12", "Downtown", "Main / First", 27), dep("34", "Hillside", "Oak / Second", 15),
                       dep("34", "University", "Oak / Third", 11, live=False)], key=lambda d: d["time"])
        card = bus_board_card(deps, now)
        self.assertEqual([s["heading"] for s in card["sections"]], ["ROUTE 12", "ROUTE 34"])
        r12 = card["sections"][0]
        self.assertEqual(r12["right"], "MAIN / FIRST \u00b7 5 MIN WALK")    # one stop: in the heading
        self.assertEqual(r12["rows"][0][:3], ["Downtown", {"until": now + 360}, {"until": now + 1620}])
        self.assertEqual(r12["rows"][1][2], "")                              # only one Westgate bus
        r34 = card["sections"][1]
        self.assertEqual(r34["right"], "5 MIN WALK")                         # two stops: in each row
        self.assertEqual(r34["rows"][0][0], "University · Oak / Third")
        self.assertEqual(r34["rows"][0][3]["t"], "SCHED")
        self.assertTrue(card["text"].startswith("The 12 to Downtown in 6 minutes."))


class BusLeave(unittest.TestCase):
    def test_walk_depends_on_stop_distance(self):
        from handlers.transit import walk_seconds
        from config import BUS_DOOR_MINUTES, BUS_WALK_SPEED, BUS_WALK_MINUTES
        self.assertAlmostEqual(walk_seconds({"dist": 450}), (BUS_DOOR_MINUTES + 450 * 1.3 / BUS_WALK_SPEED) * 60)
        self.assertLess(walk_seconds({"dist": 40}), walk_seconds({"dist": 600}))
        self.assertEqual(walk_seconds({"dist": None}), BUS_WALK_MINUTES * 60)

    def test_pick_skips_buses_you_cannot_reach(self):
        from handlers.transit import pick_bus
        now = 1_800_000_000.0
        deps = [{"route": "12", "headsign": "Downtown", "stop": "A", "dist": 600, "time": now + 300, "live": True},
                {"route": "34", "headsign": "Hillside", "stop": "B", "dist": 40, "time": now + 360, "live": True},
                {"route": "12", "headsign": "Westgate", "stop": "A", "dist": 600, "time": now + 900, "live": True},
                {"route": "12", "headsign": "Downtown", "stop": "A", "dist": 600, "time": now + 1500, "live": True}]
        self.assertEqual(pick_bus(deps, now)["route"], "34")                    # the 12 in 5 min is too far
        self.assertEqual(pick_bus(deps, now, "12")["headsign"], "Westgate")
        self.assertEqual(pick_bus(deps, now, "12", "downtown")["time"], now + 1500)
        self.assertIsNone(pick_bus(deps, now, "99"))


class PrayerTimes(unittest.TestCase):
    CASES = [
        ("prayer times", ("prayer_times", None, False)),
        ("what are the prayer times today", ("prayer_times", None, False)),
        ("salah times tomorrow", ("prayer_times", None, True)),
        ("when's the next prayer", ("prayer_times", "next", False)),
        ("how long until the next prayer", ("prayer_times", "next", False)),
        ("when is asr", ("prayer_times", "asr", False)),
        ("what time is isha prayer", ("prayer_times", "isha", False)),
        ("what time is fajr tomorrow", ("prayer_times", "fajr", True)),
        ("what's the time for maghrib", ("prayer_times", "maghrib", False)),
        ("when is zuhr", ("prayer_times", "dhuhr", False)),
        ("when is jummah", ("prayer_times", "jumuah", False)),
        # how it was really said / heard
        ("how long till i issue", ("prayer_times", "isha", False)),
        ("when is asia", ("prayer_times", "isha", False)),
        ("how much time till maghrib", ("prayer_times", "maghrib", False)),
        ("how much time is left until fajr", ("prayer_times", "fajr", False)),
        ("time left for isha", ("prayer_times", "isha", False)),
        ("how long do i have for dhuhr", ("prayer_times", "dhuhr", False)),
        ("when does isha end", ("prayer_times", "isha", False)),
        ("is it isha yet", ("prayer_times", "isha", False)),
        ("has maghrib started", ("prayer_times", "maghrib", False)),
        ("what time is the isha prayer", ("prayer_times", "isha", False)),
        ("how much time until the next prayer", ("prayer_times", "next", False)),
        ("turn on prayer reminders", ("prayer_alerts", "on")),
        ("turn off athan reminders", ("prayer_alerts", "off")),
        ("adhan alerts on", ("prayer_alerts", "on")),
        ("stop prayer reminders", ("prayer_alerts", "off")),
        ("are prayer reminders on", ("prayer_alerts", "status")),
        ("pause music at prayer time", ("prayer_alerts", "music_on")),
        ("pause my music when it's prayer time", ("prayer_alerts", "music_on")),
        ("don't pause music at prayer time", ("prayer_alerts", "music_off")),
        ("stop pausing my music for salah", ("prayer_alerts", "music_off")),
        ("keep the music playing during prayer", ("prayer_alerts", "music_off")),
    ]
    NOT_PRAYER = ["message aisha", "asr", "asia", "i issue", "how much time is left", "how long till christmas", "play maghrib", "what time is it", "when is sunset", "pause music"]

    def test_spoken_mid_game_with_music_paused(self):
        from unittest import mock
        import config, state
        import handlers.prayer as pr
        import handlers.screentime as stime
        said = []
        with mock.patch.object(state, "game_active", True), \
             mock.patch.object(stime, "_idle_seconds", return_value=3600), \
             mock.patch.object(pr, "_pause_music", return_value=True), \
             mock.patch.object(pr, "speak", side_effect=said.append), \
             mock.patch.object(state, "say_or_hold") as hold:
            with mock.patch.object(config, "PRAYER_IN_GAMES", True):
                pr._announce({"pause_music": True}, "It's time for Asr.", "Asr began at 2:05 PM.")
            self.assertEqual(said, ["It's time for Asr. I've paused your music. Say resume when you're done."])
            hold.assert_not_called()
            with mock.patch.object(config, "PRAYER_IN_GAMES", False):
                pr._announce({}, "It's time for Isha.", "Isha began at 5:52 PM.")
            hold.assert_called_once_with("Isha began at 5:52 PM.")
            self.assertEqual(len(said), 1)

    def test_pause_music_only_when_spotify_plays(self):
        from unittest import mock
        import handlers.media as media
        with mock.patch.object(media, "_get_spotify_now_playing", return_value=None), \
             mock.patch.object(media, "_control_spotify") as ctl:
            self.assertFalse(media.pause_music())          # paused already: never toggles it back on
            ctl.assert_not_called()
        with mock.patch.object(media, "_get_spotify_now_playing", return_value="Artist - Song"), \
             mock.patch.object(media, "_control_spotify", return_value=True) as ctl:
            self.assertTrue(media.pause_music())
            ctl.assert_called_once_with("playpause")

    def test_routes(self):
        for phrase, want in self.CASES:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase), want)

    def test_not_prayer(self):
        for phrase in self.NOT_PRAYER:
            with self.subTest(phrase=phrase):
                self.assertNotIn(parse_intent(phrase)[0], ("prayer_times", "prayer_alerts"))

    def test_calculation_matches_published_timetable(self):
        # Toronto, checked against api.aladhan.com (ISNA; standard and Hanafi Asr).
        import datetime as dt
        from handlers.prayer import calc_times
        hm = lambda h: f"{int(h * 60 + 0.5) // 60:02d}:{int(h * 60 + 0.5) % 60:02d}"
        got = {k: hm(v) for k, v in calc_times(dt.date(2026, 12, 20), 43.65, -79.38, -5).items()}
        self.assertEqual(got, {"fajr": "06:20", "sunrise": "07:47", "dhuhr": "12:15",
                               "asr": "14:26", "maghrib": "16:43", "isha": "18:10"})
        got = {k: hm(v) for k, v in calc_times(dt.date(2027, 6, 21), 43.65, -79.38, -4, "ISNA", "hanafi").items()}
        self.assertEqual(got, {"fajr": "03:45", "sunrise": "05:36", "dhuhr": "13:19",
                               "asr": "18:40", "maghrib": "21:03", "isha": "22:53"})

    def test_offsets_shift_only_their_prayer(self):
        import datetime as dt
        from handlers.prayer import times_for
        loc = {"lat": 43.65, "lon": -79.38}
        base = times_for(dt.date(2026, 12, 20), loc, "ISNA", "standard", {})
        moved = times_for(dt.date(2026, 12, 20), loc, "ISNA", "standard", {"fajr": 2, "isha": -3})
        self.assertEqual((moved["fajr"] - base["fajr"]).total_seconds(), 120)
        self.assertEqual((moved["isha"] - base["isha"]).total_seconds(), -180)
        self.assertEqual(moved["asr"], base["asr"])

    def test_high_latitude_has_no_gaps(self):
        import datetime as dt, math
        from handlers.prayer import calc_times
        t = calc_times(dt.date(2027, 6, 21), 60.0, 10.0, 2, "MWL")
        self.assertFalse(any(math.isnan(v) for v in t.values()))
        self.assertLess(t["fajr"], t["sunrise"])
        self.assertLess(t["maghrib"], t["isha"])

    def test_sentence_counts_down_to_start_or_end(self):
        import datetime as dt
        from handlers.prayer import prayer_sentence
        tz = dt.timezone(dt.timedelta(hours=-5))
        day = dt.datetime(2026, 12, 20, tzinfo=tz)       # a Sunday
        hm = {"fajr": (6, 20), "sunrise": (7, 47), "dhuhr": (12, 15), "asr": (14, 26),
              "maghrib": (16, 43), "isha": (18, 10)}
        today = {k: day.replace(hour=h, minute=m) for k, (h, m) in hm.items()}
        tomorrow = {k: v + dt.timedelta(days=1) for k, v in today.items()}
        at = lambda h, m: day.replace(hour=h, minute=m)
        self.assertEqual(prayer_sentence("asr", today, tomorrow, at(12, 35)),
                         "Asr is at 2:26 PM, in 1 hour and 51 minutes.")
        self.assertEqual(prayer_sentence("asr", today, tomorrow, at(15, 0)),
                         "Asr started at 2:26 PM. You have 1 hour and 43 minutes left, until Maghrib at 4:43 PM.")
        self.assertEqual(prayer_sentence("fajr", today, tomorrow, at(7, 0)),
                         "Fajr started at 6:20 AM. You have 47 minutes left, until sunrise at 7:47 AM.")
        self.assertEqual(prayer_sentence("isha", today, tomorrow, at(23, 0)),
                         "Isha started at 6:10 PM. You have 7 hours and 20 minutes left, until Fajr at 6:20 AM.")
        self.assertEqual(prayer_sentence("asr", today, tomorrow, at(17, 0)),
                         "Asr was at 2:26 PM today. Tomorrow it's at 2:26 PM, in 21 hours and 26 minutes.")
        self.assertEqual(prayer_sentence("isha", today, tomorrow, at(1, 0)),
                         "Isha's time is still on. You have 5 hours and 20 minutes left, until Fajr at 6:20 AM.")

    def test_due_alerts_once_and_not_stale(self):
        import datetime as dt
        from handlers.prayer import due_alerts
        tz = dt.timezone(dt.timedelta(hours=-5))
        day = dt.datetime(2026, 12, 18, tzinfo=tz)        # a Friday
        times = {k: day.replace(hour=h, minute=m) for k, (h, m) in
                 {"fajr": (6, 20), "sunrise": (7, 47), "dhuhr": (12, 15), "asr": (14, 26),
                  "maghrib": (16, 43), "isha": (18, 10)}.items()}
        out = due_alerts(times, day.replace(hour=14, minute=27), [], 0)
        self.assertEqual([k for k, *_ in out], ["2026-12-18-asr"])
        self.assertEqual(out[0][1], "It's time for Asr.")
        self.assertEqual(due_alerts(times, day.replace(hour=14, minute=27), ["2026-12-18-asr"], 0), [])
        self.assertEqual(due_alerts(times, day.replace(hour=14, minute=50), [], 0), [])     # too late
        self.assertIn("Jumu'ah", due_alerts(times, day.replace(hour=12, minute=15), [], 0)[0][1])
        pre = due_alerts(times, day.replace(hour=16, minute=33), [], 10)
        self.assertEqual(pre[0][0], "2026-12-18-maghrib-pre")
        self.assertIsNone(pre[0][2])


class StartupWindow(unittest.TestCase):
    """Right after "Online." no wake word is needed — but only for a clear command."""

    def test_only_clear_commands(self):
        import voice_listener as vl
        self.assertTrue(vl._startup_command("what's the weather"))
        self.assertTrue(vl._startup_command("open spotify"))
        for heard in ("what's up", "i'm singing along to this", "type hello", "goodnight"):
            with self.subTest(heard=heard):
                self.assertFalse(vl._startup_command(heard))


class WakePreCheck(unittest.TestCase):
    def test_lenient_wake_match(self):
        import voice_listener as vl
        for heard in ("jarvis open spotify", "hey jervis", "javis what's the weather", "travis set a timer"):
            with self.subTest(heard=heard):
                self.assertTrue(vl._sounds_like_wake(heard))
        for heard in ("i was singing along to the radio", "what's up how was your day", "open the door"):
            with self.subTest(heard=heard):
                self.assertFalse(vl._sounds_like_wake(heard))


class JarvisAsObject(unittest.TestCase):
    def test_wake_word_kept_when_it_is_the_object(self):
        import voice_listener as vl
        self.assertEqual(vl._wake_command("open the file location of jarvis"), "open the file location of jarvis")
        self.assertEqual(vl._wake_command("jarvis file location of jarvis"), "file location of jarvis")
        self.assertEqual(vl._wake_command("jarvis play music"), "play music")
        self.assertEqual(vl._wake_command("play music jarvis"), "play music")
        self.assertEqual(vl._wake_command("jarvis"), "")

    def test_jarvis_folder_phrases(self):
        for heard in ("open the file location of jarvis", "file location of jarvis",
                      "path to jarvis", "directory of jarvis", "open jarvis folder"):
            with self.subTest(heard=heard):
                self.assertEqual(parse_intent(heard), ("open_folder", "jarvis"))


class RoutePlausible(unittest.TestCase):
    def test_guard(self):
        from handlers.ai_handler import route_plausible
        for heard, cmd in (("crank it up", "volume up"), ("fire up discord", "open discord"),
                           ("is it gonna be cold tomorrow", "weather tomorrow"),
                           ("put some music on", "play music")):
            with self.subTest(heard=heard):
                self.assertTrue(route_plausible(heard, cmd))
        for heard, cmd in (("please", "quiet mode"), ("path to jarvis", "show commands"),
                           ("file location to", "show commands")):
            with self.subTest(heard=heard):
                self.assertFalse(route_plausible(heard, cmd))

    def test_real_sentences_trust_the_model(self):
        """No shared word, but a full request: run it — unless it's a known fallback pick."""
        from handlers.ai_handler import route_plausible
        for heard, cmd in (("i need my web browser", "open brave"),
                           ("launch the thing i chat with friends on", "open discord"),
                           ("i want to study without distractions", "start a pomodoro")):
            with self.subTest(heard=heard):
                self.assertTrue(route_plausible(heard, cmd, parse_intent(cmd)[0]))
        for heard, cmd in (("tell me something nice today", "show commands"),
                           ("this song really sucks", "stop"),
                           ("path to jarvis", "show commands")):
            with self.subTest(heard=heard):
                self.assertFalse(route_plausible(heard, cmd, parse_intent(cmd)[0]))

    def test_missed_phrase_log(self):
        import json
        import tempfile
        from unittest import mock
        from handlers import ai_handler
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "ai_misses.jsonl")
            with mock.patch.object(ai_handler, "MISS_LOG", path), \
                 mock.patch.object(ai_handler, "AI_MISS_LOG_MAX", 2):
                ai_handler.log_miss("i need my web browser", "routed", "open brave")
                ai_handler.log_miss("who wrote dune", "answered")
                with open(path, encoding="utf-8") as f:
                    rows = [json.loads(x) for x in f]
                self.assertEqual(rows[0]["cmd"], "open brave")
                self.assertEqual(rows[1]["kind"], "answered")
                self.assertNotIn("cmd", rows[1])
                for i in range(10):                     # trims to the newest lines
                    ai_handler.log_miss(f"phrase number {i} " + "x" * 300, "answered")
                with open(path, encoding="utf-8") as f:
                    self.assertLessEqual(len(f.readlines()), 3)
            with mock.patch.object(ai_handler, "MISS_LOG", path + "2"), \
                 mock.patch.object(ai_handler, "AI_MISS_LOG", False):
                ai_handler.log_miss("off means off", "answered")
                self.assertFalse(os.path.exists(path + "2"))

    def test_ai_cannot_end_the_evening(self):
        from handlers.ai_handler import ROUTE_BLOCKED
        for cmd in ("goodnight", "lock the pc", "turn off the monitors"):
            with self.subTest(cmd=cmd):
                self.assertIn(parse_intent(cmd)[0], ROUTE_BLOCKED)


class SpotifySaveAndShuffle(unittest.TestCase):
    def test_save_phrases(self):
        for heard in ("save this song", "add this song", "keep this track", "save this song if it's new"):
            with self.subTest(heard=heard):
                self.assertEqual(parse_intent(heard), ("spotify_ctl", "save"))
        self.assertEqual(parse_intent("like this song"), ("spotify_ctl", "like"))
        self.assertEqual(parse_intent("add this to my hype playlist"), ("add_to_playlist", "hype"))
        self.assertEqual(parse_intent("save that")[0], "clip")

    def test_shuffle_retries_restriction_violated(self):
        from unittest import mock
        from handlers import media

        class Err(Exception):
            http_status = 403
        calls = []

        class SP:
            def shuffle(self, on, device_id=None):
                calls.append(on)
                if len(calls) < 3:
                    raise Err("Restriction violated")
        with mock.patch.object(media.time, "sleep"):
            media._set_shuffle(SP(), True, "dev", background=False)
        self.assertEqual(calls, [True, True, True])


class NewMessages(unittest.TestCase):
    def test_phrases(self):
        for heard, app in (("any new messages", None), ("whats new messages was sent to me", None),
                           ("do i have any messages on whatsapp", "whatsapp"),
                           ("what's new on whatsapp", "whatsapp"), ("who messaged me on discord", "discord"),
                           ("did anyone message me", None), ("read my messages", None),
                           ("check my discord dms", "discord"), ("any unread texts on whatsapp", "whatsapp")):
            with self.subTest(heard=heard):
                self.assertEqual(parse_intent(heard), ("new_messages", app))

    def test_not_stolen(self):
        self.assertEqual(parse_intent("message alex on whatsapp saying hi")[0], "whatsapp")
        self.assertEqual(parse_intent("message sam on discord saying on in 5")[0], "discord_message")
        self.assertEqual(parse_intent("open my chat with mum on whatsapp")[0], "whatsapp")
        self.assertEqual(parse_intent("what's the news")[0], "world_news")

    def test_parse_toast_and_summary(self):
        from handlers import inbox
        xml = (b'<toast><visual><binding template="ToastGeneric"><text>Alex</text>'
               b'<text>you on tonight?</text><text placement="attribution">via app</text>'
               b'</binding></visual></toast>')
        self.assertEqual(inbox.parse_toast(xml), ("Alex", "you on tonight?"))
        self.assertIsNone(inbox.parse_toast(b"not xml"))
        self.assertTrue(inbox.is_server_message("discord", "sam (#general, Racing Club)"))
        self.assertFalse(inbox.is_server_message("discord", "sam"))
        now = time.time()
        msgs = [{"id": 1, "app": "whatsapp", "title": "Mum", "body": "dinner at 6", "time": now - 120, "server": False},
                {"id": 2, "app": "discord", "title": "sam", "body": "gg", "time": now, "server": False}]
        text, card = inbox.summarise(msgs, 1, None, {})
        self.assertIn("2 new messages", text)
        self.assertIn("Mum on WhatsApp: dinner at 6", text)
        self.assertIn("1 Discord server message", text)
        self.assertEqual(len(card["rows"]), 2)
        text, _ = inbox.summarise([], 0, "whatsapp", {"whatsapp": 2})
        self.assertIn("No new messages on WhatsApp", text)
        self.assertIn("2 unread chats", text)

    def test_reply_alert(self):
        from handlers import inbox
        inbox._awaiting.clear()
        sent = time.time()
        inbox.await_reply("discord", "Alex", "alex")
        msg = lambda i, app, title, t, server=False: {"id": i, "app": app, "title": title,
                                                      "body": "yeah 9pm", "time": t, "server": server}
        # older message, other app, other person, server message: no alert
        self.assertEqual(inbox.reply_alerts([msg(1, "discord", "Alex", sent - 600),
                                             msg(2, "whatsapp", "Alex", sent + 5),
                                             msg(3, "discord", "Sam", sent + 5),
                                             msg(4, "discord", "Alex (#general, Club)", sent + 5, True)],
                                            sent + 6), [])
        alerts = inbox.reply_alerts([msg(5, "discord", "alex", sent + 30)], sent + 31)
        self.assertEqual([line for _, line in alerts], ["alex replied on Discord: yeah 9pm"])
        self.assertEqual(inbox.reply_alerts([msg(6, "discord", "Alex", sent + 40)], sent + 41), [])  # once
        inbox.await_reply("whatsapp", "Mum")
        self.assertEqual(inbox.reply_alerts([msg(7, "whatsapp", "Mum", time.time() + 1)],
                                            time.time() + inbox.REPLY_WATCH_S + 10), [])          # expired


class OwnPlaylistGuess(unittest.TestCase):
    def test_high_means_hype(self):
        from unittest import mock
        from handlers import media
        own = [("hype", "spotify:playlist:H"), ("racing", "spotify:playlist:R"),
               ("japan", "spotify:playlist:J"), ("anime", "spotify:playlist:J"), ("Chill Vibes", "spotify:playlist:C")]
        with mock.patch.object(media, "_own_playlists", return_value=own):
            self.assertEqual(media._match_own_playlist(None, "high", 0.45)["uri"], "spotify:playlist:H")
            self.assertEqual(media._match_own_playlist(None, "racin", 0.45)["uri"], "spotify:playlist:R")
            self.assertEqual(media._match_own_playlist(None, "chill", 0.45)["uri"], "spotify:playlist:C")
            self.assertIsNone(media._match_own_playlist(None, "metallica", 0.45))
            self.assertIsNone(media._match_own_playlist(None, "top hits", 0.75))  # "the top hits playlist": public search


class AuditRegressions(unittest.TestCase):
    def test_reminder_text_is_never_run_as_a_command(self):
        cases = {
            "remind me to open discord in 5 minutes": ("reminder", "5 minutes", "open discord"),
            "remind me in 5 minutes to play music": ("reminder", "5 minutes", "play music"),
            "remind me to check the weather at 5 pm": ("reminder_at", "5 pm", "check the weather"),
            "set a reminder to open steam at 8": ("reminder_at", "8", "open steam"),
            "remind me to search for flights tomorrow": ("reminder_at", None, "search for flights tomorrow"),
        }
        for heard, want in cases.items():
            with self.subTest(heard=heard):
                self.assertEqual(parse_intent(heard), want)

    def test_clipboard_and_news(self):
        self.assertEqual(parse_intent("what did i copy"), ("clip_history", "list", 1))
        for heard in ("any news", "read the news", "what's the news"):
            with self.subTest(heard=heard):
                self.assertEqual(parse_intent(heard)[0], "world_news")

    def test_inbox_watch_thread_keeps_running(self):
        import inspect
        from handlers import inbox
        self.assertNotIn("shutdown_flag", inspect.getsource(inbox._loop))   # an Event: always truthy


class LeftoverFixes(unittest.TestCase):
    def test_restart_an_app(self):
        self.assertEqual(parse_intent("restart discord"), ("restart_app", "discord"))
        self.assertEqual(parse_intent("relaunch spotify"), ("restart_app", "spotify"))
        self.assertEqual(parse_intent("restart my pc")[0], "restart")
        self.assertEqual(parse_intent("restart jarvis")[0], "restart_jarvis")

    def test_next_and_date(self):
        self.assertEqual(parse_intent("next"), ("media", "next"))
        self.assertEqual(parse_intent("what's the date tomorrow"), ("date", 1))
        self.assertEqual(parse_intent("what's the date"), ("date", None))

    def test_bare_power_phrase_asks_first(self):
        from unittest import mock
        import handlers, state
        with mock.patch.object(handlers, "speak") as sp, mock.patch.object(handlers, "handle_restart") as hr:
            handlers._dispatch("can you restart", "restart", [None])
            hr.assert_not_called()
            self.assertEqual(state.pending_action["data"], "restart")
            self.assertIn("Say yes", sp.call_args[0][0])
        state.pending_action = None

    def test_morse(self):
        import morse_code as m
        self.assertEqual(m.encode("SOS"), "... --- ...")
        self.assertEqual(m.decode("... --- ... / .... .."), "SOS HI")
        self.assertEqual(m.from_speech("dot dot dot space three dashes"), "... ---")
        self.assertTrue(m.looks_like_morse("... --- ..."))
        self.assertFalse(m.looks_like_morse("hello"))
        self.assertEqual(parse_intent("translate hello to morse"), ("morse", "encode", "hello"))
        self.assertEqual(parse_intent("open the morse code translator"), ("morse", "open", None))
        self.assertEqual(parse_intent("decode dot dot dot space dash dash dash")[:2], ("morse", "decode"))
        self.assertEqual(parse_intent("translate hello to spanish")[0], "translate")


class SchedulerTests(unittest.TestCase):
    def setUp(self):
        import tempfile
        import handlers.scheduler as sch
        import state
        self.sch, self.state = sch, state
        self._old = sch.FILE
        sch.FILE = os.path.join(tempfile.mkdtemp(), "schedules.json")
        sch._held.clear()

    def tearDown(self):
        self.sch.FILE = self._old
        self.state.game_active = None
        self.sch._held.clear()

    def test_parse_days(self):
        p = self.sch.parse_days
        self.assertEqual(p("every weekday"), [0, 1, 2, 3, 4])
        self.assertEqual(p("every day"), list(range(7)))
        self.assertEqual(p("weekends"), [5, 6])
        self.assertEqual(p("on mondays and fridays"), [0, 4])
        self.assertIsNone(p(None))

    def test_add_and_run_once_per_slot(self):
        now = datetime.datetime(2026, 12, 21, 7, 0)            # a Monday, 7 am
        e = self.sch.add("every weekday", "8", "good morning", now=now)
        self.assertEqual((e["time"], e["days"]), ("08:00", [0, 1, 2, 3, 4]))
        ran = []
        self.sch.tick(now=datetime.datetime(2026, 12, 21, 7, 59), run=ran.append)
        self.assertEqual(ran, [])
        self.sch.tick(now=datetime.datetime(2026, 12, 21, 8, 0, 20), run=ran.append)
        self.sch.tick(now=datetime.datetime(2026, 12, 21, 8, 1), run=ran.append)
        self.assertEqual([r["command"] for r in ran], ["good morning"])
        ran.clear()                                            # Saturday: not a weekday
        self.sch.tick(now=datetime.datetime(2026, 12, 26, 8, 0, 5), run=ran.append)
        self.assertEqual(ran, [])

    def test_one_off_runs_then_disappears(self):
        now = datetime.datetime(2026, 12, 21, 20, 0)
        e = self.sch.add(None, "11 pm", "goodnight", now=now)
        self.assertEqual((e["time"], e["date"]), ("23:00", "2026-12-21"))
        ran = []
        self.sch.tick(now=datetime.datetime(2026, 12, 21, 23, 0, 30), run=ran.append)
        self.assertEqual(len(ran), 1)
        self.assertEqual(self.sch.load(), [])

    def test_held_during_a_game(self):
        self.sch.add("every day", "9 pm", "open spotify", now=datetime.datetime(2026, 12, 21, 12, 0))
        ran = []
        self.state.game_active = "iRacing"
        self.sch.tick(now=datetime.datetime(2026, 12, 21, 21, 0, 10), run=ran.append)
        self.assertEqual(ran, [])
        self.state.game_active = None
        self.sch.tick(now=datetime.datetime(2026, 12, 21, 21, 30), run=ran.append)
        self.assertEqual([r["command"] for r in ran], ["open spotify"])

    def test_refuses_unschedulable(self):
        self.assertIsInstance(self.sch.add("every day", "8", "send it"), str)
        self.assertIsInstance(self.sch.add("every day", "8", "every day at 9 do good morning"), str)


class DictationFormat(unittest.TestCase):
    def test_spacing_and_capitals(self):
        from handlers.dictation import format_phrase, is_stop
        self.assertEqual(format_phrase("Hello there.", "\n"), "Hello there.")
        self.assertEqual(format_phrase("And then I said", "e"), " and then I said")
        self.assertEqual(format_phrase("new line Dear Sam comma", "."), "\nDear Sam,")
        self.assertTrue(is_stop("jarvis stop dictation"))
        self.assertFalse(is_stop("stop"))


class NetworkHelpers(unittest.TestCase):
    def test_spoken_host_and_ports(self):
        from handlers.network import spoken_host, port_number, vendor
        self.assertEqual(spoken_host("google dot com"), "google.com")
        self.assertEqual(spoken_host("192 dot 168 dot 1 dot 1"), "192.168.1.1")
        self.assertEqual((port_number("443"), port_number("ssh"), port_number("99999")), (443, 22, None))
        self.assertEqual(vendor("BA:E1:42:5C:2E:4F"), "private address")    # randomised MAC


class F1Alerts(unittest.TestCase):
    RACE = {"season": "2027", "round": "1", "raceName": "Australian Grand Prix",
            "date": "2027-03-14", "time": "04:00:00Z", "Qualifying": {"date": "2027-03-13", "time": "05:00:00Z"}}

    def test_alert_window(self):
        from handlers.info import f1_sessions, f1_due_alerts
        q = dict(f1_sessions(self.RACE))["QUALIFYING"]
        due = f1_due_alerts(self.RACE, q - datetime.timedelta(minutes=10), [], 15)
        self.assertEqual(len(due), 1)
        self.assertIn("Qualifying for the Australian Grand Prix starts in 10 minutes", due[0][1])
        self.assertEqual(f1_due_alerts(self.RACE, q - datetime.timedelta(minutes=30), [], 15), [])
        self.assertEqual(f1_due_alerts(self.RACE, q - datetime.timedelta(minutes=5), [due[0][0]], 15), [])


class SteamDownloads(unittest.TestCase):
    def test_manifest_states(self):
        import tempfile
        from unittest import mock
        import handlers.downloads as dl
        lib = tempfile.mkdtemp()
        apps = os.path.join(lib, "steamapps")
        os.makedirs(os.path.join(apps, "downloading", "20"))
        for appid, name, flags in (("10", "Idle Game", 4), ("20", "Busy Game", 1026), ("30", "Queued Game", 6)):
            with open(os.path.join(apps, f"appmanifest_{appid}.acf"), "w") as f:
                f.write(f'"AppState"\n{{\n"appid" "{appid}"\n"name" "{name}"\n"StateFlags" "{flags}"\n'
                        f'"BytesToDownload" "100"\n"BytesDownloaded" "40"\n}}\n')
        with mock.patch.object(dl, "steam_libraries", return_value=[lib]):
            active, queued = dl.steam_downloads()
        self.assertEqual([a["name"] for a in active], ["Busy Game"])
        self.assertEqual([a["name"] for a in queued], ["Queued Game"])
        self.assertEqual(dl._nice("C:/x/Unconfirmed 123.crdownload"), "your download")


class ScreenTimeTotals(unittest.TestCase):
    def test_totals_and_names(self):
        import tempfile
        import handlers.screentime as st
        old = (st.FILE, st._days, st._loaded)
        st.FILE, st._days, st._loaded = os.path.join(tempfile.mkdtemp(), "st.json"), {}, True
        try:
            today = datetime.date.today().isoformat()
            st.record("brave.exe", 3600, today)
            st.record("discord.exe", 600, today)
            st.record("brave.exe", 60, (datetime.date.today() - datetime.timedelta(days=1)).isoformat())
            self.assertEqual(st.totals("today"), {"Brave": 3600, "Discord": 600})
            self.assertEqual(st.totals("week")["Brave"], 3660)
            self.assertEqual(st.spoken_time(3900), "1 hour 5 minutes")
        finally:
            st.FILE, st._days, st._loaded = old


class FileSearch(unittest.TestCase):
    def test_find_and_extract(self):
        import tempfile
        import zipfile
        from unittest import mock
        import handlers.files as fl
        root = tempfile.mkdtemp()
        os.makedirs(os.path.join(root, "School", "node_modules"))
        for name in ("Subnetting_Assignment_2.docx", "grocery list.txt", os.path.join("School", "node_modules", "subnetting.js")):
            open(os.path.join(root, name if os.sep in name else os.path.join("School", name)), "w").close()
        doc = os.path.join(root, "School", "Subnetting_Assignment_2.docx")
        with zipfile.ZipFile(doc, "w") as z:
            z.writestr("word/document.xml", "<w:document><w:p><w:t>A /26 has 62 hosts.</w:t></w:p></w:document>")
        with mock.patch.object(fl, "FILE_SEARCH_DIRS", [root]):
            hits = fl.find_files("subnetting assignment")
        self.assertEqual([os.path.basename(h[2]) for h in hits], ["Subnetting_Assignment_2.docx"])
        self.assertEqual(fl.extract_text(doc), "A /26 has 62 hosts.")


class LectureAudio(unittest.TestCase):
    def test_resample_and_notes(self):
        import tempfile
        import numpy as np
        from unittest import mock
        import handlers.lecture as lec
        stereo48 = np.zeros(48000 * 2, dtype=np.int16)          # 1 s of 48 kHz stereo
        self.assertEqual(len(lec._to_16k_mono(stereo48, 48000, 2)), 16000)
        d = tempfile.mkdtemp()
        with mock.patch.object(lec, "LECTURE_DIR", d):
            path = lec.write_notes(datetime.datetime(2026, 12, 18, 10, 0), 50,
                                   [(0, "Hello class."), (70, "That was the intro."), (75, "Subnetting next.")],
                                   "- key point", "pc")
        with open(path, encoding="utf-8") as f:
            text = f.read()
        self.assertIn("**[00:00]** Hello class. That was the intro.", text)
        self.assertIn("## Summary", text)
        self.assertIn("**[01:15]** Subnetting next.", text)


class Reworded(unittest.TestCase):
    """intent_parser._REWORDS: common rewordings handled by the parser, not the AI."""

    CASES = [   # the first tools/ai_bench.py routing set: all used to go to the AI
        ("crank the music up a bit", "volume"), ("it's way too loud in here", "volume"),
        ("pump up the jams", "volume"), ("i can barely hear this", "volume"),
        ("i need my web browser", "open_app"), ("get my code editor up", "open_app"),
        ("launch the thing i chat with friends on", "open_app"),
        ("bring up the game store", "open_app"), ("is it gonna be chilly tomorrow", "weather"),
        ("will i need an umbrella today", "weather"), ("do i need a jacket today", "weather"),
        ("this song sucks", "media"), ("throw on some tunes", "media"),
        ("wake me up in twenty minutes", "timer"),
        ("give me a heads up in ten minutes to check the oven", "reminder"),
        ("ping me in an hour to call mum", "reminder"), ("snap a picture of my screen", "screenshot"),
        ("grab an image of my display", "screenshot"),
        ("how much juice does my laptop have left", "battery"),
        ("let's knock out some studying with a pomodoro", "focus"),
        ("i want to study without distractions", "focus"),
        ("what tune is playing right now", "now_playing"), ("find me that cv document", "find_file"),
        ("where did i save my essay", "find_file"), ("what assignments do i have due", "deadlines"),
        ("what homework is due soon", "deadlines"), ("is bitcoin up today", "crypto"),
        ("is my disk full", "storage"), ("why is my pc so slow", "top_processes"),
        ("switch the theme to dark", "theme"), ("switch it to light mode", "theme"),
        ("turn the lights down on the screen", "brightness"),
        ("the screen is way too bright", "brightness"), ("f1 points table", "f1_standings"),
        ("convert fifty pounds to euros", "currency"), ("how many dollars is a hundred euro", "currency"),
    ]

    def test_reworded_commands(self):
        for phrase, intent in self.CASES:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase)[0], intent)

    def test_slots_and_direction(self):
        self.assertEqual(parse_intent("it's way too loud in here")[1], "down")
        self.assertEqual(parse_intent("its too quiet")[1], "up")
        self.assertEqual(parse_intent("is it gonna be chilly tomorrow")[2], "tomorrow")
        self.assertEqual(parse_intent("ping me in an hour to call mum")[1:], ("an hour", "call mum"))
        self.assertEqual(parse_intent("how many dollars is a hundred euro")[1:3], (100.0, "EUR"))
        self.assertEqual(parse_intent("make the screen darker")[1], "down")

    def test_spoken_numbers(self):
        from intent_parser import _digits, _spoken_number
        self.assertEqual(_spoken_number("a hundred and fifty"), 150)
        self.assertEqual(_spoken_number("twenty five"), 25)
        self.assertIsNone(_spoken_number("a"))
        self.assertEqual(_digits("fifty pounds to euros"), "50 pounds to euros")
        self.assertEqual(_digits("find me a song"), "find me a song")

    def test_questions_still_go_to_the_ai(self):
        for p in ("what's a pomodoro", "i need to study for my exam", "i can hear you",
                  "what is an open port", "how do i open ports on my router", "i need a break",
                  "who wrote pride and prejudice", "what's the difference between ram and storage"):
            with self.subTest(phrase=p):
                self.assertEqual(parse_intent(p)[0], "ai")


class Redo(unittest.TestCase):
    """"try again" runs the last command again — never power, sends, closes or questions."""

    def test_phrases(self):
        for p in ("try again", "try that again", "do that again", "do it again", "redo that",
                  "one more time", "jarvis try again please"):
            with self.subTest(phrase=p):
                self.assertEqual(parse_intent(p)[0], "redo")
        self.assertEqual(parse_intent("play one more time")[0], "spotify_play")

    def test_reruns_last_and_skips_unsafe(self):
        import threading
        from unittest import mock
        import handlers
        import state
        state.last_command = None
        with mock.patch.object(handlers, "_dispatch") as d, \
                mock.patch.object(handlers, "speak") as sp, \
                mock.patch.object(handlers, "_count_use"), \
                mock.patch.object(handlers.hud_bridge, "publish"), \
                mock.patch.object(state, "convo_record"):
            def run(text):        # on its own thread, like the listener (bind_command is per thread)
                th = threading.Thread(target=handlers.process_command, args=(text,))
                th.start()
                th.join()
            run("try again")
            sp.assert_called_once()                       # nothing to redo yet
            run("volume up")
            run("close discord")                          # close_app: never rerun
            d.reset_mock()
            run("try again")
            self.assertEqual(d.call_args[0][:2], ("volume up", "volume"))
        self.assertIn("redo", handlers.ai_handler.ROUTE_BLOCKED)
        state.last_command = None


class StreamedAnswers(unittest.TestCase):
    """AI answers are spoken sentence by sentence; a CMD reply never is."""

    def _run(self, chunks, prompt="tell me about rome"):
        from handlers.ai_handler import _SentenceFeed
        out = []
        f = _SentenceFeed(out.append, prompt)
        for c in chunks:
            f.feed(c)
        f.finish()
        return out, f

    def test_sentences_come_out_as_they_finish(self):
        out, _ = self._run(["Rome is the capital of It", "aly. It was founded, by legend, in 753",
                            " BC. Dr. Smith says J. R. R. Tolkien never went there."])
        self.assertEqual(out, ["Rome is the capital of Italy.",
                               "It was founded, by legend, in 753 BC.",
                               "Dr. Smith says J. R. R. Tolkien never went there."])

    def test_command_replies_are_never_spoken(self):
        for chunks in (["CM", "D: open discord"], ["Sure!\n", "CMD: volume up"], ["cmd: skip"]):
            with self.subTest(chunks=chunks):
                out, f = self._run(chunks)
                self.assertEqual(out, [])
                self.assertTrue(f.stopped)

    def test_short_reply_is_left_to_the_normal_path(self):
        out, f = self._run(["Canberra."])
        self.assertEqual(out, [])
        self.assertFalse(f.started)

    def test_lore_is_scrubbed_per_sentence(self):
        out, _ = self._run(["Happy to help with that one. As Tony Stark would say, ",
                            "genius. Rome has seven hills in total."])
        self.assertEqual(out, ["Happy to help with that one.", "Rome has seven hills in total."])

    def test_prefetch_is_used_once(self):
        import threading
        import tts
        ev = threading.Event()
        ev.set()
        with tts._prefetch_lock:
            tts._prefetched["hello there"] = (ev, ["x.mp3"])
        self.assertEqual(tts._take_prefetched("hello there"), "x.mp3")
        self.assertIsNone(tts._take_prefetched("hello there"))


class OpenPorts(unittest.TestCase):
    """"what ports do i have open" lists this PC's listening sockets (it used to open cmd)."""

    def test_phrases(self):
        for p in ("show me the ports i have opened", "what ports are open", "open ports",
                  "which ports are listening", "what ports do i have open on this pc"):
            with self.subTest(phrase=p):
                self.assertEqual(parse_intent(p), ("net_tool", "listening", None, None))
        self.assertEqual(parse_intent("is port 443 open on google.com")[1], "port")

    def test_listing(self):
        import socket
        from collections import namedtuple
        from unittest import mock
        import psutil
        from handlers import network
        A = namedtuple("A", "ip port")
        C = namedtuple("C", "laddr raddr status type pid")
        conns = [C(A("0.0.0.0", 445), (), psutil.CONN_LISTEN, socket.SOCK_STREAM, 4),
                 C(A("::", 445), (), psutil.CONN_LISTEN, socket.SOCK_STREAM, 4),
                 C(A("127.0.0.1", 6463), (), psutil.CONN_LISTEN, socket.SOCK_STREAM, 50),
                 C(A("192.168.1.5", 50000), A("1.2.3.4", 443), psutil.CONN_ESTABLISHED,
                   socket.SOCK_STREAM, 50)]
        proc = mock.Mock()
        proc.return_value.name.return_value = "Discord.exe"
        with mock.patch.object(psutil, "net_connections", return_value=conns), \
                mock.patch.object(psutil, "Process", proc):
            self.assertEqual(network.listening_ports(),
                             [(445, "TCP", "Discord", True), (6463, "TCP", "Discord", False)])


class MisheardFixes(unittest.TestCase):
    """Phrases that ran the wrong command before."""

    def test_fixed(self):
        cases = {"who are you": "ai", "who is elon musk": "wikipedia",
                 "what's that tune": "identify_music", "dig up my resume": "find_file",
                 "show me my resume": "find_file", "summarise my resume": "summarize_file",
                 "make that my main resume": "find_file",
                 "i want to play some games tonight": "ai", "play some games": "ai",
                 "i want to play rocket league": "steam_game",
                 # music still resumes
                 "resume": "media", "resume the music": "media", "play": "media", "play it": "media"}
        for phrase, intent in cases.items():
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase)[0], intent)
        self.assertEqual(parse_intent("pull up my cv"), ("find_file", "open_named", "cv"))
        self.assertEqual(parse_intent("that's my main cv"), ("find_file", "pin", "cv"))


class MainFiles(unittest.TestCase):
    """"make that my main resume": that file first for 'resume' and 'cv', whatever is newer."""

    def test_pin_comes_first(self):
        import tempfile
        from unittest import mock
        from handlers import files
        with tempfile.TemporaryDirectory() as d:
            old, new = os.path.join(d, "Final_Resume.pdf"), os.path.join(d, "Resume_draft.docx")
            for p in (old, new):
                open(p, "w").close()
            os.utime(old, (1, 1))                             # the main one is older
            with mock.patch.object(files, "FILE_SEARCH_DIRS", [d]), \
                    mock.patch.object(files, "PINS_FILE", os.path.join(d, "pins.json")):
                self.assertEqual(files.find_files("resume")[0][2], new)   # newest wins…
                self.assertEqual(files.set_pin("my CV", old), "resume")
                for q in ("resume", "my resume", "cv"):
                    with self.subTest(q=q):
                        self.assertEqual(files.find_files(q)[0][2], old)  # …until one is main
                self.assertEqual(len(files.find_files("resume")), 2)     # no duplicate
                os.remove(old)
                self.assertEqual(files.find_files("resume")[0][2], new)   # main gone: normal


class PayMaths(unittest.TestCase):
    """Salary questions are worked out exactly; follow-ups keep the last period and hours."""

    def test_parse(self):
        cases = {
            "what would be the yearly salary if i made 35 an hour": ("wage", 35.0, "hour", "year", None),
            "how about 30 an hour": ("wage", 30.0, "hour", None, None),
            "yearly salary at thirty five an hour": ("wage", 35.0, "hour", "year", None),
            "what's 60k a year hourly": ("wage", 60000.0, "year", "hour", None),
            "how much per week is 20 an hour at 37.5 hours a week": ("wage", 20.0, "hour", "week", 37.5),
            "what about monthly": ("wage", None, None, "month", None),
        }
        for phrase, want in cases.items():
            with self.subTest(phrase=phrase):
                self.assertEqual(parse_intent(phrase), want)
        for p in ("i get paid 20 an hour", "what's 35 times 2080", "monthly", "set a timer for 35 minutes"):
            with self.subTest(phrase=p):
                self.assertNotEqual(parse_intent(p)[0], "wage")

    def test_follow_ups(self):
        from unittest import mock
        from handlers import misc
        import state
        said = []
        state.last_wage = None
        with mock.patch.object(misc, "speak", said.append):
            misc.handle_wage(35.0, "hour", "year", None)
            misc.handle_wage(30.0, "hour", None, None)      # how about 30 an hour
            misc.handle_wage(None, None, "month", None)     # what about monthly
            misc.handle_wage(60000.0, "year", "hour", None)
        self.assertEqual(said, ["$35 an hour is about $72,800 a year, at 40 hours a week.",
                                "$30 an hour is about $62,400 a year, at 40 hours a week.",
                                "$30 an hour is about $5,200 a month, at 40 hours a week.",
                                "$60,000 a year is about $28.85 an hour, at 40 hours a week."])
        state.last_wage = None

    def test_changing_hours(self):
        from unittest import mock
        from handlers import misc
        import state
        for p, hrs in (("how about 35 hours a week", 35.0), ("make it 30 hours", 30.0),
                       ("what if i worked 45 hours a week", 45.0)):
            with self.subTest(phrase=p):
                self.assertEqual(parse_intent(p), ("wage", None, None, None, hrs))
        self.assertEqual(parse_intent("what's monthly"), ("wage", None, None, "month", None))
        self.assertEqual(parse_intent("35 an hour at 30 hours a week"), ("wage", 35.0, "hour", None, 30.0))
        said = []
        state.last_wage = None
        with mock.patch.object(misc, "speak", said.append):
            misc.handle_wage(35.0, "hour", "year", None)
            misc.handle_wage(None, None, None, 35.0)        # how about 35 hours a week
            misc.handle_wage(None, None, "month", None)     # what about monthly — keeps 35 h
            misc.handle_wage(30.0, "hour", None, None)      # how about 30 an hour — keeps 35 h, monthly
            misc.handle_wage(60000.0, "year", "hour", None)  # a new question: back to 40 h
        self.assertEqual(said, ["$35 an hour is about $72,800 a year, at 40 hours a week.",
                                "$35 an hour at 35 hours a week is about $63,700 a year, or $5,308 a month.",
                                "$35 an hour is about $5,308 a month, at 35 hours a week.",
                                "$30 an hour is about $4,550 a month, at 35 hours a week.",
                                "$60,000 a year is about $28.85 an hour, at 40 hours a week."])
        state.last_wage = None


class RoutedFollowUps(unittest.TestCase):
    """An AI-routed command keeps your words + what was run in the follow-up history
    (only the catalog phrase made the AI repeat the first sum for every follow-up)."""

    def _run(self, text, reply, second=None):
        import threading
        from unittest import mock
        import handlers
        import state
        replies = iter([reply, second])
        with mock.patch.object(handlers, "ask_ai", lambda *a, **k: next(replies)), \
                mock.patch.object(handlers, "ask_wolfram", lambda q: None), \
                mock.patch.object(handlers, "log_miss"), \
                mock.patch.object(handlers, "_count_use"), \
                mock.patch.object(handlers, "recall_from_question", lambda q: False), \
                mock.patch.object(handlers.hud_bridge, "publish"), \
                mock.patch.object(handlers.hud_bridge, "hud_visible", lambda: False), \
                mock.patch.object(handlers, "speak") as sp, \
                mock.patch.object(handlers, "_say_answer") as say, \
                mock.patch.object(handlers, "handle_calculate", lambda e: __import__("tts").speak("72800.")), \
                mock.patch.object(handlers, "_tts_queue") as hq, \
                mock.patch("tts._tts_queue") as q:
            q.unfinished_tasks = 0
            th = threading.Thread(target=handlers.process_command, args=(text,))
            th.start()
            th.join()
        return sp, say

    def test_history_has_your_words(self):
        import state
        state.convo_end()
        self._run("whats the pay for 35 dollars an hour over 2080 hours", "CMD: what's 35 times 2080")
        hist = state.convo_get_history()
        self.assertEqual(hist[-2], {"role": "user",
                                    "content": "whats the pay for 35 dollars an hour over 2080 hours"})
        self.assertTrue(hist[-1]["content"].startswith("CMD: what's 35 times 2080"))
        state.convo_end()

    def test_invented_command_gets_a_plain_answer(self):
        import state
        state.convo_end()
        sp, say = self._run("tell me something about salaries please",
                            "CMD: convert salary to happiness", "Salaries vary a lot.")
        say.assert_called_once()
        self.assertEqual(say.call_args[0][1], "Salaries vary a lot.")
        state.convo_end()


if __name__ == "__main__":
    unittest.main()
