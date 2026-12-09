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
        ("play", ("media", "playpause")),
        ("play some music", ("media", "playpause")),
        ("play it", ("media", "playpause")),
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
    ]
    # Things that must fall through to the AI rather than hijack a command.
    TO_AI = ["what's wrong with my code", "explain quantum physics", "lapse of judgement",
             "how long until it's done", "is something wrong with the car",
             "how many days till the weekend"]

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


if __name__ == "__main__":
    unittest.main()
