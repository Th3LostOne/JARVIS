"""Quran verses from AlQuran Cloud (free, no key): "read me ayah 255 of al baqarah",
"verse of the day". The translation is read exactly as fetched, never through the AI."""
import datetime
import difflib
import logging
import re

import requests

from config import QURAN_TRANSLATION
from tts import speak, show_or_say

log = logging.getLogger("JARVIS")
_API = "https://api.alquran.cloud/v1"
MAX_VERSES = 10            # read out in one go

# Number of verses in each surah, with the spellings speech-to-text is likely to give.
SURAHS = [tuple(s.split("|")) for s in (
    "Al-Fatihah|7|fatiha|the opening;Al-Baqarah|286|baqara|bakara|the cow;Ali 'Imran|200|al imran|aal imran|family of imran;"
    "An-Nisa|176|the women;Al-Ma'idah|120|maida|the table;Al-An'am|165|anam|the cattle;Al-A'raf|206|araf|the heights;"
    "Al-Anfal|75|anfal;At-Tawbah|129|tawba|tauba|repentance;Yunus|109|jonah;Hud|123|hood;Yusuf|111|joseph;Ar-Ra'd|43|rad|the thunder;"
    "Ibrahim|52|abraham;Al-Hijr|99|hijr;An-Nahl|128|nahl|the bee;Al-Isra|111|isra|bani israel|the night journey;"
    "Al-Kahf|110|kahf|the cave;Maryam|98|mary|miriam;Ta-Ha|135|taha;Al-Anbiya|112|anbiya|the prophets;Al-Hajj|78|hajj|the pilgrimage;"
    "Al-Mu'minun|118|muminun|the believers;An-Nur|64|noor|the light;Al-Furqan|77|furqan;Ash-Shu'ara|227|shuara|the poets;"
    "An-Naml|93|naml|the ants;Al-Qasas|88|qasas|the stories;Al-Ankabut|69|ankabut|the spider;Ar-Rum|60|room|the romans;"
    "Luqman|34|lukman;As-Sajdah|30|sajda;Al-Ahzab|73|ahzab;Saba|54|sheba;Fatir|45;Ya-Sin|83|yasin|yaseen|ya seen;"
    "As-Saffat|182|saffat;Sad|88|saad|suad;Az-Zumar|75|zumar;Ghafir|85;Fussilat|54;Ash-Shura|53|shura;Az-Zukhruf|89|zukhruf;"
    "Ad-Dukhan|59|dukhan|the smoke;Al-Jathiyah|37|jathiya;Al-Ahqaf|35|ahqaf;Muhammad|38|mohammed;Al-Fath|29|fath|fatah|the victory;"
    "Al-Hujurat|18|hujurat;Qaf|45;Adh-Dhariyat|60|dhariyat;At-Tur|49|tur;An-Najm|62|najm|the star;Al-Qamar|55|qamar|the moon;"
    "Ar-Rahman|78|rahman|the most merciful;Al-Waqi'ah|96|waqia|waqiah;Al-Hadid|29|hadid|the iron;Al-Mujadila|22|mujadila;"
    "Al-Hashr|24|hashr;Al-Mumtahanah|13|mumtahina;As-Saff|14|saff;Al-Jumu'ah|11|jumua|jumuah|friday;Al-Munafiqun|11|munafiqun|the hypocrites;"
    "At-Taghabun|18|taghabun;At-Talaq|12|talaq|divorce;At-Tahrim|12|tahrim;Al-Mulk|30|mulk|moolk;Al-Qalam|52|qalam|the pen;"
    "Al-Haqqah|52|haqqa;Al-Ma'arij|44|maarij;Nuh|28|nooh|noah;Al-Jinn|28|jinn|gin;Al-Muzzammil|20|muzzammil|muzammil;"
    "Al-Muddaththir|56|muddathir|mudassir;Al-Qiyamah|40|qiyama|qiyamah;Al-Insan|31|insan;Al-Mursalat|50|mursalat;An-Naba|40|naba;"
    "An-Nazi'at|46|naziat;Abasa|42;At-Takwir|29|takwir;Al-Infitar|19|infitar;Al-Mutaffifin|36|mutaffifin;Al-Inshiqaq|25|inshiqaq;"
    "Al-Buruj|22|buruj|burooj;At-Tariq|17|tariq;Al-A'la|19|ala|the most high;Al-Ghashiyah|26|ghashiya;Al-Fajr|30|fajr|the dawn;"
    "Al-Balad|20|balad;Ash-Shams|15|shams|the sun;Al-Layl|21|layl|lail|the night;Ad-Duha|11|duha|dhuha;Ash-Sharh|8|sharh|inshirah;"
    "At-Tin|8|teen|the fig;Al-Alaq|19|alaq|alak;Al-Qadr|5|qadr|kadr;Al-Bayyinah|8|bayyina;Az-Zalzalah|8|zalzala|the earthquake;"
    "Al-Adiyat|11|adiyat;Al-Qari'ah|11|qaria;At-Takathur|8|takathur;Al-Asr|3|asr|the time;Al-Humazah|9|humaza;Al-Fil|5|feel|the elephant;"
    "Quraysh|4|quraish;Al-Ma'un|7|maun|maoon;Al-Kawthar|3|kawthar|kauthar|kausar;Al-Kafirun|6|kafirun|kafiroon;An-Nasr|3|nasr;"
    "Al-Masad|5|masad|lahab|al lahab;Al-Ikhlas|4|ikhlas|iklas;Al-Falaq|5|falaq|falak;An-Nas|6|nas|naas|mankind"
).split(";")]

# Well-known verses that stand on their own; one a day, in order.
DAILY = ("2:152 2:153 2:186 2:255 2:286 3:139 3:159 3:173 4:110 5:8 6:59 7:56 8:46 9:51 12:87 13:11 13:28 14:7 "
         "16:97 16:128 17:23 17:80 18:10 20:114 21:87 23:118 24:35 25:63 25:74 28:77 29:69 31:17 31:18 33:41 39:10 "
         "39:53 40:60 41:34 47:7 49:10 49:12 49:13 50:16 51:56 57:4 59:18 64:11 65:2 65:3 67:2 93:5 94:5 94:6 99:7 "
         "103:3 112:1").split()


def _fold(name: str) -> str:
    """"Al-Baqarah", "al baqara" and "albakara" all come out close to each other."""
    s = re.sub(r"[^a-z ]", "", name.lower().replace("-", " ").replace("'", ""))
    s = re.sub(r"^(?:surah|surat|sura|surat al|chapter)\s+", "", s)
    s = re.sub(r"^(?:al|an|ar|as|ash|at|az|ad|adh)\s+", "", s)
    s = s.replace("aa", "a").replace("ee", "i").replace("oo", "u").replace("ck", "q").replace("k", "q")
    return re.sub(r"(.)\1", r"\1", s.replace(" ", "")).rstrip("h")


def find_surah(said: str) -> int | None:
    """Surah number for a spoken name or number, else None."""
    said = said.strip().lower()
    m = re.fullmatch(r"(?:number\s+)?(\d{1,3})", said)
    if m:
        return int(m.group(1)) if 1 <= int(m.group(1)) <= 114 else None
    want = _fold(said)
    if not want:
        return None
    best, score = None, 0.0
    for i, (name, _, *alts) in enumerate(SURAHS, 1):
        for a in (name, *alts):
            have = _fold(a)
            s = 2.0 if have == want else difflib.SequenceMatcher(None, want, have).ratio()
            if s > score:
                best, score = i, s
    return best if score >= (0.8 if len(want) > 4 else 0.86) else None


def daily_ref(day: datetime.date) -> tuple:
    s, a = DAILY[day.toordinal() % len(DAILY)].split(":")
    return int(s), int(a)


def _fetch(surah: int, first: int, last: int) -> list:
    """[(number, translation)]. English only: the Command Center can't lay out right-to-left
    text (Tk puts the words in the wrong order), and a scrambled verse is worse than none."""
    out = []
    for n in range(first, last + 1):
        r = requests.get(f"{_API}/ayah/{surah}:{n}/{QURAN_TRANSLATION}", timeout=12)
        r.raise_for_status()
        out.append((n, r.json()["data"]["text"].strip()))
    return out


def handle_quran(what: str, surah: str | None = None, first: int | None = None, last: int | None = None) -> None:
    lead = ""
    if what == "daily":
        num, first = daily_ref(datetime.date.today())
        last = first
    else:
        num = find_surah(surah or "")
        if not num:
            speak(f"I don't know a surah called {surah}.")
            return
    name, count = SURAHS[num - 1][0], int(SURAHS[num - 1][1])
    if first is None:
        if count > MAX_VERSES:
            speak(f"{name} has {count} verses. Which one? Say, read ayah 1 of {name}.")
            return
        first, last = 1, count
    last = last or first
    if last < first:
        first, last = last, first
    if not 1 <= first <= count or last > count:
        speak(f"{name} only has {count} verses.")
        return
    if last - first >= MAX_VERSES:
        last = first + MAX_VERSES - 1
        lead = f"I'll read the first {MAX_VERSES}. "
    try:
        verses = _fetch(num, first, last)
    except Exception as e:
        log.warning(f"AlQuran Cloud failed: {type(e).__name__}: {e}")
        speak("I couldn't reach the Quran service.")
        return
    where = f"verse {first}" if first == last else f"verses {first} to {last}"
    text = f"{lead}Surah {name}, {where}. " + " ".join(t for _, t in verses)
    card = {"title": name.upper(), "subtitle": f"{num}:{first}" + (f"–{last}" if last != first else ""), "text": text}
    if first == last:
        card["body"] = verses[0][1]
    else:
        card["body"] = "\n".join(f"{n}. {t}" for n, t in verses)
    show_or_say(text, card)
