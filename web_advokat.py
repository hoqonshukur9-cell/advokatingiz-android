import os
import re
import io
import json
import sqlite3
import urllib.request
import urllib.error
from fastapi import FastAPI, HTTPException
from fastapi.responses import HTMLResponse, StreamingResponse, Response
from pydantic import BaseModel
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

try:
    import edge_tts
except Exception:
    edge_tts = None

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(APP_DIR, "qonunlar.db")
KEYS_PATH = os.path.join(APP_DIR, "api_kalitlar.txt")

app = FastAPI(title="Advokatingiz AI API")
CACHED_MODELS = []
TTS_CACHE = {}

STOP_WORDS = {
    "menga", "haqida", "togrisida", "to", "grisida", "malumot", "malumotlar",
    "ma", "lumot", "ber", "bering", "nima", "qanday", "qanaqa", "uchun",
    "bilan", "kerak", "mumkin", "ekan", "bor", "yoq", "qilib", "qilsam",
    "boladi", "bo", "ladi", "assalomu", "alaykum", "salom", "iltimos",
    "aytib", "tushuntir", "tushuntiring", "yordam", "savol", "qonun",
    "boyicha", "maslahat", "kechada", "toda", "ket", "ketdim"
}

SYNONYMS = {
    "meros": ["vorislik", "vasiyat", "meros"],
    "voris": ["vorislik", "meros", "vasiyat"],
    "vasiyat": ["vorislik", "meros"],
    "kafil": ["kafillik", "kafil"],
    "aliment": ["aliment"],
    "ajrim": ["nikohdan ajratish", "ajratish", "nikoh"],
    "ajrash": ["nikohdan ajratish", "ajratish", "nikoh"],
    "moshina": ["avtomobil", "transport", "oldi-sotdi"],
    "mashina": ["avtomobil", "transport", "oldi-sotdi"],
    "mib": ["ijro", "undiruv", "ish haqi"],
    "mip": ["ijro", "undiruv", "ish haqi"],
    "kredit": ["kredit", "qarz", "bank"],
    "mehnat": ["mehnat", "ish haqi"],
    "jarima": ["jarima", "huquqbuzarlik"],
    "urish": ["bezorilik", "badanga", "shikast", "zaruriy mudofaa"],
    "urush": ["bezorilik", "badanga", "shikast", "zaruriy mudofaa"],
    "bezori": ["bezorilik", "badanga", "shikast", "zaruriy mudofaa"],
    "bedor": ["bezorilik", "badanga", "shikast", "zaruriy mudofaa"],
    "janjal": ["bezorilik", "badanga", "shikast", "zaruriy mudofaa"],
    "kaltak": ["badanga", "shikast", "bezorilik", "zaruriy mudofaa"],
    "hujum": ["zaruriy mudofaa", "badanga", "shikast", "bezorilik"],
    "jarohat": ["badanga", "shikast", "zaruriy mudofaa"],
    "zarba": ["badanga", "shikast", "zaruriy mudofaa"],
}

BIRLIK = ["", "bir", "ikki", "uch", "to'rt", "besh", "olti", "yetti", "sakkiz", "to'qqiz"]
ONLIK = ["", "o'n", "yigirma", "o'ttiz", "qirq", "ellik", "oltmish", "yetmish", "sakson", "to'qson"]

ABBR_PAIRS = [
    (r"ichki\s+ishlar\s+organ[a-z']*", "IIB", "Ichki ishlar organlari"),
    (r"majburiy\s+ijro\s+byuro[a-z']*", "MIB", "Majburiy ijro byurosi"),
    (r"fuqarolik\s+holati\s+dalolatnoma[a-z']*(?:\s+[a-z']+){0,3}", "FHDYO", "Fuqarolik holati dalolatnomalarini yozish organi"),
    (r"(?:davlat\s+)?yo'l\s+harakati\s+xavfsizligi\s+xizmat[a-z']*", "YHXX", "Yo'l harakati xavfsizligi xizmati"),
    (r"(?:davlat\s+)?yo'l\s+harakati\s+xavfsizligi\s+xizmat[a-z']*", "DYHXX", "Davlat yo'l harakati xavfsizligi xizmati"),
    (r"fuqarolik\s+kodeks[a-z']*", "FK", "Fuqarolik kodeksi"),
    (r"jinoyat-protsessual\s+kodeks[a-z']*", "JPK", "Jinoyat-protsessual kodeksi"),
    (r"jinoyat\s+kodeks[a-z']*", "JK", "Jinoyat kodeksi"),
    (r"oila\s+kodeks[a-z']*", "OK", "Oila kodeksi"),
    (r"mehnat\s+kodeks[a-z']*", "MK", "Mehnat kodeksi"),
    (r"ma'muriy\s+javobgarlik\s+to'g'risidagi\s+kodeks[a-z']*", "MJtK", "Ma'muriy javobgarlik to'g'risidagi kodeks"),
]


def _uch_xona(n: int, bir_yuz: bool = False) -> str:
    parts = []
    yuz = n // 100
    qol = n % 100
    if yuz == 1:
        parts.append("bir yuz" if bir_yuz else "yuz")
    elif yuz > 1:
        parts.append(f"{BIRLIK[yuz]} yuz")
    on = qol // 10
    bir = qol % 10
    if on > 0:
        parts.append(ONLIK[on])
    if bir > 0:
        parts.append(BIRLIK[bir])
    return " ".join(parts)


def son_sozga(n: int) -> str:
    if n < 0:
        return "minus " + son_sozga(-n)
    if n == 0:
        return "nol"
    parts = []
    milliard = n // 1_000_000_000
    n %= 1_000_000_000
    million = n // 1_000_000
    n %= 1_000_000
    ming = n // 1_000
    n %= 1_000
    has_big = bool(milliard or million)

    if milliard:
        parts.append(f"{_uch_xona(milliard)} milliard")
    if million:
        parts.append(f"{_uch_xona(million)} million")
    if ming == 1:
        parts.append("bir ming" if (has_big or n > 0) else "ming")
    elif ming > 1:
        parts.append(f"{_uch_xona(ming)} ming")
    if n:
        parts.append(_uch_xona(n, bir_yuz=bool(has_big or ming)))
    return " ".join(parts)


def tartib_son(n: int) -> str:
    if n <= 0:
        return son_sozga(n)
    s = son_sozga(n)
    if s.endswith("ellik"):
        return s[:-1] + "ginchi"
    if s.endswith(("a", "e", "i", "o", "u")):
        return s + "nchi"
    return s + "inchi"


def lat_to_cyr(word: str) -> str:
    w = word.lower()
    for a, b in [
        ("sh", "ш"), ("ch", "ч"), ("ng", "нг"), ("ya", "я"),
        ("yo", "ё"), ("yu", "ю"), ("ye", "е"), ("o'", "ў"),
        ("o‘", "ў"), ("g'", "ғ"), ("g‘", "ғ"),
    ]:
        w = w.replace(a, b)
    tbl = str.maketrans(
        "abdefghijklmnopqrstuvxyz",
        "абдефгҳижклмнопқрстувхйз",
    )
    return w.translate(tbl)


def clean_text(s: str) -> str:
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", str(s or "")).strip()


def fix_uzbek_typos(text: str) -> str:
    text = re.sub(r"\bAssalay\s+alaykum\b", "Assalomu alaykum", text, flags=re.I)
    text = re.sub(r"\bO['‘’ʻ]?ZRK\b", "O‘zbekiston Respublikasi", text)
    text = re.sub(r"\bsoliar\b", "solidar", text)
    text = re.sub(r"\bSoliar\b", "Solidar", text)
    text = re.sub(r"\bfarli\b", "farqli", text)
    text = re.sub(r"\bjazaviy\b", "jinoiy", text)
    text = re.sub(r"\bJazaviy\b", "Jinoiy", text)
    text = re.sub(r"\bmaddi\s+zarar\b", "moddiy zarar", text, flags=re.I)
    text = re.sub(r"\bJang\s+joyi", "Voqea joyi", text)
    text = re.sub(r"\bjang\s+joyi", "voqea joyi", text)
    text = re.sub(r"\bbosga\b", "boshiga", text, flags=re.I)
    text = re.sub(r"\bbo['‘’ʻ]yiga\b", "bo‘yicha", text)
    text = re.sub(r"\bbo['‘’ʻ]yida\b", "bo‘yicha", text)
    text = re.sub(r"\bmoshina(ni|ga|ning|si|lar)?\b", r"avtomobil\1", text)
    text = re.sub(r"\bMoshina(ni|ga|ning|si|lar)?\b", r"Avtomobil\1", text)
    text = re.sub(r"o['‘’ʻ]rniga\s+qo['‘’ʻ]ya\s+olmaydi", "o‘rnini bosmaydi", text, flags=re.I)
    text = re.sub(r"xizmatini\s+o['‘’ʻ]rnini\s+bosmaydi", "xizmati o‘rnini bosmaydi", text, flags=re.I)
    text = re.sub(r"\bkreditorga\s+huquqlar\b", "kreditorning huquqlari", text, flags=re.I)
    text = re.sub(r"\bKreditorga\s*\(kafillik\s+oluvchi\)", "Kreditor (kafillik oluvchi)", text)
    text = re.sub(r"\bqonuniy\s+nuqtalar\b", "muhim qoidalar", text, flags=re.I)
    text = re.sub(r"(dalolatnomalarini\s+qayd\s+etish\s+organlarida)\s*\(notariusda\)", r"\1 (FHDYO)", text, flags=re.I)
    text = re.sub(r"\bmol-mol\s+ta['‘’ʻ]minoti\b", "moddiy ta’minoti", text, flags=re.I)
    text = re.sub(r"Moliya,\s*Ijro\s*va\s*Bank\s*ishi", "Majburiy ijro byurosi", text, flags=re.I)
    text = re.sub(r"\bgarnizon(ga|ni|dan|i)?\b", "ish haqidan undiruv", text)
    text = re.sub(r"\bGarnizon(ga|ni|dan|i)?\b", "Ish haqidan undiruv", text)

    # Politsiya -> Ichki ishlar organlari (IIB) — takrorlanishsiz!
    text = re.sub(
        r"\b([Pp])olitsiya(ga|ni|ning|da|dan)?\s*\([^)]*(?:Ichki\s+ishlar|IIB)[^)]*\)\s*(ga|ni|ning|da|dan)?",
        lambda m: ("Ichki" if m.group(1).isupper() else "ichki") + " ishlar organlari" + (m.group(2) or m.group(3) or "") + " (IIB)",
        text,
    )
    text = re.sub(
        r"\b([Pp])olitsiya(ga|ni|ning|da|dan)?\b",
        lambda m: ("Ichki" if m.group(1).isupper() else "ichki") + " ishlar organlari" + (m.group(2) or "") + " (IIB)",
        text,
    )
    text = re.sub(
        r"((?:Ichki|ichki)\s+ishlar\s+organlari(?:ga|ni|ning|da|dan)?)(?:\s*\([^)]*(?:IIB|ichki\s+ishlar)[^)]*\))+(?:\s*(ga|ni|ning|da|dan)\b)?",
        lambda m: (m.group(1) if m.group(1).endswith(("ga", "ni", "ning", "da", "dan")) else m.group(1) + (m.group(2) or "")) + " (IIB)",
        text,
    )

    if "kafil" in text.lower():
        text = re.sub(r"\bkamil(ning|dan|ga|ni|lar)?\b", r"kafil\1", text)
        text = re.sub(r"\bKamil(ning|dan|ga|ni|lar)?\b", r"Kafil\1", text)
    return text


def prepare_tts_text(md: str) -> str:
    s = str(md or "")
    s = s.replace("‘", "'").replace("’", "'").replace("ʻ", "'").replace("ʼ", "'").replace("`", "'")
    s = re.sub(r"[\u2010-\u2015\u2212]", "-", s)
    s = re.sub(r"^\s*[-*_]{3,}\s*$", " ", s, flags=re.M)
    s = re.sub(r"^\s*\|?[\s:-]+\|[\s|:-]*$", " ", s, flags=re.M)
    s = s.replace("|", ", ")
    s = re.sub(r"(?m)^\s*\*\s+", "", s)
    s = s.replace("*", "")
    s = re.sub(r"[#>~_]", " ", s)

    # To'liq nom yonida turgan takroriy qisqartmalarni olib tashlash (masalan: "Ichki ishlar organlariga (IIB)" -> "Ichki ishlar organlariga")
    for full_pat, abbr, full_text in ABBR_PAIRS:
        s = re.sub(rf"({full_pat})\s*(?:\([^)]*(?:\b{abbr}\b|{full_pat})[^)]*\)\s*)+", r"\1 ", s, flags=re.I)
        s = re.sub(rf"\b{abbr}(ga|ni|ning|da|dan)?\s*\(\s*{full_pat}\s*\)", lambda m, ft=full_text: ft + (m.group(1) or ""), s, flags=re.I)

    s = re.sub(r"\(\s*(?:GAI|ZAGS)\s*\)", "", s, flags=re.I)

    # Ro'yxat boshidagi raqamlar
    s = re.sub(
        r"(?m)^\s*(?:[-•]\s*)?(\d{1,3})[.)]\s+",
        lambda m: f"{tartib_son(int(m.group(1)))} band. ",
        s,
    )

    def repl_range(m):
        a, b = int(m.group(1)), int(m.group(2))
        w = m.group(3).lower()
        if w.startswith("modda"):
            return f"{tartib_son(a)} moddadan {tartib_son(b)} moddagacha"
        if w.startswith("bob"):
            return f"{tartib_son(a)} bobdan {tartib_son(b)} bobgacha"
        if w.startswith("band"):
            return f"{tartib_son(a)} banddan {tartib_son(b)} bandgacha"
        if w.startswith("qism"):
            return f"{tartib_son(a)} qismdan {tartib_son(b)} qismgacha"
        return f"{tartib_son(a)} dan {tartib_son(b)} gacha {m.group(3)}"

    s = re.sub(
        r"\b(\d{1,6})\s*-\s*(\d{1,6})\s*-?\s*((?:modda|bob|qism|band|yil)[a-z']*)\b",
        repl_range,
        s,
        flags=re.I,
    )

    s = re.sub(
        r"\b(\d{1,6})\s*-\s*((?:modda|bob|bo'lim|qism|band|xatboshi|paragraf|yil|oy|kun|son|tartib|daraja|navbat|turkum|bosqich|o'rin)[a-z']*)\b",
        lambda m: f"{tartib_son(int(m.group(1)))} {m.group(2)}",
        s,
        flags=re.I,
    )

    s = re.sub(
        r"\b(\d{1,6})-([A-Za-z'][A-Za-z']*)\b",
        lambda m: tartib_son(int(m.group(1))) if m.group(2).lower() in ("chi", "inchi", "nchi") else f"{tartib_son(int(m.group(1)))} {m.group(2)}",
        s,
    )

    # Faqat yolg'iz qolgan qisqartmalarni 1 marta to'liq o'qish
    s = re.sub(r"\bO'ZRK\b", "O'zbekiston Respublikasi", s)
    s = re.sub(r"\bO'zR\b", "O'zbekiston Respublikasi", s)
    s = re.sub(r"\bBHM(ning|ga|ni|dan)?\b", lambda m: "bazaviy hisoblash miqdori" + (m.group(1) or ""), s)
    for _, abbr, full_text in ABBR_PAIRS:
        s = re.sub(rf"\b{abbr}(ga|ni|ning|da|dan)?\b", lambda m, ft=full_text: ft + (m.group(1) or ""), s)
    s = re.sub(r"\bF\.I\.Sh\.?", "familiya, ism, sharif", s)
    s = re.sub(r"\bva\s+b\.", "va boshqalar", s)
    s = re.sub(r"\bva\s+h\.k\.", "va hokazo", s)
    s = s.replace("%", " foiz")

    # Ketma-ket bir xil ibora tushib qolsa 1 martaga tushirish
    s = re.sub(r"\b([A-Za-z']+(?:\s+[A-Za-z']+){1,4})(?:[\s,–-]+\1)+\b", r"\1", s, flags=re.I)

    s = re.sub(
        r"\b(\d{1,3}(?:[\s,]\d{3})+)\b",
        lambda m: m.group(1).replace(" ", "").replace(",", ""),
        s,
    )
    s = re.sub(
        r"\b(\d{1,6})[.,](\d{1,2})\b",
        lambda m: f"{son_sozga(int(m.group(1)))} butun {son_sozga(int(m.group(2)))}",
        s,
    )
    s = re.sub(r"\d{1,12}", lambda m: son_sozga(int(m.group(0))), s)

    s = re.sub(r"([OoGg])'", lambda m: m.group(1) + "\u02bb", s)
    s = s.replace("'", "\u2019")

    s = re.sub(r"\n+", ". ", s)
    s = re.sub(r",\s*,+", ", ", s)
    s = re.sub(r"\.\s*\.", ".", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s[:4000]


def load_keys():
    keys = []
    env_keys = os.environ.get("GROQ_API_KEYS", "")
    for k in env_keys.replace(",", "\n").splitlines():
        k = k.strip().strip('"').strip("'")
        if k:
            keys.append(k)
    if os.path.exists(KEYS_PATH):
        with open(KEYS_PATH, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#") and line not in keys:
                    keys.append(line)
    return keys


def fetch_groq_models(api_key: str):
    global CACHED_MODELS
    if CACHED_MODELS:
        return CACHED_MODELS
    try:
        req = urllib.request.Request(
            "https://api.groq.com/openai/v1/models",
            headers={
                "Authorization": f"Bearer {api_key}",
                "User-Agent": "Mozilla/5.0",
            },
        )
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        ids = [m["id"] for m in data.get("data", []) if isinstance(m, dict) and m.get("id")]
        skip = ("whisper", "tts", "guard", "embed", "playai", "orpheus", "safeguard", "compound", "vision")
        chat_ids = [m for m in ids if not any(s in m.lower() for s in skip)]
        priority = [
            "openai/gpt-oss-120b",
            "qwen/qwen3-32b",
            "moonshotai/kimi-k2-instruct",
            "llama-3.3-70b-versatile",
            "meta-llama/llama-4-maverick-17b-128e-instruct",
            "openai/gpt-oss-20b",
            "meta-llama/llama-4-scout-17b-16e-instruct",
            "llama-3.1-8b-instant",
        ]
        ordered = [m for m in priority if m in chat_ids]
        for m in chat_ids:
            if m not in ordered:
                ordered.append(m)
        if ordered:
            CACHED_MODELS = ordered
            return CACHED_MODELS
    except Exception:
        pass
    return [
        "openai/gpt-oss-120b",
        "qwen/qwen3-32b",
        "llama-3.3-70b-versatile",
    ]


class ChatReq(BaseModel):
    savol: str
    yonalish: str = "Barcha qonunlar"


class TtsReq(BaseModel):
    matn: str
    ovoz: str = "uz-UZ-SardorNeural"
    tezlik: str = "+0%"


class CalcReq(BaseModel):
    turi: str
    summa: float
    oy: int = 12
    foiz: float = 24.0
    bola_soni: int = 1


class DocReq(BaseModel):
    organ: str
    sarlavha: str
    fish: str
    manzil: str
    telefon: str = ""
    javobgar: str = ""
    matn: str


def fetch_exact_articles(cur, table: str, specs: list):
    found = []
    for k_pats, num in specs:
        k_cond = " OR ".join(["LOWER(kodeks) LIKE ?"] * len(k_pats))
        m_cond = "(modda LIKE ? OR modda LIKE ? OR modda LIKE ? OR TRIM(modda) = ?)"
        params = [f"%{kp}%" for kp in k_pats] + [f"{num}-modda%", f"{num}-модда%", f"{num}.%", str(num)]
        try:
            cur.execute(
                f"SELECT kodeks, modda, matn FROM {table} WHERE ({k_cond}) AND {m_cond} LIMIT 1",
                params,
            )
            row = cur.fetchone()
            if row:
                found.append(row)
        except Exception:
            pass
    return found


def search_db(query: str, limit: int = 8):
    if not os.path.exists(DB_PATH):
        return []
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    q_low = query.lower().replace("‘", "'").replace("’", "'").replace("ʻ", "'")
    try:
        base_words = [
            w for w in re.findall(r"[0-9A-Za-zА-Яа-яЎўҚқҒғҲҳ]+", q_low)
            if len(w) >= 3 and w not in STOP_WORDS
        ]
        if not base_words:
            base_words = re.findall(r"[0-9A-Za-zА-Яа-яЎўҚқҒғҲҳ]+", q_low)

        expanded = []
        for w in base_words:
            if w not in expanded:
                expanded.append(w)
            for k, vals in SYNONYMS.items():
                if k in w:
                    for v in vals:
                        if v not in expanded:
                            expanded.append(v)
        for w in list(expanded):
            if re.match(r"^[a-z\s-]+$", w):
                cw = lat_to_cyr(w)
                if cw and cw not in expanded:
                    expanded.append(cw)

        cur.execute("SELECT name FROM sqlite_master WHERE type='table'")
        tables = [r[0] for r in cur.fetchall()]
        base_table = "qonunlar" if "qonunlar" in tables else (tables[0] if tables else None)
        fts_table = "qonunlar_fts" if "qonunlar_fts" in tables else None
        src_table = base_table or fts_table
        if not src_table:
            return []

        raw_rows = []
        seen = set()
        priority_keys = set()

        def add_rows(rows, is_priority=False):
            for r in rows:
                key = (clean_text(r[0]), clean_text(r[1]))
                if is_priority:
                    priority_keys.add(key)
                if key not in seen:
                    seen.add(key)
                    raw_rows.append(r)

        # 0. Muammoga mos aniq moddalarni to'g'ridan-to'g'ri bazadan (rasmiy matni va sanksiyasi bilan) olish
        exact_specs = []
        if any(x in q_low for x in ("urish", "urush", "bezori", "bedor", "janjal", "kaltak", "hujum", "jarohat", "shikast", "mudofaa", "zarba")):
            exact_specs.extend([
                (["jinoyat", "жиноят"], 37),
                (["jinoyat", "жиноят"], 104),
                (["jinoyat", "жиноят"], 105),
                (["jinoyat", "жиноят"], 107),
                (["jinoyat", "жиноят"], 109),
                (["jinoyat", "жиноят"], 277),
                (["fuqarolik", "фуқаролик"], 985),
                (["fuqarolik", "фуқаролик"], 1021),
                (["fuqarolik", "фуқаролик"], 1022),
            ])
        if any(x in q_low for x in ("kafil", "kredit", "mib", "mip")):
            exact_specs.extend([
                (["fuqarolik", "фуқаролик"], 292),
                (["fuqarolik", "фуқаролик"], 293),
                (["fuqarolik", "фуқаролик"], 294),
                (["fuqarolik", "фуқаролик"], 295),
                (["fuqarolik", "фуқаролик"], 298),
            ])
        if any(x in q_low for x in ("ajrim", "ajrash", "nikoh", "aliment")):
            exact_specs.extend([
                (["oila", "оила"], 37),
                (["oila", "оила"], 38),
                (["oila", "оила"], 39),
                (["oila", "оила"], 42),
                (["oila", "оила"], 44),
                (["oila", "оила"], 75),
                (["oila", "оила"], 96),
                (["oila", "оила"], 99),
            ])
        if any(x in q_low for x in ("meros", "voris", "vasiyat")):
            exact_specs.extend([
                (["fuqarolik", "фуқаролик"], 1112),
                (["fuqarolik", "фуқаролик"], 1119),
                (["fuqarolik", "фуқаролик"], 1123),
                (["fuqarolik", "фуқаролик"], 1134),
                (["fuqarolik", "фуқаролик"], 1135),
                (["fuqarolik", "фуқаролик"], 1146),
            ])

        if exact_specs:
            add_rows(fetch_exact_articles(cur, src_table, exact_specs), is_priority=True)

        # 1. Modda sarlavhasi bo'yicha qidirish
        if expanded:
            terms = expanded[:6]
            title_conds = " OR ".join(["modda LIKE ?"] * len(terms))
            try:
                cur.execute(
                    f"SELECT kodeks, modda, matn FROM {src_table} WHERE {title_conds} LIMIT 30",
                    [f"%{w}%" for w in terms],
                )
                add_rows(cur.fetchall())
            except Exception:
                pass

            if fts_table:
                fts_q = " OR ".join(f'"{w}"' for w in expanded[:8])
                try:
                    cur.execute(
                        "SELECT kodeks, modda, matn FROM qonunlar_fts WHERE qonunlar_fts MATCH ? ORDER BY bm25(qonunlar_fts) LIMIT 40",
                        (fts_q,),
                    )
                    add_rows(cur.fetchall())
                except Exception:
                    try:
                        cur.execute(
                            "SELECT kodeks, modda, matn FROM qonunlar_fts WHERE qonunlar_fts MATCH ? LIMIT 40",
                            (fts_q,),
                        )
                        add_rows(cur.fetchall())
                    except Exception:
                        pass

            if len(raw_rows) < 6:
                body_conds = " OR ".join(["matn LIKE ?"] * len(terms))
                try:
                    cur.execute(
                        f"SELECT kodeks, modda, matn FROM {src_table} WHERE {body_conds} LIMIT 40",
                        [f"%{w}%" for w in terms],
                    )
                    add_rows(cur.fetchall())
                except Exception:
                    pass

        wants_cultural = any(x in q_low for x in ("madaniy", "tarix", "yodgorlik", "маданий"))
        wants_criminal = any(x in q_low for x in (
            "jinoyat", "qamoq", "tergov", "sudlanuvchi", "жиноят",
            "urish", "urush", "bezori", "bedor", "janjal", "kaltak",
            "hujum", "jarohat", "shikast", "mudofaa", "firibgar", "zarba"
        ))
        wants_civil = any(x in q_low for x in ("meros", "voris", "vasiyat", "kafil", "qarz", "kredit", "shartnoma", "ijara", "mulk", "moshina", "mashina", "avtomobil"))
        wants_family = any(x in q_low for x in ("aliment", "nikoh", "ajrim", "ajrash", "oila", "алимент", "никоҳ"))
        wants_labor = any(x in q_low for x in ("ish", "mehnat", "maosh", "tatil", "меҳнат"))

        scored = []
        for row in raw_rows:
            kodeks = clean_text(row[0])
            modda = clean_text(row[1])
            matn = clean_text(row[2])
            key = (kodeks, modda)
            full_low = f"{kodeks} {modda} {matn}".lower()
            k_low = kodeks.lower()
            m_low = modda.lower()

            if not wants_cultural and ("madaniy meros" in full_low or "маданий мерос" in full_low):
                continue

            score = 100 if key in priority_keys else 0
            for w in expanded:
                if w in m_low:
                    score += 25
                score += min(full_low.count(w), 6) * 2

            if wants_criminal and ("jinoyat" in k_low or "жиноят" in k_low):
                score += 35
            if wants_family and ("oila" in k_low or "оила" in k_low):
                score += 35
            if wants_civil and ("fuqarolik" in k_low or "фуқаролик" in k_low):
                score += 20
            if wants_labor and ("mehnat" in k_low or "меҳнат" in k_low):
                score += 20
            if (wants_civil or wants_family) and not wants_criminal and ("jinoyat" in k_low or "жиноят" in k_low):
                score -= 10

            scored.append((score, {"kodeks": kodeks, "modda": modda, "matn": matn[:1200]}))

        scored.sort(key=lambda x: x[0], reverse=True)
        return [item for _, item in scored[:limit]]
    except Exception:
        return []
    finally:
        conn.close()


def build_topic_notes(prompt: str) -> str:
    p = prompt.lower().replace("‘", "'").replace("’", "'").replace("ʻ", "'")
    notes = []
    if any(x in p for x in ("ajrim", "ajrash", "nikoh", "aliment", "oila", "farzand", "bola")):
        notes.append(
            "- Ajrim (nikohdan ajratish) faqat Oila kodeksi (37–48-moddalar) bilan tartibga solinadi. "
            "FHDYO organi NOTARIUS EMAS. Oila kodeksi 46–48-moddalar ajrimni qayd etish va familiya haqida; "
            "bolalarning yashash joyi Oila kodeksi 75-modda, aliment 96–105-moddalarda."
        )
    if any(x in p for x in ("kafil", "kredit", "mib", "mip", "qarz")):
        notes.append(
            "- Kafillik Fuqarolik kodeksi 292–298-moddalarda (regress huquqi — FK 295-modda). "
            "MIB — 'Majburiy ijro byurosi', faoliyati 'Sud hujjatlari va boshqa organlar hujjatlarini ijro etish to'g'risida'gi Qonun bilan tartibga solinadi (maoshdan ushlab qolish chegarasi 50%)."
        )
    if any(x in p for x in ("meros", "voris", "vasiyat")):
        notes.append(
            "- Meros Fuqarolik kodeksi 1112–1157-moddalarda (qabul qilish muddati 6 oy). "
            "Noloyiq merosxo'rni kechirib vasiyatnoma qoldirish faqat meros qoldiruvchi hayotligida qilinadi."
        )
    if any(x in p for x in ("moshina", "mashina", "avtomobil", "transport")):
        notes.append(
            "- Avtomobilni o'z nomiga o'tkazish: notariusda oldi-sotdi shartnomasi tuziladi, keyin 10 kun ichida YHXX da qayta ro'yxatdan o'tkazilib yangi texpasport olinadi."
        )
    if any(x in p for x in ("urish", "urush", "bezori", "bedor", "janjal", "kaltak", "hujum", "jarohat", "shikast", "mudofaa", "himoya", "zarba")):
        notes.append(
            "- O'zbekiston Jinoyat kodeksida: zaruriy mudofaa — 37-modda; qasddan badanga og'ir shikast yetkazish — 104-modda; "
            "o'rtacha og'ir shikast — 105-modda; zaruriy mudofaa chegarasidan chetga chiqib qasddan og'ir shikast yetkazish — 107-modda; "
            "yengil shikast — 109-modda; bezorilik — 277-modda. "
            "DIQQAT — TESKARI YOZMA: Fuqarolik kodeksi 985-modda = MODDIY ZARAR (umumiy zarar yetkazish), "
            "Fuqarolik kodeksi 1021–1022-moddalar = MA'NAVIY ZARAR! "
            "Bunday holatda avval Ichki ishlar organlariga (102) murojaat qilinadi va sud-tibbiy ekspertiza tayinlanadi."
        )
    return "\n".join(notes)


def ask_groq(prompt: str, context_rows: list):
    global CACHED_MODELS
    keys = load_keys()
    if not keys:
        return "API kalitlar sozlanmagan. Render Environment Variables bo'limida GROQ_API_KEYS ni tekshiring."

    ctx = "\n".join([f"- {r['kodeks']} | {r['modda']}: {r['matn'][:900]}" for r in context_rows])[:6500]
    topic_notes = build_topic_notes(prompt)
    topic_block = f"\nMAVZUGA OID ANIQ ESLATMALAR:\n{topic_notes}\n" if topic_notes else ""

    sys_msg = (
        "Sen O'zbekiston Respublikasi qonunchiligiga ixtisoslashgan tajribali huquqshunos — Advokatingiz AI yordamchisisan.\n"
        "QAT'IY QOIDALAR (BUZISH MUMKIN EMAS):\n"
        "1. Faqat sof, adabiy va bexato o'zbek tilida (lotin alifbosida) yoz. Inglizcha so'z va atamalarni qavs ichida ham MUTLAQO yozma.\n"
        "2. O'zbekiston atamalarini to'g'ri va takrorsiz ishlat: 'Ichki ishlar organlari' (aslo 'Politsiya' deb yozma va '(IIB)' ni ikki marta takrorlama), 'voqea joyi' (jang joyi emas), 'jinoiy javobgarlik' (jazaviy emas), 'moddiy zarar' (maddi emas), 'ish haqidan undiruv' (garnizon emas), 'avtomobil' (moshina emas), 'xizmati o'rnini bosmaydi'.\n"
        "3. MODDA RAQAMI VA JAZO (SANKSIYA) TO'QISH QAT'IY TAQIQLANADI:\n"
        "   - Faqat yuqoridagi 'Baza ma'lumotlari'da yoki pastdagi eslatmalarda berilgan aniq moddalarni keltir. Bazada yo'q va 100% ishonching bo'lmagan modda raqamini ASLO yozma.\n"
        "   - ANIQ JAZO RAQAMLARINI (necha BHM baravar jarima, necha soat jamoat ishlari, necha yil qamoq) FAQAT 'Baza ma'lumotlari' matnida aynan yozilgan bo'lsagina keltir! Agar baza matnida aniq sanksiya raqami berilmagan bo'lsa, ASLO taxminan raqam yozma — shunchaki 'qonunchilikda tegishli jinoiy yoki ma'muriy javobgarlik nazarda tutilgan (aniq jazo miqdori modda matni va sud qarori bilan belgilanadi)' deb yoz!\n"
        "   - Eslatma: majburiy jamoat ishlari hech qachon 'baravar'da emas, faqat SOATda o'lchanadi; jarima esa BHM baravarida o'lchanadi.\n"
        f"{topic_block}"
        "4. Har bir modda yonida kodeks nomini ham yoz. Javobni qisqa, tushunarli sarlavhalar (###) va bandlar bilan tuz. Oxirida bu javob rasmiy advokatlik xizmati o'rnini bosmasligini bir jumlada eslat."
    )
    user_msg = f"Baza ma'lumotlari:\n{ctx or 'Mos modda topilmadi'}\n\nSavol: {clean_text(prompt)}"

    last_err = ""
    for k in keys:
        models = fetch_groq_models(k)
        for model_name in models[:5]:
            payload = {
                "model": model_name,
                "messages": [
                    {"role": "system", "content": sys_msg},
                    {"role": "user", "content": user_msg},
                ],
                "temperature": 0.15,
                "max_tokens": 2400,
            }
            try:
                req = urllib.request.Request(
                    "https://api.groq.com/openai/v1/chat/completions",
                    data=json.dumps(payload).encode("utf-8"),
                    headers={
                        "Authorization": f"Bearer {k}",
                        "Content-Type": "application/json",
                        "User-Agent": "Mozilla/5.0",
                    },
                )
                with urllib.request.urlopen(req, timeout=40) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                    ans = data["choices"][0]["message"]["content"]
                    ans = re.sub(r"<think>.*?</think>", "", ans, flags=re.S).strip()
                    if ans:
                        return fix_uzbek_typos(ans)
            except urllib.error.HTTPError as e:
                body = e.read().decode("utf-8", errors="ignore")
                last_err = f"HTTP {e.code} ({model_name}): {body[:260]}"
                if e.code in (401, 403, 429):
                    break
                CACHED_MODELS = []
                continue
            except Exception as e:
                last_err = f"{model_name}: {str(e)}"
                break
    raise HTTPException(status_code=502, detail=f"Groq xatosi: {last_err}")


@app.api_route("/health", methods=["GET", "HEAD"])
def health():
    return {
        "status": "ok",
        "version": "1.4-verified-legal-tts",
        "db_exists": os.path.exists(DB_PATH),
        "keys_count": len(load_keys()),
        "edge_tts": edge_tts is not None,
    }


@app.post("/api/chat")
def api_chat(req: ChatReq):
    rows = search_db(req.savol)
    answer = ask_groq(req.savol, rows)
    sources = [{"kodeks": r["kodeks"], "modda": r["modda"]} for r in rows]
    return {"javob": answer, "moddalar": sources}


@app.post("/api/tts")
async def api_tts(req: TtsReq):
    if edge_tts is None:
        raise HTTPException(status_code=503, detail="edge-tts o'rnatilmagan. requirements.txt ni tekshiring.")
    clean = prepare_tts_text(req.matn)
    if not clean:
        raise HTTPException(status_code=400, detail="O'qish uchun matn bo'sh.")
    allowed_voices = {"uz-UZ-SardorNeural", "uz-UZ-MadinaNeural"}
    voice = req.ovoz if req.ovoz in allowed_voices else "uz-UZ-SardorNeural"
    allowed_rates = {"-15%", "-10%", "+0%", "+10%", "+15%"}
    rate = req.tezlik if req.tezlik in allowed_rates else "+0%"

    cache_key = (voice, rate, clean)
    if cache_key in TTS_CACHE:
        return Response(content=TTS_CACHE[cache_key], media_type="audio/mpeg")

    try:
        comm = edge_tts.Communicate(clean, voice=voice, rate=rate)
        buf = io.BytesIO()
        async for chunk in comm.stream():
            if chunk.get("type") == "audio":
                buf.write(chunk["data"])
        audio_bytes = buf.getvalue()
        if not audio_bytes:
            raise HTTPException(status_code=502, detail="Ovoz fayli yaratilmadi.")
        if len(TTS_CACHE) >= 40:
            TTS_CACHE.pop(next(iter(TTS_CACHE)))
        TTS_CACHE[cache_key] = audio_bytes
        return Response(content=audio_bytes, media_type="audio/mpeg")
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=502, detail=f"Ovoz xatosi: {str(e)}")


@app.post("/api/calc")
def api_calc(req: CalcReq):
    if req.turi == "aliment":
        ulush = {1: 0.25, 2: 0.33, 3: 0.5}.get(req.bola_soni, 0.5)
        miqdor = round(req.summa * ulush, 2)
        mib_chegara = round(req.summa * 0.5, 2)
        return {"natija": miqdor, "mib_50_foiz": mib_chegara}
    r = (req.foiz / 100.0) / 12.0
    if r <= 0:
        oylik = req.summa / max(1, req.oy)
    else:
        oylik = req.summa * (r * (1 + r) ** req.oy) / ((1 + r) ** req.oy - 1)
    return {"oylik_tolov": round(oylik, 2), "jami": round(oylik * req.oy, 2)}


@app.post("/api/doc")
def api_doc(req: DocReq):
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(14)

    p_organ = doc.add_paragraph(req.organ)
    p_organ.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    p_title = doc.add_paragraph(req.sarlavha)
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph(f"Ariza beruvchi: {req.fish}\nManzil: {req.manzil}\nTel: {req.telefon}")
    if req.javobgar:
        doc.add_paragraph(f"Javobgar / Tashkilot: {req.javobgar}")
    doc.add_paragraph(req.matn)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": "attachment; filename=ariza.docx"},
    )


@app.get("/", response_class=HTMLResponse)
def home():
    return r"""<!doctype html>
<html lang="uz">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Advokatingiz AI</title>
<style>
*{box-sizing:border-box}
body{margin:0;font-family:system-ui,-apple-system,sans-serif;background:#0f172a;color:#e2e8f0}
header{padding:14px 16px;background:#1e293b;font-weight:700;border-bottom:1px solid #334155;text-align:center;font-size:15px}
.tabs{display:flex;gap:6px;padding:10px 12px 0;max-width:780px;margin:auto}
.tab{flex:1;padding:10px 6px;border:1px solid #334155;border-radius:8px;background:#1e293b;color:#cbd5e1;font-weight:600;font-size:13px;cursor:pointer}
.tab.active{background:#2563eb;border-color:#2563eb;color:#fff}
main{padding:10px 12px 18px;max-width:780px;margin:auto}
.panel{display:none}
.panel.active{display:block}
.chat-bar{display:flex;gap:8px;justify-content:space-between;align-items:center;margin-bottom:8px}
.bar-btn{flex:1;padding:9px 12px;font-size:13px;border-radius:8px;background:#1e293b;border:1px solid #334155;color:#e2e8f0;font-weight:600;cursor:pointer}
.bar-btn.new-chat{background:#0f766e;border-color:#0f766e;color:#fff}
.bar-btn.playing{background:#dc2626;border-color:#dc2626;color:#fff}
.bar-btn:disabled{opacity:0.45;cursor:not-allowed}
#box{background:#020617;border:1px solid #334155;border-radius:12px;padding:12px;height:56vh;overflow-y:auto;display:flex;flex-direction:column;gap:12px}
.msg{max-width:92%;padding:12px 14px;border-radius:12px;line-height:1.65;font-size:14.5px;word-wrap:break-word}
.msg.user{align-self:flex-end;background:#2563eb;color:#fff;border-bottom-right-radius:4px}
.msg.ai{align-self:flex-start;background:#111c33;border:1px solid #1e293b;color:#e2e8f0;border-bottom-left-radius:4px;width:96%}
.msg.ai h4{margin:12px 0 6px;color:#60a5fa;font-size:15px}
.msg.ai h4:first-child{margin-top:0}
.msg.ai p{margin:6px 0}
.msg.ai ul,.msg.ai ol{margin:6px 0 6px 20px;padding:0}
.msg.ai li{margin:4px 0}
.msg.ai hr{border:0;border-top:1px solid #334155;margin:12px 0}
.msg.ai blockquote{margin:8px 0;padding:8px 10px;border-left:3px solid #3b82f6;background:#0f172a;border-radius:4px;color:#cbd5e1}
.tbl-wrap{overflow-x:auto;margin:8px 0}
.msg.ai table{width:100%;border-collapse:collapse;font-size:13.5px}
.msg.ai th,.msg.ai td{border:1px solid #334155;padding:7px 9px;text-align:left}
.msg.ai th{background:#1e293b;color:#93c5fd}
.msg-actions{display:flex;gap:8px;margin-bottom:10px;padding-bottom:8px;border-bottom:1px solid #1e293b;flex-wrap:wrap}
.act-btn{padding:6px 12px;font-size:12.5px;border-radius:7px;background:#1e293b;border:1px solid #334155;color:#e2e8f0;cursor:pointer;font-weight:600}
.act-btn.playing{background:#dc2626;border-color:#dc2626;color:#fff}
.src-box{margin-top:10px;padding:8px 10px;background:#0f172a;border:1px solid #334155;border-radius:8px;font-size:12.5px;color:#94a3b8}
.src-box summary{cursor:pointer;font-weight:600;color:#93c5fd}
.src-box ul{margin:6px 0 0 18px;padding:0}
.row{display:flex;gap:8px;margin-top:10px}
input,select,textarea{width:100%;padding:12px;border-radius:8px;border:1px solid #475569;background:#1e293b;color:#fff;font-size:15px}
.row input{flex:1}
button{padding:12px 14px;border:0;border-radius:8px;background:#2563eb;color:#fff;font-weight:600;cursor:pointer}
button.sec{background:#334155}
button:disabled{opacity:0.6;cursor:not-allowed}
.card{background:#020617;border:1px solid #334155;border-radius:10px;padding:14px;display:flex;flex-direction:column;gap:10px}
.res{background:#1e293b;border-radius:8px;padding:12px;white-space:pre-wrap;line-height:1.5}
.info-box{background:#1e293b;border-radius:8px;padding:12px;font-size:14px;line-height:1.6;color:#cbd5e1}
.field-lbl{font-size:13px;color:#94a3b8;margin-bottom:-4px}
.note{font-size:12px;color:#94a3b8;margin-top:10px;text-align:center}
</style>
</head>
<body>
<header>ADVOKATINGIZ AI — O'zbekiston Huquqiy Yordamchisi</header>
<div class="tabs">
  <button class="tab active" onclick="showTab('chat', this)">Maslahat</button>
  <button class="tab" onclick="showTab('calc', this)">Kalkulyator</button>
  <button class="tab" onclick="showTab('doc', this)">Ariza</button>
  <button class="tab" onclick="showTab('settings', this)">Sozlamalar</button>
</div>
<main>
  <div id="tab-chat" class="panel active">
    <div class="chat-bar">
      <button id="topSpeakBtn" class="bar-btn" onclick="speakLatest()" disabled>🔊 Eshitish</button>
      <button class="bar-btn new-chat" onclick="newChat()">➕ Yangi suhbat</button>
    </div>
    <div id="box">
      <div class="msg ai">Assalomu alaykum! Huquqiy savolingizni yozing yoki mikrofon orqali ayting. Javobni eshitish uchun yuqoridagi <b>🔊 Eshitish</b> tugmasini, yangi savolga o‘tish uchun esa <b>➕ Yangi suhbat</b> tugmasini bosing.</div>
    </div>
    <div class="row">
      <input id="q" placeholder="Huquqiy savolingizni yozing..." onkeydown="if(event.key==='Enter') sendQ()">
      <button id="sendBtn" onclick="sendQ()">Yuborish</button>
      <button onclick="voiceQ()" title="Ovozli savol">🎤</button>
    </div>
  </div>

  <div id="tab-calc" class="panel">
    <div class="card">
      <select id="cTuri">
        <option value="aliment">Aliment hisoblash</option>
        <option value="kredit">Kredit oylik to'lov</option>
      </select>
      <input id="cSumma" type="number" placeholder="Summa (so'm): maosh yoki kredit summasi">
      <input id="cBola" type="number" value="1" placeholder="Bola soni (aliment uchun: 1, 2, 3)">
      <input id="cOy" type="number" value="12" placeholder="Muddat (oy, kredit uchun)">
      <input id="cFoiz" type="number" value="24" placeholder="Yillik foiz (%, kredit uchun)">
      <button onclick="runCalc()">Hisoblash</button>
      <div id="calcRes" class="res">Natija shu yerda chiqadi.</div>
    </div>
  </div>

  <div id="tab-doc" class="panel">
    <div class="card">
      <input id="dOrgan" placeholder="Qaysi tashkilot/sudga (masalan: Tuman sudiga)">
      <input id="dSarlavha" value="ARIZA" placeholder="Hujjat sarlavhasi">
      <input id="dFish" placeholder="F.I.Sh.">
      <input id="dManzil" placeholder="Yashash manzilingiz">
      <input id="dTel" placeholder="Telefon raqamingiz">
      <input id="dJavobgar" placeholder="Javobgar / tashkilot (ixtiyoriy)">
      <textarea id="dMatn" rows="4" placeholder="Ariza mazmuni..."></textarea>
      <button onclick="makeDoc()">Word (.docx) yuklab olish</button>
    </div>
  </div>

  <div id="tab-settings" class="panel">
    <div class="card">
      <div class="field-lbl">O‘qish ovozi (sof o‘zbekcha):</div>
      <select id="voiceSel" onchange="saveVoiceSettings()">
        <option value="uz-UZ-SardorNeural">Sardor (Erkak ovozi)</option>
        <option value="uz-UZ-MadinaNeural">Madina (Ayol ovozi)</option>
      </select>
      <div class="field-lbl">O‘qish tezligi:</div>
      <select id="rateSel" onchange="saveVoiceSettings()">
        <option value="-10%">Biroz sekin (dona-dona)</option>
        <option value="+0%">Normal (tavsiya etiladi)</option>
        <option value="+10%">Biroz tez</option>
      </select>
      <button class="sec" onclick="clearChat()">Suhbat tarixini tozalash</button>
      <div class="info-box">
        <b>Ilova haqida</b><br>
        Dastur: Advokatingiz AI (v1.4)<br>
        Muallif: Hoqon Shukur<br><br>
        <b>Maxfiylik va ogohlantirish</b><br>
        Savol va ariza matnlari faqat javob tayyorlash uchun qayta ishlanadi, uchinchi shaxslarga sotilmaydi. Ilova axborot-huquqiy yordamchi bo‘lib, rasmiy advokatlik xizmatini almashtirmaydi.
      </div>
    </div>
  </div>

  <div class="note">Eslatma: Ilova axborot-huquqiy yordamchi vosita bo‘lib, rasmiy advokatlik o‘rnini bosmaydi.</div>
</main>
<script>
const voiceSel = document.getElementById('voiceSel');
const rateSel = document.getElementById('rateSel');
const topSpeakBtn = document.getElementById('topSpeakBtn');
voiceSel.value = localStorage.getItem('adv_voice') || 'uz-UZ-SardorNeural';
rateSel.value = localStorage.getItem('adv_rate') || '+0%';

function saveVoiceSettings() {
  localStorage.setItem('adv_voice', voiceSel.value);
  localStorage.setItem('adv_rate', rateSel.value);
}

const ttsPlayer = new Audio();
const ttsBlobCache = new Map();
let activeBtn = null;
let currentAudioUrl = null;
let ttsAbort = null;
let playSession = 0;
let activeResolve = null;
let lastAiText = '';

function stopSpeech() {
  playSession++;
  if (ttsAbort) {
    ttsAbort.abort();
    ttsAbort = null;
  }
  ttsPlayer.pause();
  ttsPlayer.onended = null;
  ttsPlayer.onerror = null;
  try { ttsPlayer.currentTime = 0; } catch (e) {}
  if (activeResolve) {
    const r = activeResolve;
    activeResolve = null;
    r();
  }
  if (currentAudioUrl) {
    URL.revokeObjectURL(currentAudioUrl);
    currentAudioUrl = null;
  }
  if (activeBtn) {
    activeBtn.textContent = '🔊 Eshitish';
    activeBtn.classList.remove('playing');
    activeBtn = null;
  }
}

function speakLatest() {
  if (!lastAiText) return;
  toggleSpeak(topSpeakBtn, lastAiText);
}

function newChat() {
  stopSpeech();
  lastAiText = '';
  topSpeakBtn.disabled = true;
  document.getElementById('box').innerHTML =
    '<div class="msg ai">Yangi suhbat ochildi. Yangi huquqiy savolingizni yozing yoki mikrofon orqali ayting.</div>';
  const qEl = document.getElementById('q');
  qEl.value = '';
  qEl.focus();
}

function splitTtsChunks(text) {
  const rawLines = String(text || '')
    .split(/\n+/)
    .map(l => l.trim())
    .filter(l => l && !/^[-*_]{3,}$/.test(l) && !/^\|?[\s:-]+\|[\s|:-]*$/.test(l));
  const pieces = [];
  for (const line of rawLines) {
    if (line.length > 260 && !line.startsWith('|')) {
      const sents = line.match(/[^.!?]+[.!?]*/g) || [line];
      for (const s of sents) {
        if (s.trim()) pieces.push(s.trim());
      }
    } else {
      pieces.push(line);
    }
  }
  const chunks = [];
  let buf = '';
  for (const p of pieces) {
    const limit = chunks.length === 0 ? 220 : 520;
    if (buf && (buf.length + p.length + 1) > limit) {
      chunks.push(buf);
      buf = p;
    } else {
      buf = buf ? (buf + '\n' + p) : p;
    }
  }
  if (buf) chunks.push(buf);
  return chunks.length ? chunks : [String(text || '')];
}

async function fetchTtsBlob(chunkText, signal) {
  const key = voiceSel.value + '|' + rateSel.value + '|' + chunkText;
  if (ttsBlobCache.has(key)) return ttsBlobCache.get(key);
  const r = await fetch('/api/tts', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({
      matn: chunkText,
      ovoz: voiceSel.value,
      tezlik: rateSel.value
    }),
    signal
  });
  if (!r.ok) {
    const errTxt = await r.text();
    throw new Error(errTxt || 'Ovoz serveri javob bermadi');
  }
  const blob = await r.blob();
  if (ttsBlobCache.size > 60) {
    const firstKey = ttsBlobCache.keys().next().value;
    ttsBlobCache.delete(firstKey);
  }
  ttsBlobCache.set(key, blob);
  return blob;
}

async function toggleSpeak(btn, rawText) {
  if (activeBtn === btn) {
    stopSpeech();
    return;
  }
  stopSpeech();
  const mySession = playSession;
  activeBtn = btn;
  btn.textContent = '⏳ Ovoz tayyorlanmoqda...';
  btn.classList.add('playing');

  const chunks = splitTtsChunks(rawText);
  ttsAbort = new AbortController();
  const signal = ttsAbort.signal;

  try {
    let nextPromise = fetchTtsBlob(chunks[0], signal);
    for (let i = 0; i < chunks.length; i++) {
      const blob = await nextPromise;
      if (mySession !== playSession) return;
      if (i + 1 < chunks.length) {
        nextPromise = fetchTtsBlob(chunks[i + 1], signal).catch(() => null);
      }
      if (!blob) continue;

      if (currentAudioUrl) {
        URL.revokeObjectURL(currentAudioUrl);
        currentAudioUrl = null;
      }
      currentAudioUrl = URL.createObjectURL(blob);
      ttsPlayer.src = currentAudioUrl;
      btn.textContent = "⏹ To'xtatish";

      await new Promise((resolve, reject) => {
        activeResolve = resolve;
        ttsPlayer.onended = () => { activeResolve = null; resolve(); };
        ttsPlayer.onerror = () => { activeResolve = null; reject(new Error('Audio ijro etilmadi')); };
        const p = ttsPlayer.play();
        if (p && typeof p.catch === 'function') {
          p.catch((e) => { activeResolve = null; reject(e); });
        }
      });
      if (mySession !== playSession) return;
    }
    stopSpeech();
  } catch (err) {
    if (mySession === playSession && err && err.name !== 'AbortError') {
      stopSpeech();
      alert("Ovozni yuklashda xatolik: " + err.message);
    }
  }
}

function cleanCopyText(md) {
  return String(md || '')
    .replace(/^\s*[-*_]{3,}\s*$/gm, '')
    .replace(/[#*>`_~|]/g, '')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function escHtml(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function inlineMd(s) {
  return s
    .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
    .replace(/\*(.+?)\*/g, '<em>$1</em>')
    .replace(/`(.+?)`/g, '<code>$1</code>');
}

function renderMd(md) {
  const lines = escHtml(md).split('\n');
  let html = '';
  let inUl = false;
  let inOl = false;
  let olCounter = 0;
  let i = 0;

  function closeLists() {
    if (inUl) { html += '</ul>'; inUl = false; }
    if (inOl) { html += '</ol>'; inOl = false; }
  }

  while (i < lines.length) {
    const line = lines[i].trim();

    if (!line) {
      closeLists();
      i++;
      continue;
    }

    if (/^[-*_]{3,}$/.test(line)) {
      closeLists();
      olCounter = 0;
      html += '<hr>';
      i++;
      continue;
    }

    if (line.startsWith('|') && i + 1 < lines.length && /^\|?[\s:-]+\|/.test(lines[i + 1].trim())) {
      closeLists();
      olCounter = 0;
      const headCells = line.split('|').map(c => c.trim()).filter(Boolean);
      html += '<div class="tbl-wrap"><table><thead><tr>' + headCells.map(c => '<th>' + inlineMd(c) + '</th>').join('') + '</tr></thead><tbody>';
      i += 2;
      while (i < lines.length && lines[i].trim().startsWith('|')) {
        const rowCells = lines[i].trim().split('|').map(c => c.trim()).filter(Boolean);
        html += '<tr>' + rowCells.map(c => '<td>' + inlineMd(c) + '</td>').join('') + '</tr>';
        i++;
      }
      html += '</tbody></table></div>';
      continue;
    }

    if (/^#{1,4}\s+/.test(line)) {
      closeLists();
      olCounter = 0;
      html += '<h4>' + inlineMd(line.replace(/^#{1,4}\s+/, '')) + '</h4>';
      i++;
      continue;
    }

    if (line.startsWith('&gt;')) {
      closeLists();
      html += '<blockquote>' + inlineMd(line.replace(/^&gt;\s*/, '')) + '</blockquote>';
      i++;
      continue;
    }

    if (/^[-*•]\s+/.test(line)) {
      if (inOl) { html += '</ol>'; inOl = false; }
      if (!inUl) { html += '<ul>'; inUl = true; }
      html += '<li>' + inlineMd(line.replace(/^[-*•]\s+/, '')) + '</li>';
      i++;
      continue;
    }

    const olMatch = line.match(/^(\d+)\.\s+(.*)$/);
    if (olMatch) {
      if (inUl) { html += '</ul>'; inUl = false; }
      const rawNum = parseInt(olMatch[1], 10);
      const num = (rawNum === 1 && olCounter > 0) ? (olCounter + 1) : rawNum;
      if (!inOl) { html += '<ol start="' + num + '">'; inOl = true; }
      olCounter = num;
      html += '<li>' + inlineMd(olMatch[2]) + '</li>';
      i++;
      continue;
    }

    closeLists();
    html += '<p>' + inlineMd(line) + '</p>';
    i++;
  }
  closeLists();
  return html;
}

function clearChat() {
  newChat();
}

function showTab(name, btn) {
  stopSpeech();
  document.querySelectorAll('.panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
  document.getElementById('tab-' + name).classList.add('active');
  btn.classList.add('active');
}

async function sendQ(custom) {
  const el = document.getElementById('q');
  const btn = document.getElementById('sendBtn');
  const box = document.getElementById('box');
  const q = (custom || el.value || '').trim();
  if (!q) return;

  stopSpeech();
  const uDiv = document.createElement('div');
  uDiv.className = 'msg user';
  uDiv.textContent = q;
  box.appendChild(uDiv);

  const aDiv = document.createElement('div');
  aDiv.className = 'msg ai';
  aDiv.textContent = '⏳ Javob tayyorlanmoqda...';
  box.appendChild(aDiv);
  box.scrollTop = box.scrollHeight;

  if (!custom) el.value = '';
  btn.disabled = true;

  try {
    const r = await fetch('/api/chat', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({savol: q})
    });
    const d = await r.json();
    const javob = d.javob || d.detail || 'Xatolik yuz berdi.';
    lastAiText = javob;
    topSpeakBtn.disabled = false;

    const actions = document.createElement('div');
    actions.className = 'msg-actions';

    const speakBtn = document.createElement('button');
    speakBtn.className = 'act-btn';
    speakBtn.textContent = '🔊 Eshitish';
    speakBtn.onclick = () => toggleSpeak(speakBtn, javob);

    const copyBtn = document.createElement('button');
    copyBtn.className = 'act-btn';
    copyBtn.textContent = '📋 Nusxalash';
    copyBtn.onclick = () => {
      navigator.clipboard.writeText(cleanCopyText(javob));
      copyBtn.textContent = '✅ Nusxalandi';
      setTimeout(() => copyBtn.textContent = '📋 Nusxalash', 1500);
    };

    actions.appendChild(speakBtn);
    actions.appendChild(copyBtn);

    const bodyDiv = document.createElement('div');
    bodyDiv.innerHTML = renderMd(javob);

    aDiv.innerHTML = '';
    aDiv.appendChild(actions);
    aDiv.appendChild(bodyDiv);

    if (Array.isArray(d.moddalar) && d.moddalar.length > 0) {
      const det = document.createElement('details');
      det.className = 'src-box';
      const itemsHtml = d.moddalar
        .map(m => '<li><b>' + escHtml(m.kodeks) + '</b> — ' + escHtml(m.modda) + '</li>')
        .join('');
      det.innerHTML = '<summary>📚 Baza manbalari (' + d.moddalar.length + ' ta tekshirilgan modda)</summary><ul>' + itemsHtml + '</ul>';
      aDiv.appendChild(det);
    }

    aDiv.scrollIntoView({behavior: 'smooth', block: 'start'});
  } catch (err) {
    aDiv.textContent = 'Ulanish xatosi: ' + err.message;
  } finally {
    btn.disabled = false;
  }
}

function voiceQ() {
  stopSpeech();
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!SR) {
    alert("Brauzer ovozli qidiruvni qo'llamaydi.");
    return;
  }
  const rec = new SR();
  rec.lang = 'uz-UZ';
  rec.onresult = (e) => sendQ(e.results[0][0].transcript);
  rec.start();
}

async function runCalc() {
  const resEl = document.getElementById('calcRes');
  resEl.textContent = "Hisoblanmoqda...";
  try {
    const body = {
      turi: document.getElementById('cTuri').value,
      summa: parseFloat(document.getElementById('cSumma').value || 0),
      bola_soni: parseInt(document.getElementById('cBola').value || 1),
      oy: parseInt(document.getElementById('cOy').value || 12),
      foiz: parseFloat(document.getElementById('cFoiz').value || 24)
    };
    const r = await fetch('/api/calc', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify(body)
    });
    const d = await r.json();
    if (body.turi === 'aliment') {
      resEl.textContent = "Oylik aliment: " + Number(d.natija).toLocaleString() + " so'm\nMIB 50% chegara: " + Number(d.mib_50_foiz).toLocaleString() + " so'm";
    } else {
      resEl.textContent = "Oylik to'lov: " + Number(d.oylik_tolov).toLocaleString() + " so'm\nJami to'lov: " + Number(d.jami).toLocaleString() + " so'm";
    }
  } catch (err) {
    resEl.textContent = "Xato: " + err.message;
  }
}

async function makeDoc() {
  const body = {
    organ: document.getElementById('dOrgan').value || "Tegishli idoraga",
    sarlavha: document.getElementById('dSarlavha').value || "ARIZA",
    fish: document.getElementById('dFish').value || "",
    manzil: document.getElementById('dManzil').value || "",
    telefon: document.getElementById('dTel').value || "",
    javobgar: document.getElementById('dJavobgar').value || "",
    matn: document.getElementById('dMatn').value || ""
  };
  const r = await fetch('/api/doc', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify(body)
  });
  const blob = await r.blob();
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'ariza.docx';
  a.click();
}
</script>
</body>
</html>"""
