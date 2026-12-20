import os
import re
import io
import json
import sqlite3
import urllib.request
import urllib.error
from fastapi import FastAPI, HTTPException
from fastapi.responses import HTMLResponse, StreamingResponse
from pydantic import BaseModel
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(APP_DIR, "qonunlar.db")
KEYS_PATH = os.path.join(APP_DIR, "api_kalitlar.txt")

app = FastAPI(title="Advokatingiz AI API")
CACHED_MODELS = []

STOP_WORDS = {
    "menga", "haqida", "malumot", "ma", "lumot", "ber", "bering",
    "nima", "qanday", "qanaqa", "uchun", "bilan", "kerak", "mumkin",
    "ekan", "bor", "yoq", "qilib", "qilsam", "boladi", "bo", "ladi",
    "assalomu", "alaykum", "salom", "iltimos", "aytib", "tushuntir"
}


def clean_text(s: str) -> str:
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", str(s or "")).strip()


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
        skip = ("whisper", "tts", "guard", "embed", "playai", "orpheus", "safeguard", "compound")
        chat_ids = [m for m in ids if not any(s in m.lower() for s in skip)]
        priority = [
            "llama-3.3-70b-versatile",
            "meta-llama/llama-4-maverick-17b-128e-instruct",
            "meta-llama/llama-4-scout-17b-16e-instruct",
            "qwen/qwen3-32b",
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
        "llama-3.3-70b-versatile",
        "meta-llama/llama-4-scout-17b-16e-instruct",
        "llama-3.1-8b-instant",
    ]


class ChatReq(BaseModel):
    savol: str
    yonalish: str = "Barcha qonunlar"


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


def search_db(query: str, limit: int = 5):
    if not os.path.exists(DB_PATH):
        return []
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    rows = []
    try:
        words = [
            w for w in re.findall(r"[0-9A-Za-zА-Яа-яЎўҚқҒғҲҳ]+", query.lower())
            if len(w) >= 2 and w not in STOP_WORDS
        ]
        if not words:
            words = re.findall(r"[0-9A-Za-zА-Яа-яЎўҚқҒғҲҳ]+", query.lower())

        cur.execute("SELECT name FROM sqlite_master WHERE type='table'")
        tables = [r[0] for r in cur.fetchall()]
        table = "qonunlar_fts" if "qonunlar_fts" in tables else ("qonunlar" if "qonunlar" in tables else (tables[0] if tables else None))
        if not table:
            return []

        if table == "qonunlar_fts" and words:
            fts_q = " OR ".join(f'"{w}"' for w in words[:6])
            try:
                cur.execute(
                    "SELECT kodeks, modda, matn FROM qonunlar_fts WHERE qonunlar_fts MATCH ? LIMIT ?",
                    (fts_q, limit),
                )
                rows = cur.fetchall()
            except Exception:
                rows = []

        if not rows and words:
            conds = " OR ".join(["modda LIKE ? OR matn LIKE ?"] * min(len(words), 4))
            params = []
            for w in words[:4]:
                params.extend([f"%{w}%", f"%{w}%"])
            params.append(limit)
            cur.execute(
                f"SELECT kodeks, modda, matn FROM {table} WHERE {conds} LIMIT ?",
                params,
            )
            rows = cur.fetchall()
    except Exception:
        rows = []
    finally:
        conn.close()
    return [
        {"kodeks": clean_text(r[0]), "modda": clean_text(r[1]), "matn": clean_text(r[2])[:800]}
        for r in rows
    ]


def ask_groq(prompt: str, context_rows: list):
    global CACHED_MODELS
    keys = load_keys()
    if not keys:
        return "API kalitlar sozlanmagan. Render Environment Variables bo'limida GROQ_API_KEYS ni tekshiring."

    ctx = "\n".join([f"- {r['kodeks']} | {r['modda']}: {r['matn'][:450]}" for r in context_rows])[:3000]
    sys_msg = (
        "Sen O'zbekiston qonunchiligiga asoslangan Advokatingiz AI yordamchisisan. "
        "Javobni aniq, tushunarli, sodda o'zbek tilida (lotin alifbosida) ber. "
        "Tegishli kodeks va moddalarni keltir. Oxirida bu rasmiy advokatlik xizmati emasligini qisqa eslat."
    )
    user_msg = f"Baza ma'lumotlari:\n{ctx or 'Topilmadi'}\n\nSavol: {clean_text(prompt)}"

    last_err = ""
    for k in keys:
        models = fetch_groq_models(k)
        for model_name in models[:4]:
            payload = {
                "model": model_name,
                "messages": [
                    {"role": "system", "content": sys_msg},
                    {"role": "user", "content": user_msg},
                ],
                "temperature": 0.3,
                "max_tokens": 1500,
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
                with urllib.request.urlopen(req, timeout=35) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                    return data["choices"][0]["message"]["content"]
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


@app.get("/health")
def health():
    return {"status": "ok", "db_exists": os.path.exists(DB_PATH), "keys_count": len(load_keys())}


@app.post("/api/chat")
def api_chat(req: ChatReq):
    rows = search_db(req.savol)
    answer = ask_groq(req.savol, rows)
    return {"javob": answer, "moddalar": rows}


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
header{padding:14px 16px;background:#1e293b;font-weight:700;border-bottom:1px solid #334155;text-align:center}
.tabs{display:flex;gap:6px;padding:10px 14px 0;max-width:760px;margin:auto}
.tab{flex:1;padding:10px 6px;border:1px solid #334155;border-radius:8px;background:#1e293b;color:#cbd5e1;font-weight:600;font-size:13px;cursor:pointer}
.tab.active{background:#2563eb;border-color:#2563eb;color:#fff}
main{padding:12px 14px 20px;max-width:760px;margin:auto}
.panel{display:none}
.panel.active{display:block}
#box{background:#020617;border:1px solid #334155;border-radius:10px;padding:14px;height:56vh;overflow-y:auto;white-space:pre-wrap;line-height:1.55}
.row{display:flex;gap:8px;margin-top:10px}
input,select,textarea{width:100%;padding:12px;border-radius:8px;border:1px solid #475569;background:#1e293b;color:#fff;font-size:15px}
.row input{flex:1}
button{padding:12px 14px;border:0;border-radius:8px;background:#2563eb;color:#fff;font-weight:600;cursor:pointer}
button.sec{background:#334155}
button:disabled{opacity:0.6;cursor:not-allowed}
.card{background:#020617;border:1px solid #334155;border-radius:10px;padding:14px;display:flex;flex-direction:column;gap:10px}
.res{background:#1e293b;border-radius:8px;padding:12px;white-space:pre-wrap;line-height:1.5}
.set-row{display:flex;justify-content:space-between;align-items:center;padding:10px 12px;background:#1e293b;border-radius:8px}
.set-row input[type="checkbox"]{width:20px;height:20px;margin:0}
.info-box{background:#1e293b;border-radius:8px;padding:12px;font-size:14px;line-height:1.6;color:#cbd5e1}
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
    <div id="box">Assalomu alaykum! Huquqiy savolingizni yozing yoki mikrofon orqali ayting.</div>
    <div class="row">
      <input id="q" placeholder="Masalan: meros haqida malumot ber" onkeydown="if(event.key==='Enter') sendQ()">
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
      <label class="set-row">
        <span>Javoblarni ovozli o'qish</span>
        <input id="ttsToggle" type="checkbox" onchange="saveTts()">
      </label>
      <button class="sec" onclick="clearChat()">Suhbat tarixini tozalash</button>
      <div class="info-box">
        <b>Ilova haqida</b><br>
        Dastur: Advokatingiz AI (v1.0)<br>
        Muallif: Hoqon Shukur<br><br>
        <b>Maxfiylik va ogohlantirish</b><br>
        Savol va ariza matnlari faqat javob tayyorlash uchun qayta ishlanadi, uchinchi shaxslarga sotilmaydi. Ilova axborot-huquqiy yordamchi bo'lib, rasmiy advokatlik xizmatini almashtirmaydi.
      </div>
    </div>
  </div>

  <div class="note">Eslatma: Ilova axborot-huquqiy yordamchi vosita bo'lib, rasmiy advokatlik o'rnini bosmaydi.</div>
</main>
<script>
const ttsEl = document.getElementById('ttsToggle');
ttsEl.checked = localStorage.getItem('adv_tts') !== '0';

function saveTts() {
  localStorage.setItem('adv_tts', ttsEl.checked ? '1' : '0');
  if (!ttsEl.checked && 'speechSynthesis' in window) {
    window.speechSynthesis.cancel();
  }
}

function clearChat() {
  document.getElementById('box').textContent = "Assalomu alaykum! Huquqiy savolingizni yozing yoki mikrofon orqali ayting.";
  if ('speechSynthesis' in window) window.speechSynthesis.cancel();
  alert("Suhbat tozalandi.");
}

function showTab(name, btn) {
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

  box.textContent += "\n\nSiz: " + q + "\n⏳ Javob tayyorlanmoqda...";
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
    box.textContent = box.textContent.replace("⏳ Javob tayyorlanmoqda...", "Advokatingiz AI:\n" + javob);
    box.scrollTop = box.scrollHeight;
    if (d.javob) speak(d.javob);
  } catch (err) {
    box.textContent = box.textContent.replace("⏳ Javob tayyorlanmoqda...", "Ulanish xatosi: " + err.message);
  } finally {
    btn.disabled = false;
  }
}

function speak(txt) {
  if (!ttsEl.checked || !('speechSynthesis' in window) || !txt) return;
  try {
    window.speechSynthesis.cancel();
    const u = new SpeechSynthesisUtterance(txt.slice(0, 600));
    u.lang = 'uz-UZ';
    window.speechSynthesis.speak(u);
  } catch (e) {}
}

function voiceQ() {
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
