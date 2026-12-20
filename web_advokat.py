import os
import io
import json
import sqlite3
import urllib.request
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

def load_keys():
    keys = []
    env_keys = os.environ.get("GROQ_API_KEYS", "")
    for k in env_keys.replace(",", "\n").splitlines():
        k = k.strip()
        if k:
            keys.append(k)
    if os.path.exists(KEYS_PATH):
        with open(KEYS_PATH, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#") and line not in keys:
                    keys.append(line)
    return keys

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

def search_db(query: str, limit: int = 6):
    if not os.path.exists(DB_PATH):
        return []
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    rows = []
    try:
        q = query.strip()
        cur.execute(
            "SELECT kodeks, modda, matn FROM qonunlar_fts WHERE qonunlar_fts MATCH ? LIMIT ?",
            (q, limit),
        )
        rows = cur.fetchall()
    except Exception:
        like_q = f"%{query.strip()}%"
        cur.execute(
            "SELECT kodeks, modda, matn FROM qonunlar_fts WHERE modda LIKE ? OR matn LIKE ? LIMIT ?",
            (like_q, like_q, limit),
        )
        rows = cur.fetchall()
    finally:
        conn.close()
    return [{"kodeks": r[0], "modda": r[1], "matn": r[2][:1200]} for r in rows]

def ask_groq(prompt: str, context_rows: list):
    keys = load_keys()
    if not keys:
        return "API kalitlar sozlanmagan. Baza moddalari: " + json.dumps(context_rows[:2], ensure_ascii=False)
    ctx = "\n".join([f"- {r['kodeks']} | {r['modda']}: {r['matn'][:500]}" for r in context_rows])
    sys_msg = (
        "Sen O'zbekiston qonunchiligiga asoslangan Advokatingiz AI yordamchisisan. "
        "Javobni aniq, sodda o'zbek tilida (lotin) ber. Bu rasmiy advokatlik xizmati emasligini qisqa eslat."
    )
    payload = {
        "model": "llama-3.3-70b-versatile",
        "messages": [
            {"role": "system", "content": sys_msg},
            {"role": "user", "content": f"Baza:\n{ctx}\n\nSavol: {prompt}"},
        ],
        "temperature": 0.3,
        "max_tokens": 2048,
    }
    last_err = ""
    for k in keys:
        try:
            req = urllib.request.Request(
                "https://api.groq.com/openai/v1/chat/completions",
                data=json.dumps(payload).encode("utf-8"),
                headers={
                    "Authorization": f"Bearer {k}",
                    "Content-Type": "application/json",
                    "User-Agent": "AdvokatingizAI/1.0",
                },
            )
            with urllib.request.urlopen(req, timeout=35) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                return data["choices"][0]["message"]["content"]
        except Exception as e:
            last_err = str(e)
    raise HTTPException(status_code=502, detail=f"Groq xatosi: {last_err}")

@app.get("/health")
def health():
    return {"status": "ok", "db_exists": os.path.exists(DB_PATH)}

@app.post("/api/chat")
def api_chat(req: ChatReq):
    rows = search_db(req.savol)
    answer = ask_groq(req.savol, rows)
    return {"javob": answer, "moddalar": rows}

@app.post("/api/calc")
def api_calc(req: CalcReq):
    if req.turi == "aliment":
        ulush = {1: 0.25, 2: 0.33, 3: 0.5}.get(req.bola_soni, 0.5)
        miqdor = req.summa * ulush
        mib_chegara = req.summa * 0.5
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
    return """<!doctype html>
<html lang="uz">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Advokatingiz AI</title>
<style>
body{margin:0;font-family:system-ui,sans-serif;background:#0f172a;color:#e2e8f0}
header{padding:14px 16px;background:#1e293b;font-weight:700;border-bottom:1px solid #334155}
main{padding:14px;max-width:760px;margin:auto}
#box{background:#020617;border:1px solid #334155;border-radius:10px;padding:12px;min-height:52vh;white-space:pre-wrap;line-height:1.5}
.row{display:flex;gap:8px;margin-top:10px}
input{flex:1;padding:12px;border-radius:8px;border:1px solid #475569;background:#1e293b;color:#fff}
button{padding:12px 14px;border:0;border-radius:8px;background:#2563eb;color:#fff;font-weight:600}
.note{font-size:12px;color:#94a3b8;margin-top:10px}
</style>
</head>
<body>
<header>ADVOKATINGIZ AI — O'zbekiston Huquqiy Yordamchisi</header>
<main>
  <div id="box">Assalomu alaykum! Huquqiy savolingizni yozing yoki mikrofon orqali ayting.</div>
  <div class="row">
    <input id="q" placeholder="Masalan: 118-modda yoki avtomashina rasmiylashtirish">
    <button onclick="sendQ()">Yuborish</button>
    <button onclick="voiceQ()">🎤</button>
  </div>
  <div class="note">Eslatma: Ilova axborot-huquqiy yordamchi vosita bo'lib, rasmiy advokatlik o'rnini bosmaydi. Muallif: Hoqon Shukur.</div>
</main>
<script>
async function sendQ(custom){
  const el = document.getElementById('q');
  const q = (custom || el.value || '').trim();
  if(!q) return;
  const box = document.getElementById('box');
  box.textContent += "\n\nSiz: " + q + "\nYuklanmoqda...";
  if(!custom) el.value = '';
  const r = await fetch('/api/chat',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({savol:q})});
  const d = await r.json();
  box.textContent = box.textContent.replace(/Yuklanmoqda\.\.\.$/ , d.javob || d.detail || 'Xato');
  speak(d.javob || '');
}
function speak(txt){
  if(!('speechSynthesis' in window) || !txt) return;
  window.speechSynthesis.cancel();
  const u = new SpeechSynthesisUtterance(txt.slice(0, 600));
  u.lang = 'uz-UZ';
  window.speechSynthesis.speak(u);
}
function voiceQ(){
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if(!SR){ alert('Brauzer ovozni qo\'llamaydi'); return; }
  const rec = new SR();
  rec.lang = 'uz-UZ';
  rec.onresult = (e) => sendQ(e.results[0][0].transcript);
  rec.start();
}
</script>
</body>
</html>"""
