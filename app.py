"""AI Slide Maker (Flask). Env: GEMINI_API_KEY, PEXELS_API_KEY (photos), optional MASTER_USER / MASTER_PASS.
Local: pip install -r requirements.txt && python app.py"""
import hashlib, hmac, io, json, os, re, secrets, tempfile, time
from datetime import datetime, timedelta, timezone
from concurrent.futures import ThreadPoolExecutor
from functools import lru_cache

import requests
from flask import Flask, Response, jsonify, redirect, request, send_file, session
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn, nsdecls
from pptx.util import Inches as In, Pt

app = Flask(__name__)
# Master login. Override with MASTER_USER / MASTER_PASS environment variables.
USER = os.getenv("MASTER_USER", "slide2026")
PASS = os.getenv("MASTER_PASS", "slide2026")
_seed = os.getenv("SECRET_KEY") or os.getenv("GEMINI_API_KEY") or ""
# Without any private seed, use a random key so nobody can forge a login cookie from public defaults.
app.secret_key = hashlib.sha256(f"{_seed}|{PASS}|slides".encode()).digest() if _seed else secrets.token_bytes(32)
app.config.update(SESSION_COOKIE_SAMESITE="Lax", SESSION_COOKIE_SECURE=bool(os.getenv("VERCEL")))

# name: bg1, bg2, card, accent, text
THEMES = {
    "Midnight": ("0B1026", "1E2A5A", "1B2450", "5EEAD4", "F4F7FF"),
    "Ivory": ("FBF8F1", "EDE6D6", "FFFFFF", "C2410C", "26221C"),
    "Emerald": ("052E2B", "0F5C4F", "0E4A41", "FBBF24", "F0FDF9"),
    "Royal": ("1E0B36", "4C1D95", "351663", "F0ABFC", "FAF5FF"),
    "Sky": ("EFF6FF", "CFE2FF", "FFFFFF", "1D4ED8", "12213D"),
}
TYPES = {
    "Education": "learning objectives, key concepts, examples, summary, questions",
    "Business Pitch": "problem, solution, market, business model, roadmap",
    "Project Report": "overview, progress, results, challenges, next steps",
    "Marketing Plan": "audience, goals, channels, campaign, budget",
    "Research": "background, question, method, findings, conclusion",
    "Product Launch": "need, product, features, pricing, timeline",
    "Portfolio": "introduction, skills, experience, projects, contact",
}


def language(d):
    if d.get("lang") in ("English", "Bangla"):
        return d["lang"]
    return "Bangla" if re.search("[\u0980-\u09ff]", str(d.get("prompt"))) else "English"

def rgb(h):
    return RGBColor.from_string(h)

def effect_3d(shape):
    sp = shape._element.spPr
    for x in (
        f'<a:effectLst {nsdecls("a")}><a:outerShdw blurRad="330000" dist="140000" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="38000"/></a:srgbClr></a:outerShdw></a:effectLst>',
        f'<a:scene3d {nsdecls("a")}><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>',
        f'<a:sp3d {nsdecls("a")}><a:bevelT w="88900" h="50800"/></a:sp3d>',
    ):
        sp.append(parse_xml(x))

def box(slide, x, y, w, h, color, kind=MSO_SHAPE.ROUNDED_RECTANGLE):
    s = slide.shapes.add_shape(kind, In(x), In(y), In(w), In(h))
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(color)
    s.line.fill.background()
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = 0.08
    effect_3d(s)
    return s

def style(paragraph, text, size, color, bold, heading, face=None):
    run = paragraph.add_run()
    run.text = text
    bangla = bool(re.search("[\u0980-\u09ff]", text))
    face = face or ("Kalpurush" if bangla else ("Georgia" if heading else "Segoe UI"))
    f = run.font
    f.size, f.bold, f.name = Pt(size), bold, face
    f.color.rgb = rgb(color)
    rpr = run._r.get_or_add_rPr()
    rpr.set("lang", "bn-BD" if bangla else "en-US")
    at = list(rpr).index(rpr.find(qn("a:latin"))) + 1
    for i, tag in enumerate(("ea", "cs")):
        rpr.insert(at + i, parse_xml(f'<a:{tag} {nsdecls("a")} typeface="{face}"/>'))

def write(shape, lines, size, color, bold=False, heading=False, face=None, align=PP_ALIGN.LEFT, gap=0, anchor=None):
    tf = shape.text_frame
    tf.word_wrap = True
    if anchor is not None:
        tf.vertical_anchor = anchor
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(gap)
        style(p, line, size, color, bold, heading, face)

def text(slide, x, y, w, h, lines, size, color, **kw):
    write(slide.shapes.add_textbox(In(x), In(y), In(w), In(h)), lines, size, color, **kw)

@lru_cache(maxsize=128)
def photo(query, topic=""):
    key = os.getenv("PEXELS_API_KEY")
    if not key:
        return None
    for q in (query, topic):
        if not q:
            continue
        try:
            r = requests.get("https://api.pexels.com/v1/search", headers={"Authorization": key},
                             params={"query": q, "per_page": 1, "orientation": "landscape"}, timeout=10)
            img = requests.get(r.json()["photos"][0]["src"]["large"], timeout=15)
            img.raise_for_status()
            return img.content
        except Exception:
            continue
    return None

def picture(slide, data, x, y, w, h):
    pic = slide.shapes.add_picture(io.BytesIO(data), In(x), In(y))
    have, want = pic.width / pic.height, w / h
    if have > want:
        pic.crop_left = pic.crop_right = (1 - want / have) / 2
    else:
        pic.crop_top = pic.crop_bottom = (1 - have / want) / 2
    pic.width, pic.height = In(w), In(h)
    effect_3d(pic)

def build(deck, theme):
    bg1, bg2, card, accent, ink = THEMES.get(theme, THEMES["Midnight"])
    slides = deck["slides"][:12]
    topic = str(deck.get("image", ""))
    jobs = [(topic, "")] + [(str(s.get("image", "")), topic) for s in slides]
    with ThreadPoolExecutor(6) as pool:
        photos = list(pool.map(lambda a: photo(*a), jobs))
    prs = Presentation()
    prs.slide_width, prs.slide_height = In(13.333), In(7.5)

    def new(title, x, y, w, h, size):
        s = prs.slides.add_slide(prs.slide_layouts[5])  # title only
        fill = s.background.fill
        fill.gradient()
        fill.gradient_angle = 315
        fill.gradient_stops[0].color.rgb = rgb(bg1)
        fill.gradient_stops[1].color.rgb = rgb(bg2)
        t = s.shapes.title
        t.left, t.top, t.width, t.height = In(x), In(y), In(w), In(h)
        write(t, [title], size, ink, bold=True, heading=True, anchor=MSO_ANCHOR.MIDDLE)
        return s

    def badge(s, emoji, x, y, d, size):
        c = box(s, x, y, d, d, accent, MSO_SHAPE.OVAL)
        write(c, [emoji or "\u2728"], size, bg1, face="Segoe UI Emoji", align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    def visual(s, data, emoji, x, y, w, h):
        if data:
            picture(s, data, x, y, w, h)
        else:  # always keep a picture area: big emoji card
            c = box(s, x, y, w, h, card)
            write(c, [emoji or "\u2728"], 96, ink, face="Segoe UI Emoji", align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    s = new(str(deck.get("title", "")), 0.8, 1.9, 6.4, 2.4, 40)
    badge(s, deck.get("emoji"), 0.8, 0.8, 1.0, 40)
    box(s, 0.9, 4.45, 2.2, 0.12, accent)
    text(s, 0.8, 4.8, 6.4, 1.5, [str(deck.get("subtitle", ""))], 20, ink)
    visual(s, photos[0], deck.get("emoji"), 7.5, 0.9, 5.0, 5.7)

    for item, data in zip(slides, photos[1:]):
        bullets = [str(b) for b in item.get("bullets", [])[:6]]
        s = new(str(item.get("title", "")), 1.8, 0.45, 6.0, 1.1, 30)
        badge(s, item.get("emoji"), 0.7, 0.55, 0.9, 28)
        box(s, 0.7, 1.9, 7.0, 5.0, card)
        text(s, 1.0, 2.2, 6.4, 4.4, ["\u2022 " + b for b in bullets], 17 if len(bullets) >= 5 else 20, ink, gap=10)
        visual(s, data, item.get("emoji"), 8.1, 1.9, 4.5, 5.0)
    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out

def allowed():
    return session.get("ok") is True

# ---------- accounts (Upstash/Vercel Redis if configured, else a temporary local file) ----------
RURL = os.getenv("UPSTASH_REDIS_REST_URL") or os.getenv("KV_REST_API_URL")
RTOK = os.getenv("UPSTASH_REDIS_REST_TOKEN") or os.getenv("KV_REST_API_TOKEN")
PERSISTENT = bool(RURL and RTOK)
LOCAL_DB = os.path.join(tempfile.gettempdir(), "slide_users.json")

def _local():
    try:
        with open(LOCAL_DB, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}

def _redis(*cmd):
    r = requests.post(RURL, headers={"Authorization": f"Bearer {RTOK}"}, json=list(cmd), timeout=8)
    r.raise_for_status()
    return r.json().get("result")

def users_all():
    if PERSISTENT:
        flat = _redis("HGETALL", "slide:users") or []
        return {flat[i]: json.loads(flat[i + 1]) for i in range(0, len(flat), 2)}
    return _local()

def user_get(name):
    if not name:
        return None
    if PERSISTENT:
        raw = _redis("HGET", "slide:users", name)
        return json.loads(raw) if raw else None
    return _local().get(name)

def user_put(name, rec):
    if PERSISTENT:
        _redis("HSET", "slide:users", name, json.dumps(rec))
    else:
        db = _local()
        db[name] = rec
        with open(LOCAL_DB, "w", encoding="utf-8") as f:
            json.dump(db, f)

def user_del(name):
    if PERSISTENT:
        _redis("HDEL", "slide:users", name)
    else:
        db = _local()
        db.pop(name, None)
        with open(LOCAL_DB, "w", encoding="utf-8") as f:
            json.dump(db, f)

def hash_pw(pw, salt):
    return hashlib.pbkdf2_hmac("sha256", pw.encode(), bytes.fromhex(salt), 200_000).hex()

def check_pw(pw, rec):
    return hmac.compare_digest(hash_pw(pw, rec["salt"]), rec["hash"])

def admin_only():
    return session.get("ok") is True and session.get("admin") is True and session.get("user") == USER.lower()

def acc_reply(**extra):
    return jsonify(users=sorted(users_all()), persistent=PERSISTENT, **extra)

@app.get("/api/accounts")
def accounts_list():
    if not admin_only():
        return jsonify(error="Not allowed."), 403
    try:
        return acc_reply()
    except Exception:
        return jsonify(error="Could not read accounts. Please try again.", users=[], persistent=PERSISTENT), 502

@app.post("/api/accounts")
def accounts_add():
    if not admin_only():
        return jsonify(error="Not allowed."), 403
    d = request.get_json(silent=True) or {}
    name, pw = str(d.get("username", "")).strip().lower(), str(d.get("password", ""))
    try:
        if not re.fullmatch(r"[a-z0-9_.-]{3,30}", name):
            return acc_reply(error="Username: 3-30 letters, numbers, dot, dash or underscore.")
        if len(pw) < 6:
            return acc_reply(error="Password must be at least 6 characters.")
        if name == USER.lower() or user_get(name):
            return acc_reply(error="That username already exists.")
        salt = secrets.token_hex(16)
        user_put(name, {"salt": salt, "hash": hash_pw(pw, salt), "created": int(time.time())})
        return acc_reply(message=f"Account '{name}' created.")
    except Exception:
        return jsonify(error="Could not save the account. Please try again.", users=[], persistent=PERSISTENT), 502

@app.post("/api/accounts/delete")
def accounts_delete():
    if not admin_only():
        return jsonify(error="Not allowed."), 403
    name = str((request.get_json(silent=True) or {}).get("username", "")).strip().lower()
    try:
        user_del(name)
        return acc_reply(message=f"Account '{name}' removed.")
    except Exception:
        return jsonify(error="Could not remove the account. Please try again.", users=[], persistent=PERSISTENT), 502

# ---------- friendly errors (never show provider names or raw API text) ----------
def next_pacific_midnight():
    try:
        from zoneinfo import ZoneInfo
        tz = ZoneInfo("America/Los_Angeles")
    except Exception:
        tz = timezone(timedelta(hours=-8))
    nxt = (datetime.now(tz) + timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
    return nxt.astimezone(timezone.utc)

def friendly(body, status):
    """Return (json_body, http_status) that is safe to show to users."""
    app.logger.error("AI error %s: %s", status, json.dumps(body)[:500])
    if status == 429:
        daily, delay = False, None
        for det in (body.get("error", {}).get("details") or []) if isinstance(body, dict) else []:
            kind = str(det.get("@type", ""))
            if kind.endswith("QuotaFailure"):
                for v in det.get("violations", []):
                    if "PerDay" in f"{v.get('quotaId', '')}{v.get('quotaMetric', '')}":
                        daily = True
            if kind.endswith("RetryInfo"):
                m = re.match(r"([\d.]+)s", str(det.get("retryDelay", "")))
                delay = float(m.group(1)) if m else None
        when = next_pacific_midnight() if daily else datetime.now(timezone.utc) + timedelta(seconds=delay or 60)
        return {"code": "limit", "daily": daily, "reset_at": when.isoformat(),
                "error": "You have reached your usage limit."}, 429
    if status in (500, 502, 503, 504, 0):
        return {"code": "busy", "error": "Server issue: the AI service is very busy right now. Please try again in a minute."}, 503
    if status in (401, 403):
        return {"code": "config", "error": "The service is not set up correctly. Please contact the admin."}, 502
    return {"code": "error", "error": "Something went wrong on the server. Please try again."}, 502

def ask_gemini(key, system, ask):
    """Try each model quickly; use low thinking so replies stay fast."""
    models = [m for m in (os.getenv("GEMINI_MODEL"), "gemini-3.8-flash", "gemini-4-hydrogen") if m]
    body, status = {}, 0
    for model in dict.fromkeys(models):
        tries = 0
        for thinking in (True, True, True, False):
            cfg = {"responseMimeType": "application/json", "maxOutputTokens": 6000}
            if thinking:
                cfg["thinkingConfig"] = {"thinkingLevel": "low"}
            try:
                r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
                    timeout=50, headers={"x-goog-api-key": key},
                    json={"systemInstruction": {"parts": [{"text": system}]},
                          "contents": [{"role": "user", "parts": [{"text": ask}]}],
                          "generationConfig": cfg})
            except requests.exceptions.RequestException:
                body, status = {"error": {"message": "Request timed out."}}, 504
                break  # slow model: move on to the next one
            status = r.status_code
            body = r.json() if r.headers.get("content-type", "").startswith("application/json") else {}
            if status == 200:
                return body, 200
            if status == 400 and thinking:
                continue  # this model may not accept thinkingConfig: retry without it
            if status in (500, 502, 503) and tries < 2:
                tries += 1  # Google is busy: wait a moment, then try this model again
                time.sleep(3)
                continue
            break
        if status == 429:
            break
    return body, status

@app.post("/api/generate")
def generate():
    if not allowed():
        return jsonify(error="Please log in again."), 401
    d = request.get_json()
    if not session.get("admin"):
        try:
            if not user_get(session.get("user", "")):
                session.clear()
                return jsonify(error="Please log in again."), 401
        except Exception:
            pass
    key = os.getenv("GEMINI_API_KEY")
    if not key:
        return jsonify(code="config", error="The service is not set up correctly. Please contact the admin."), 500
    n = min(12, max(3, int(d.get("count") or 6)))
    system = ('Write a natural, specific presentation, like an experienced human teacher or consultant. '
              'Vary slide titles; avoid cliches. Do not invent statistics. Reply with JSON only: '
              '{"title":str,"subtitle":str,"emoji":str,"image":str,"slides":[{"title":str,"emoji":str,"bullets":[str],"image":str}]}. '
              '4-6 bullets per slide, each under 10 words. "emoji" is ONE emoji that fits the topic. '
              '"image" is a 2-4 word ENGLISH photo search query that visually matches that slide.')
    try:
        ask = f"Type: {d.get('type')}\nSuggested flow: {TYPES.get(d.get('type'), '')}\nLanguage: {language(d)} (write title, subtitle and bullets only in this language)\nContent slides: {n}\nRequest: {str(d.get('prompt'))[:2000]}"
        body, status = ask_gemini(key, system, ask)
        if status != 200:
            out, code = friendly(body, status)
            return jsonify(out), code
        t = "".join(p.get("text", "") for p in body["candidates"][0]["content"]["parts"] if not p.get("thought"))
        return jsonify(json.loads(t[t.find("{"):t.rfind("}") + 1]))
    except Exception as e:
        app.logger.exception("generate failed")
        return jsonify(code="error", error="The AI reply could not be understood. Please try again."), 502

@app.get("/api/photo")
def photo_route():
    if not allowed():
        return jsonify(error="Please log in again."), 401
    data = photo(request.args.get("q", "")[:80], request.args.get("t", "")[:80])
    if not data:
        return jsonify(error="No photo"), 404
    return Response(data, mimetype="image/jpeg", headers={"Cache-Control": "private, max-age=3600"})

@app.post("/api/excel")
def excel():
    if not allowed():
        return jsonify(error="Please log in again."), 401
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    deck = request.get_json()["deck"]
    wb = Workbook()
    ws = wb.active
    ws.title = "Slides"
    ws.append(["Slide", "Title", "Points"])
    ws.append([1, str(deck.get("title", "")), str(deck.get("subtitle", ""))])
    for n, item in enumerate(deck["slides"], 2):
        ws.append([n, str(item.get("title", "")), "\n".join("• " + str(b) for b in item.get("bullets", []))])
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = "s"  # never treat text as a formula
            face = "Kalpurush" if re.search("[\u0980-\u09ff]", str(cell.value)) else "Calibri"
            cell.font = Font(name=face, bold=cell.row == 1, color="FFFFFF" if cell.row == 1 else "000000")
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="3B2A8C")
    for col, width in zip("ABC", (8, 38, 80)):
        ws.column_dimensions[col].width = width
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return send_file(out, as_attachment=True, download_name="presentation.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.post("/api/download")
def download():
    if not allowed():
        return jsonify(error="Please log in again."), 401
    d = request.get_json()
    return send_file(build(d["deck"], d.get("theme")), as_attachment=True, download_name="presentation.pptx",
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation")

PAGE = r"""<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>AI Slide Maker</title>
<link href="https://fonts.googleapis.com/css2?family=Hind+Siliguri:wght@400;700&family=Poppins:wght@400;700&display=swap" rel="stylesheet">
<style>
*{box-sizing:border-box}body{margin:0;min-height:100vh;color:#f4f7ff;background:radial-gradient(circle at 20% 0,#3b2a8c,#0b1026 60%);font:16px/1.6 Poppins,Kalpurush,'Hind Siliguri',sans-serif}
main{max-width:960px;margin:auto;padding:30px 16px}h1{font-size:2.4rem;text-shadow:0 2px 0 #5b4bc4,0 4px 0 #3b2a8c,0 12px 20px #0009}
header{display:flex;justify-content:space-between;align-items:center;gap:12px}.tools{display:flex;align-items:center;gap:10px}#me{font-size:14px;opacity:.8}
.icon{display:inline-flex;align-items:center;justify-content:center;width:42px;height:42px;padding:0;margin:0;border-radius:50%;background:#ffffff1c;color:#fff;border:1px solid #ffffff30;box-shadow:0 6px 14px #0006;cursor:pointer;text-decoration:none}
.icon:hover{background:#ffffff33}.icon:active{transform:none;box-shadow:0 2px 6px #0006}
.sub{margin-top:-18px;opacity:.8}
.panel{background:#ffffff14;border:1px solid #ffffff30;border-radius:20px;padding:20px;box-shadow:0 24px 50px #0008,inset 0 1px 0 #fff4}
.row{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}.names{font-size:13px;opacity:.75}
input,select,textarea{width:100%;font:inherit;padding:10px;margin-bottom:12px;border-radius:10px;border:1px solid #ffffff30;background:#10173a;color:#fff}
button{font:700 16px Poppins,sans-serif;padding:12px 22px;margin-right:10px;border:0;border-radius:12px;background:#5eead4;color:#062925;box-shadow:0 6px 0 #148f7d,0 12px 20px #0008;cursor:pointer}
button:active{transform:translateY(4px);box-shadow:0 2px 0 #148f7d}button:disabled{opacity:.5}
.chips button{font-size:13px;font-weight:400;padding:6px 12px;margin:0 8px 14px 0;background:#ffffff1c;color:#fff;box-shadow:none}
#more{font-size:24px;line-height:1}.login{max-width:400px;padding-top:12vh}.login button{width:100%}.err{color:#fda4af}
.holder{position:relative;width:100%;aspect-ratio:16/9;margin:26px 0;box-shadow:0 30px 45px #000a;border-radius:14px}
.stage{position:absolute;left:0;top:0;width:960px;height:540px;transform-origin:0 0;overflow:hidden;border-radius:14px}
#prog{position:fixed;left:50%;bottom:22px;transform:translateX(-50%);width:min(520px,92vw);padding:12px 14px 14px 18px;border-radius:16px;background:#141a3f;border:1px solid #ffffff30;box-shadow:0 20px 50px #000c;z-index:20}
#prog .top{display:flex;justify-content:space-between;align-items:center;gap:10px;font-size:14px}#prog .top b{margin-left:auto}
#cancel{width:30px;height:30px;padding:0;margin:0;border-radius:50%;background:#ffffff22;color:#fff;box-shadow:none;font-size:15px;line-height:1}#cancel:hover{background:#f43f5e}
#bar{height:12px;margin-top:8px;border-radius:8px;background:#ffffff22;overflow:hidden}
#fill{display:block;height:100%;width:0;border-radius:8px;background:linear-gradient(90deg,#5eead4,#8ea2ff);transition:width .25s}
dialog{width:min(380px,92vw);border:1px solid #ffffff30;border-radius:18px;background:#1b2450;color:#fff;box-shadow:0 30px 60px #000c}
dialog::backdrop{background:#000a}dialog button{display:block;width:100%;margin:0 0 14px}dialog .plain{background:#ffffff22;color:#fff;box-shadow:none}
#pop{text-align:center}#pop p{margin:6px 0 18px}#popicon{width:64px;height:64px;margin:0 auto 8px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:32px;font-weight:700}
.k-ok{background:#16a34a}.k-err{background:#e11d48}.k-wait{background:#d97706}
#accs div{display:flex;justify-content:space-between;align-items:center;gap:8px;padding:6px 0;border-top:1px solid #ffffff22;font-size:14px}
#accs button{display:inline-block;width:auto;margin:0;padding:4px 10px;font-size:12px;background:#e11d48;color:#fff;box-shadow:none}
#accmsg{font-size:13px;margin:0 0 10px}
@page{size:A4 landscape;margin:10mm}
@media(max-width:600px){.row{grid-template-columns:1fr 1fr}.names{display:none}#me{display:none}}
@media print{*{-webkit-print-color-adjust:exact;print-color-adjust:exact}body{background:#fff}main{max-width:none;padding:0}header,.sub,.panel,dialog,#prog{display:none}
.holder{width:960px;height:540px;aspect-ratio:auto;margin:0 auto;box-shadow:none;break-after:page}.stage{transform:none!important}}
</style></head><body><main>
<header><h1>AI Slide Maker</h1><div class="tools"><span id="me"></span>
<button class="icon" id="addacc" title="Add account" aria-label="Add account" hidden><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M19 8v6M22 11h-6"/></svg></button>
<a class="icon" href="/logout" title="Log out" aria-label="Log out"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><path d="M16 17l5-5-5-5"/><path d="M21 12H9"/></svg></a></div></header>
<p class="sub">Professional presentations in English or Bangla, ready for PowerPoint.</p><div class="panel">
<div class="row names"><span>Presentation type</span><span>Theme</span><span>Language</span><span>Slides</span></div>
<div class="row"><select id="type">__TYPES__</select>
<select id="theme">__THEMES__</select><select id="lang"><option value="Auto">Language: Auto</option><option>English</option><option>Bangla</option></select><input id="count" type="number" min="3" max="12" value="7" aria-label="Number of slides"></div>
<textarea id="prompt" rows="4" placeholder="What is your presentation about?"></textarea>
<div class="chips"><button type="button">Climate change for Class 10</button><button type="button">Startup pitch for a food delivery app</button><button type="button">Video editing portfolio</button></div>
<button id="make">Create slides</button><button id="more" type="button" aria-label="Export options" hidden>&#8943;</button><p id="status"></p></div>
<div id="preview"></div>
<div id="prog" hidden><div class="top"><span id="stage-label">Starting...</span><b id="pct">0%</b><button id="cancel" type="button" title="Cancel" aria-label="Cancel">&#10005;</button></div><div id="bar"><i id="fill"></i></div></div>
<dialog id="menu"><h3>Export presentation</h3><button id="save">PowerPoint (.pptx)</button><button id="pdf">PDF (.pdf)</button>
<button id="xlsx">Excel (.xlsx)</button><button id="print">Print</button><button id="close" class="plain">Close</button></dialog>
<dialog id="pop"><div id="popicon"></div><h3 id="poptitle"></h3><p id="popmsg"></p><button id="popok">OK</button></dialog>
<dialog id="acc"><h3>Accounts</h3><input id="nu" placeholder="New username" autocomplete="off"><input id="np" type="password" placeholder="New password (min 6 characters)" autocomplete="new-password">
<button id="mkacc">Create account</button><p id="accmsg"></p><div id="accs"></div><button id="accclose" class="plain" style="margin-top:14px">Close</button></dialog>
</main>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
<script>
const $=i=>document.getElementById(i);
const THEMES=__THEMEJSON__,ADMIN=__ADMIN__,ME=__ME__;
const PX=72,BN=/[\u0980-\u09ff]/;
const EMO="'Segoe UI Emoji','Apple Color Emoji','Noto Color Emoji',sans-serif";
let deck=null,imgs=[],ctl=null,cancelled=false;
$("me").textContent=ME;$("addacc").hidden=!ADMIN;
const aborted=()=>{if(cancelled)throw new DOMException("Cancelled","AbortError")};

/* popup */
function popup(kind,title,msg){$("popicon").className="k-"+kind;$("popicon").textContent=kind==="ok"?"\u2713":kind==="wait"?"\u23F3":"\u2715";
  $("poptitle").textContent=title;$("popmsg").textContent=msg;$("pop").showModal()}
$("popok").onclick=()=>$("pop").close();
const when=iso=>new Date(iso).toLocaleString([],{weekday:"short",day:"numeric",month:"short",hour:"numeric",minute:"2-digit",timeZoneName:"short"});
function explain(e){
  if(e.code==="limit"){
    const t=e.reset?when(e.reset):"";
    return{kind:"wait",title:"Limit reached",msg:e.daily?
      "You have already used your limit today."+(t?" You can create slides again on "+t+".":" Please try again tomorrow."):
      "You are creating slides too quickly."+(t?" Please try again at "+t+".":" Please wait a minute and try again.")}}
  return{kind:"err",title:e.code==="busy"?"Server is busy":"Could not finish",msg:e.message||"Something went wrong. Please try again."}}

/* progress */
let cur=0,crawler;
function setP(v,label){cur=Math.max(cur,v);$("fill").style.width=cur+"%";$("pct").textContent=Math.round(cur)+"%";if(label)$("stage-label").textContent=label}
function crawl(limit){clearInterval(crawler);crawler=setInterval(()=>{if(cur<limit)setP(cur+Math.max(.3,(limit-cur)*.04))},300)}
function startP(label){clearInterval(crawler);cur=0;setP(0,label);$("prog").hidden=false}
function endP(){clearInterval(crawler);setP(100,"Done");$("prog").hidden=true}
async function task(btn,label,limit,job,okTitle,okMsg){
  btn.disabled=true;$("status").textContent="";cancelled=false;ctl=new AbortController();startP(label);if(limit)crawl(limit);
  try{const note=await job();endP();popup("ok",okTitle,okMsg+(note?" "+note:""))}
  catch(e){clearInterval(crawler);$("prog").hidden=true;
    if(cancelled||e.name==="AbortError")$("status").textContent="Cancelled.";
    else{const m=explain(e);popup(m.kind,m.title,m.msg)}}
  btn.disabled=false}
$("cancel").onclick=()=>{cancelled=true;if(ctl)ctl.abort();clearInterval(crawler);$("prog").hidden=true};
async function post(url,data){
  let r;try{r=await fetch(url,{method:"POST",headers:{"content-type":"application/json"},body:JSON.stringify(data),signal:ctl?ctl.signal:undefined})}
  catch(e){if(e.name==="AbortError")throw e;const x=Error("Could not reach the server. Please check your internet connection and try again.");x.code="net";throw x}
  if(r.status===401){location.href="/login";throw Error("Please log in again.")}
  if(!r.ok){const j=await r.json().catch(()=>null);
    const x=Error((j&&j.error)||(r.status===504?"The server took too long to respond. Please try again.":"Server issue ("+r.status+"). Please try again in a moment."));
    x.code=j&&j.code;x.reset=j&&j.reset_at;x.daily=j&&j.daily;throw x}
  return r}

/* slides: same geometry as the PowerPoint file (1 inch = 72px, 1pt = 1px) */
const fam=(t,head)=>BN.test(t)?"Kalpurush,'Hind Siliguri',sans-serif":(head?"Georgia,serif":"'Segoe UI',Poppins,sans-serif");
function slideEl(item,i,t){
  const [bg1,bg2,card,acc,ink]=t.map(c=>"#"+c),cover=i===0;
  const st=document.createElement("div");st.className="stage";st.style.background=`linear-gradient(135deg,${bg1},${bg2})`;st.style.color=ink;
  const shadow="0 10px 24px rgba(0,0,0,.38)";
  const box=(x,y,w,h,css={})=>{const d=document.createElement("div");
    Object.assign(d.style,{position:"absolute",left:x*PX+"px",top:y*PX+"px",width:w*PX+"px",height:h*PX+"px"},css);st.append(d);return d};
  const txt=(x,y,w,h,lines,size,o={})=>{
    const d=box(x,y,w,h,{padding:"3.6px 7.2px",overflow:"hidden",fontSize:size+"px",lineHeight:"1.2",display:"flex",flexDirection:"column",
      justifyContent:o.mid?"center":"flex-start",fontWeight:o.bold?"700":"400"});
    lines.forEach(l=>{const p=document.createElement("div");p.textContent=l;p.style.fontFamily=fam(l,o.head);p.style.marginBottom=(o.gap||0)+"px";d.append(p)})};
  const badge=(x,y,d,size)=>{const b=box(x,y,d,d,{borderRadius:"50%",background:acc,color:bg1,boxShadow:shadow,display:"flex",alignItems:"center",justifyContent:"center",fontSize:size+"px",fontFamily:EMO});b.textContent=item.emoji||"\u2728"};
  const visual=(x,y,w,h)=>{const v=box(x,y,w,h,{boxShadow:shadow,overflow:"hidden"});
    if(imgs[i]){const im=document.createElement("img");im.src=imgs[i];im.style.cssText="width:100%;height:100%;object-fit:cover;display:block";v.append(im)}
    else{Object.assign(v.style,{background:card,display:"flex",alignItems:"center",justifyContent:"center",fontSize:"96px",fontFamily:EMO,borderRadius:"29px"});v.textContent=item.emoji||"\u2728"}};
  if(cover){
    badge(.8,.8,1,40);txt(.8,1.9,6.4,2.4,[item.title],40,{bold:1,head:1,mid:1});
    box(.9,4.45,2.2,.12,{background:acc,borderRadius:"6px",boxShadow:shadow});txt(.8,4.8,6.4,1.5,[item.sub||""],20);visual(7.5,.9,5,5.7);
  }else{
    const b=item.bullets.slice(0,6);
    txt(1.8,.45,6,1.1,[item.title],30,{bold:1,head:1,mid:1});badge(.7,.55,.9,28);
    box(.7,1.9,7,5,{background:card,borderRadius:"29px",boxShadow:shadow});
    txt(1,2.2,6.4,4.4,b.map(x=>"\u2022 "+x),b.length>=5?17:20,{gap:10});visual(8.1,1.9,4.5,5);
  }
  return st}
function fit(){document.querySelectorAll(".holder").forEach(h=>{h.firstChild.style.transform=`scale(${h.clientWidth/960})`})}
addEventListener("resize",fit);
function render(){
  const box=$("preview");box.textContent="";if(!deck)return;
  const t=THEMES[$("theme").value];
  [{title:deck.title,sub:deck.subtitle,emoji:deck.emoji},...deck.slides].forEach((item,i)=>{
    const h=document.createElement("div");h.className="holder";h.append(slideEl(item,i,t));box.append(h)});
  fit();$("more").hidden=false}
$("theme").onchange=render;

/* create */
async function loadImg(q,t){try{const r=await fetch("/api/photo?q="+encodeURIComponent(q)+"&t="+encodeURIComponent(t),{signal:ctl.signal});
  return r.ok?URL.createObjectURL(await r.blob()):null}catch(e){return null}}
document.querySelectorAll(".chips button").forEach(b=>b.onclick=()=>$("prompt").value=b.textContent);
$("make").onclick=()=>{
  const data={};["type","lang","count","prompt"].forEach(k=>data[k]=$(k).value);
  if(!data.prompt.trim())return $("status").textContent="Please write a prompt first.";
  task($("make"),"Writing your presentation...",34,async()=>{
    const d=await(await post("/api/generate",data)).json();
    if(!d||!Array.isArray(d.slides)||!d.slides.length){const x=Error("The AI reply could not be understood. Please try again.");throw x}
    d.title=String(d.title||"");d.subtitle=String(d.subtitle||"");d.image=String(d.image||"");
    d.slides=d.slides.slice(0,12).map(s=>({title:String(s.title||""),emoji:String(s.emoji||"\u2728"),image:String(s.image||""),bullets:(s.bullets||[]).slice(0,6).map(String)}));
    const jobs=[[d.image,""],...d.slides.map(s=>[s.image,d.image])];imgs=new Array(jobs.length).fill(null);
    setP(38,"Finding pictures 0/"+jobs.length);let done=0,next=0;
    await Promise.all([0,1,2,3].map(async()=>{while(next<jobs.length&&!cancelled){const k=next++;imgs[k]=await loadImg(...jobs[k]);
      done++;setP(38+done/jobs.length*58,"Finding pictures "+done+"/"+jobs.length)}}));
    aborted();deck=d;setP(98,"Designing slides...");render();
    return imgs.every(x=>!x)?"Pictures could not be loaded, so emoji cards were used.":""},
    "Success!","Your presentation is ready. Check the slides below.")};

/* export */
function save(blob,name){const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=name;a.click()}
$("more").onclick=()=>$("menu").showModal();
$("close").onclick=()=>$("menu").close();
$("menu").addEventListener("click",e=>{if(e.target.tagName==="BUTTON")$("menu").close()});
$("print").onclick=()=>setTimeout(()=>window.print(),100);
$("save").onclick=()=>task($("more"),"Building PowerPoint...",92,async()=>save(await(await post("/api/download",{deck,theme:$("theme").value})).blob(),"presentation.pptx"),"Downloaded","Your PowerPoint file has been saved.");
$("xlsx").onclick=()=>task($("more"),"Building Excel...",92,async()=>save(await(await post("/api/excel",{deck})).blob(),"presentation.xlsx"),"Downloaded","Your Excel file has been saved.");
$("pdf").onclick=()=>task($("more"),"Preparing PDF...",0,async()=>{
  await document.fonts.ready;
  const list=[...document.querySelectorAll(".stage")],pdf=new jspdf.jsPDF({orientation:"landscape",unit:"mm",format:[297,167.0625]});
  const hold=document.createElement("div");hold.style.cssText="position:fixed;left:-10000px;top:0;width:960px;height:540px";document.body.append(hold);
  try{for(let i=0;i<list.length;i++){
    aborted();setP(i/list.length*96,"PDF page "+(i+1)+"/"+list.length);
    const c=list[i].cloneNode(true);c.style.transform="none";c.style.borderRadius="0";hold.replaceChildren(c);
    const cv=await html2canvas(c,{scale:2,useCORS:true,backgroundColor:null});
    if(i)pdf.addPage([297,167.0625],"landscape");pdf.addImage(cv.toDataURL("image/jpeg",.92),"JPEG",0,0,297,167.0625)}
  }finally{hold.remove()}
  aborted();pdf.save("presentation.pdf")},"Downloaded","Your PDF file has been saved.");

/* accounts (admin) */
async function accCall(url,data){const r=await fetch(url,data?{method:"POST",headers:{"content-type":"application/json"},body:JSON.stringify(data)}:{});
  if(r.status===401||r.status===403){location.href="/login";return null}return r.json().catch(()=>({error:"Server issue. Please try again."}))}
function accShow(j){
  const list=$("accs");list.textContent="";
  (j.users||[]).forEach(u=>{const row=document.createElement("div"),s=document.createElement("span"),b=document.createElement("button");
    s.textContent=u;b.textContent="Remove";b.onclick=async()=>{if(!confirm("Remove account "+u+"?"))return;accShow(await accCall("/api/accounts/delete",{username:u}))};
    row.append(s,b);list.append(row)});
  if(!(j.users||[]).length)list.textContent="No extra accounts yet.";
  $("accmsg").textContent=j.error||j.message||(j.persistent===false?"Note: accounts are stored temporarily. Connect Redis storage in Vercel to keep them permanently.":"");
  $("accmsg").className=j.error?"err":""}
$("addacc").onclick=async()=>{$("acc").showModal();accShow(await accCall("/api/accounts")||{})};
$("accclose").onclick=()=>$("acc").close();
$("mkacc").onclick=async()=>{const j=await accCall("/api/accounts",{username:$("nu").value,password:$("np").value});
  if(!j)return;accShow(j);if(!j.error){$("nu").value="";$("np").value=""}};
</script></body></html>
"""

def login_page(error=""):
    head = PAGE[:PAGE.index("<body>")]
    return head + f"""<body><main class="login"><h1>AI Slide Maker</h1><form class="panel" method="post">
<input name="username" placeholder="Username" autocomplete="username" required>
<input name="password" type="password" placeholder="Password" autocomplete="current-password" required>
<button>Log in</button><p class="err">{error}</p></form></main></body></html>"""

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "GET":
        return login_page()
    user = request.form.get("username", "").strip().lower()
    pw = request.form.get("password", "")
    session.clear()
    if hmac.compare_digest(user.encode(), USER.lower().encode()) and hmac.compare_digest(pw.encode(), PASS.encode()):
        session.update(ok=True, user=user, admin=True)
        return redirect("/")
    try:
        rec = user_get(user)
    except Exception:
        return login_page("Login is temporarily unavailable. Please try again."), 503
    if rec and check_pw(pw, rec):
        session.update(ok=True, user=user, admin=False)
        return redirect("/")
    return login_page("Wrong username or password."), 401

@app.get("/logout")
def logout():
    session.clear()
    return redirect("/login")

@app.get("/")
def home():
    if not allowed():
        return redirect("/login")
    return (PAGE.replace("__TYPES__", "".join(f"<option>{t}</option>" for t in TYPES))
                .replace("__THEMES__", "".join(f"<option>{t}</option>" for t in THEMES))
                .replace("__THEMEJSON__", json.dumps(THEMES))
                .replace("__ADMIN__", "true" if session.get("admin") else "false")
                .replace("__ME__", json.dumps(session.get("user", ""))))

if __name__ == "__main__":
    app.run(debug=False)
