"""AI Slide Maker (Flask). Env: GEMINI_API_KEY, PEXELS_API_KEY (photos), optional MASTER_USER / MASTER_PASS.
Local: pip install -r requirements.txt && python app.py"""
import base64, hashlib, hmac, io, json, os, re, secrets, tempfile, time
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

def soft(slide, x, y, w, h, color, alpha, kind=MSO_SHAPE.OVAL):
    """A flat, see-through decoration shape."""
    sh = slide.shapes.add_shape(kind, In(x), In(y), In(w), In(h))
    sh.line.fill.background()
    sh.shadow.inherit = False
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(color)
    clr = sh._element.spPr.find(qn("a:solidFill"))[0]
    node = clr.makeelement(qn("a:alpha"), {"val": str(int(alpha * 100000))})
    clr.append(node)

def decorate(s, accent):
    soft(s, 10.9, -1.9, 4.2, 4.2, accent, 0.12)
    soft(s, -1.5, 6.0, 3.0, 3.0, accent, 0.12)
    soft(s, 0, 0, 0.14, 7.5, accent, 1, MSO_SHAPE.RECTANGLE)
    for i in range(18):
        soft(s, 11.5 + (i % 6) * 0.26, 0.45 + (i // 6) * 0.26, 0.07, 0.07, accent, 0.55)

def fitted(slide, data, x, y, w, h):
    """Place a user-cropped picture inside the slot without cutting it again."""
    pic = slide.shapes.add_picture(io.BytesIO(data), 0, 0)
    k = min(In(w) / pic.width, In(h) / pic.height)
    pic.width, pic.height = int(pic.width * k), int(pic.height * k)
    pic.left, pic.top = In(x) + (In(w) - pic.width) // 2, In(y) + (In(h) - pic.height) // 2
    effect_3d(pic)

def custom_image(item):
    """Decode a validated custom picture data URL to image bytes, or None."""
    if not isinstance(item, dict) or item.get("mediaType") != "picture":
        return None
    src = item.get("customImage")
    if not isinstance(src, str) or not src.startswith("data:image/") or len(src) > 700_000:
        return None
    head, sep, b64 = src.partition(",")
    if not sep or "base64" not in head:
        return None
    try:
        raw = base64.b64decode(b64, validate=True)
    except Exception:
        return None
    # python-pptx supports JPEG and PNG reliably; reject anything else.
    if raw[:3] == b"\xff\xd8\xff" or raw[:8] == b"\x89PNG\r\n\x1a\n":
        return raw
    return None

def build(deck, theme, noimg=False):
    bg1, bg2, card, accent, ink = THEMES.get(theme, THEMES["Midnight"])
    slides = deck["slides"][:12]
    topic = str(deck.get("image", ""))
    mode = deck.get("visual") or ("emoji" if deck.get("pics") is False else "photo")
    noimg = noimg or mode != "photo"
    # Slides with an uploaded picture do not need a stock photo lookup.
    jobs = [(topic, "")] + [("", "") if custom_image(s) else (str(s.get("image", "")), topic) for s in slides]
    with ThreadPoolExecutor(6) as pool:
        photos = [None] * len(jobs) if noimg else list(pool.map(lambda a: photo(*a), jobs))
    prs = Presentation()
    prs.slide_width, prs.slide_height = In(13.333), In(7.5)

    def new(title, x, y, w, h, size):
        s = prs.slides.add_slide(prs.slide_layouts[5])  # title only
        fill = s.background.fill
        fill.gradient()
        fill.gradient_angle = 315
        fill.gradient_stops[0].color.rgb = rgb(bg1)
        fill.gradient_stops[1].color.rgb = rgb(bg2)
        decorate(s, accent)
        t = s.shapes.title
        s.shapes._spTree.append(t._element)  # keep the title above the decorations
        t.left, t.top, t.width, t.height = In(x), In(y), In(w), In(h)
        write(t, [title], size, ink, bold=True, heading=True, anchor=MSO_ANCHOR.MIDDLE)
        return s

    def badge(s, emoji, x, y, d, size):
        if mode != "emoji":
            return
        c = box(s, x, y, d, d, accent, MSO_SHAPE.OVAL)
        write(c, [emoji or "\u2728"], size, bg1, face="Segoe UI Emoji", align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    def visual(s, data, emoji, x, y, w, h, own=None):
        if own or data:
            px, py, pw, ph = x, y, w, h
            if own:  # match the backing panel to the cropped shape
                pic = s.shapes.add_picture(io.BytesIO(own), 0, 0)
                r = pic.width / pic.height
                pic._element.getparent().remove(pic._element)
                pw = min(w, h * r)
                ph = pw / r
                px, py = x + (w - pw) / 2, y + (h - ph) / 2
            soft(s, px + 0.2, py + 0.2, pw, ph, accent, 0.35, MSO_SHAPE.RECTANGLE)
            if own:
                fitted(s, own, x, y, w, h)
            else:
                picture(s, data, x, y, w, h)
            return
        if mode != "emoji":
            return
        cx, cy, d = x + w / 2, y + h / 2, min(w, h)
        for k, alpha in ((1.0, 0.10), (0.8, 0.18)):
            soft(s, cx - d * k / 2, cy - d * k / 2, d * k, d * k, accent, alpha)
        c = box(s, cx - d * 0.3, cy - d * 0.3, d * 0.6, d * 0.6, card, MSO_SHAPE.OVAL)
        write(c, [emoji or "\u2728"], 96, ink, face="Segoe UI Emoji", align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    cover_has = mode == "emoji" or bool(custom_image(deck) or photos[0])
    wide = 6.4 if cover_has else 11.5
    s = new(str(deck.get("title", "")), 0.8, 2.3, wide, 2.2, 50 if len(str(deck.get("title", ""))) <= 32 else 40)
    s.shapes.title.text_frame.vertical_anchor = MSO_ANCHOR.BOTTOM
    badge(s, deck.get("emoji"), 0.8, 1.1, 1.0, 40)
    box(s, 0.9, 4.7, 2.2, 0.12, accent)
    text(s, 0.8, 5.05, wide, 1.6, [str(deck.get("subtitle", ""))], 24, ink)
    visual(s, photos[0], deck.get("emoji"), 7.5, 0.9, 5.0, 5.7, custom_image(deck))
    if deck.get("notes"):
        s.notes_slide.notes_text_frame.text = deck["notes"]

    for item, data in zip(slides, photos[1:]):
        bullets = [str(b) for b in item.get("bullets", [])[:6]]
        has = mode == "emoji" or bool(custom_image(item) or data)
        s = new(str(item.get("title", "")), 1.8 if mode == "emoji" else 0.7, 0.45, 9.4, 1.1, 36 if len(str(item.get("title", ""))) <= 42 else 30)
        badge(s, item.get("emoji"), 0.7, 0.55, 0.9, 28)
        box(s, 0.7, 1.9, 7.0 if has else 11.9, 5.0, card)
        soft(s, 0.7, 2.5, 0.09, 3.8, accent, 1, MSO_SHAPE.RECTANGLE)
        text(s, 1.0, 2.2, 6.4 if has else 11.3, 4.4, ["\u2022 " + b for b in bullets], (19 if len(bullets) >= 5 else 23) - (2 if len("".join(bullets)) > 260 else 0), ink, gap=10, anchor=MSO_ANCHOR.MIDDLE)
        visual(s, data, item.get("emoji"), 8.1, 1.9, 4.5, 5.0, custom_image(item))
        if item.get("notes"):
            s.notes_slide.notes_text_frame.text = item["notes"]
    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out

def allowed():
    return session.get("ok") is True

# ---------- storage (Upstash/Vercel Redis if configured, else a temporary local file) ----------
RURL = os.getenv("UPSTASH_REDIS_REST_URL") or os.getenv("KV_REST_API_URL") or next((v for k, v in os.environ.items() if k.endswith("_KV_REST_API_URL")), None)
RTOK = os.getenv("UPSTASH_REDIS_REST_TOKEN") or os.getenv("KV_REST_API_TOKEN") or next((v for k, v in os.environ.items() if k.endswith("_KV_REST_API_TOKEN")), None)
PERSISTENT = bool(RURL and RTOK)
LOCAL_DB = os.path.join(tempfile.gettempdir(), "slide_db.json")
DAILY = int(os.getenv("DAILY_LIMIT", "5"))    # presentations per account per day
REGEN = int(os.getenv("DAILY_REGEN", "40"))   # single-slide rewrites per account per day

def _redis(*cmd):
    r = requests.post(RURL, headers={"Authorization": f"Bearer {RTOK}"}, json=list(cmd), timeout=8)
    r.raise_for_status()
    return r.json().get("result")

def _lload():
    try:
        with open(LOCAL_DB, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"h": {}, "c": {}}

def _lsave(db):
    with open(LOCAL_DB, "w", encoding="utf-8") as f:
        json.dump(db, f)

def kv_hgetall(key):
    if PERSISTENT:
        flat = _redis("HGETALL", key) or []
        return {flat[i]: flat[i + 1] for i in range(0, len(flat), 2)}
    return dict(_lload()["h"].get(key, {}))

def kv_hget(key, field):
    if PERSISTENT:
        return _redis("HGET", key, field)
    return _lload()["h"].get(key, {}).get(field)

def kv_hset(key, field, value):
    if PERSISTENT:
        _redis("HSET", key, field, value)
    else:
        db = _lload()
        db["h"].setdefault(key, {})[field] = value
        _lsave(db)

def kv_hdel(key, field):
    if PERSISTENT:
        _redis("HDEL", key, field)
    else:
        db = _lload()
        db["h"].get(key, {}).pop(field, None)
        _lsave(db)

def kv_del(key):
    if PERSISTENT:
        _redis("DEL", key)
    else:
        db = _lload()
        db["h"].pop(key, None)
        _lsave(db)

def kv_get(key):
    if PERSISTENT:
        return _redis("GET", key)
    return _lload()["c"].get(key)

def kv_incr(key):
    if PERSISTENT:
        n = _redis("INCR", key)
        if n == 1:
            _redis("EXPIRE", key, 172800)
        return n
    db = _lload()
    db["c"][key] = int(db["c"].get(key, 0)) + 1
    _lsave(db)

def users_all():
    return {k: json.loads(v) for k, v in kv_hgetall("slide:users").items()}

def user_get(name):
    raw = kv_hget("slide:users", name) if name else None
    return json.loads(raw) if raw else None

def user_put(name, rec):
    kv_hset("slide:users", name, json.dumps(rec))

def user_del(name):
    kv_hdel("slide:users", name)
    kv_del(f"slide:hist:{name}")

# daily usage
def day():
    return datetime.now(timezone.utc).strftime("%Y-%m-%d")

def used_today(kind, name):
    return int(kv_get(f"slide:use:{kind}:{name}:{day()}") or 0)

def next_utc_midnight():
    return (datetime.now(timezone.utc) + timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)

def quota_left(kind):
    """(allowed, used, limit) for the signed-in user. The master account is unlimited."""
    if session.get("admin"):
        return True, 0, None
    try:
        name = session.get("user", "")
        rec = user_get(name) or {}
        limit = int(rec.get("limit", DAILY)) if kind == "deck" else REGEN
        used = used_today(kind, name)
        return used < limit, used, limit
    except Exception:
        return True, 0, None  # storage hiccup: do not block the user

def bump(kind):
    try:
        kv_incr(f"slide:use:{kind}:{session.get('user', '')}:{day()}")
    except Exception:
        pass

# data cleaning (anything from the browser is trimmed before it is stored or exported)
def clip(v, n):
    return str(v if v is not None else "")[:n]

def clean_crop(m):
    if not isinstance(m, dict):
        return None
    def num(k, lo, hi, default):
        try:
            return max(lo, min(hi, float(m.get(k, default))))
        except (TypeError, ValueError):
            return default
    return {"preset": clip(m.get("preset"), 20), "aspect": num("aspect", 0.2, 6, 1),
            "zoom": num("zoom", 1, 6, 1), "panX": num("panX", -5000, 5000, 0),
            "panY": num("panY", -5000, 5000, 0),
            "w": int(num("w", 1, 2000, 720)), "h": int(num("h", 1, 2000, 720))}

def clean_slide(sl):
    sl = sl if isinstance(sl, dict) else {}
    bl = sl.get("bullets") if isinstance(sl.get("bullets"), list) else []
    img = clip(sl.get("customImage"), 700_000)
    if not (img.startswith("data:image/") and ";base64," in img):
        img = ""
    media = "picture" if sl.get("mediaType") == "picture" and img else "emoji"
    return {"title": clip(sl.get("title"), 150), "emoji": clip(sl.get("emoji"), 8) or "\u2728",
            "image": clip(sl.get("image"), 80), "notes": clip(sl.get("notes"), 800),
            "bullets": [clip(b, 200) for b in bl[:6]],
            "mediaType": media, "customImage": img,
            "imageCropMeta": clean_crop(sl.get("imageCropMeta")) if img else None}

def clean_deck(d):
    d = d if isinstance(d, dict) else {}
    sl = d.get("slides") if isinstance(d.get("slides"), list) else []
    img = clip(d.get("customImage"), 700_000)
    if not (img.startswith("data:image/") and ";base64," in img):
        img = ""
    return {"title": clip(d.get("title"), 150), "subtitle": clip(d.get("subtitle"), 250),
            "emoji": clip(d.get("emoji"), 8) or "\u2728", "image": clip(d.get("image"), 80),
            "notes": clip(d.get("notes"), 800), "lang": clip(d.get("lang"), 10),
            "pics": d.get("pics") is not False,
            "visual": d.get("visual") if d.get("visual") in ("photo", "emoji", "text") else ("emoji" if d.get("pics") is False else "photo"),
            "mediaType": "picture" if d.get("mediaType") == "picture" and img else "emoji",
            "customImage": img, "imageCropMeta": clean_crop(d.get("imageCropMeta")) if img else None,
            "slides": [clean_slide(x) for x in sl[:12]]}

def hash_pw(pw, salt):
    return hashlib.pbkdf2_hmac("sha256", pw.encode(), bytes.fromhex(salt), 200_000).hex()

def check_pw(pw, rec):
    return hmac.compare_digest(hash_pw(pw, rec["salt"]), rec["hash"])

def admin_only():
    return session.get("ok") is True and session.get("admin") is True and session.get("user") == USER.lower()

def acc_reply(**extra):
    rows = []
    for name, rec in sorted(users_all().items()):
        try:
            used = used_today("deck", name)
        except Exception:
            used = 0
        rows.append({"name": name, "used": used, "limit": rec.get("limit", DAILY), "disabled": bool(rec.get("disabled"))})
    return jsonify(users=rows, persistent=PERSISTENT, default_limit=DAILY, **extra)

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
        if os.getenv("VERCEL") and not PERSISTENT:
            return acc_reply(error="Account not created: no database is connected, so it would be lost. "
                                   "Add Upstash Redis in Vercel, then redeploy.")
        if name == USER.lower() or user_get(name):
            return acc_reply(error="That username already exists.")
        salt = secrets.token_hex(16)
        user_put(name, {"salt": salt, "hash": hash_pw(pw, salt), "created": int(time.time())})
        return acc_reply(message=f"Account '{name}' created.")
    except Exception:
        return jsonify(error="Could not save the account. Please try again.", users=[], persistent=PERSISTENT), 502

@app.post("/api/accounts/update")
def accounts_update():
    if not admin_only():
        return jsonify(error="Not allowed."), 403
    d = request.get_json(silent=True) or {}
    name = str(d.get("username", "")).strip().lower()
    try:
        rec = user_get(name)
        if not rec:
            return acc_reply(error="Account not found.")
        if d.get("password"):
            pw = str(d["password"])
            if len(pw) < 6:
                return acc_reply(error="Password must be at least 6 characters.")
            rec["salt"] = secrets.token_hex(16)
            rec["hash"] = hash_pw(pw, rec["salt"])
        if d.get("limit") not in (None, ""):
            try:
                rec["limit"] = max(0, min(200, int(d["limit"])))
            except ValueError:
                return acc_reply(error="Limit must be a number.")
        if "disabled" in d:
            rec["disabled"] = bool(d["disabled"])
        user_put(name, rec)
        return acc_reply(message=f"Account '{name}' updated.")
    except Exception:
        return jsonify(error="Could not update the account. Please try again.", users=[], persistent=PERSISTENT), 502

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

_FOUND = None

def discover_models(key):
    """Ask the API which models exist, so a renamed or extra model can still be used as a fallback."""
    global _FOUND
    if _FOUND is None:
        _FOUND = []
        try:
            r = requests.get("https://generativelanguage.googleapis.com/v1beta/models?pageSize=200",
                             headers={"x-goog-api-key": key}, timeout=10)
            skip = ("image", "tts", "audio", "live", "embed", "robotics", "vision", "computer", "learnlm", "gemma", "aqa", "imagen", "veo")
            for m in r.json().get("models", []):
                n = m.get("name", "").split("/")[-1]
                if n.startswith("gemini") and "generateContent" in m.get("supportedGenerationMethods", []) and not any(x in n for x in skip):
                    _FOUND.append(n)
            _FOUND.sort(key=lambda n: ("preview" in n or "exp" in n, "pro" in n))
        except Exception:
            pass
    return _FOUND

def _call_model(key, model, system, ask):
    """One model, with low thinking first and a retry without it if the model rejects that setting."""
    body, status = {}, 0
    for thinking in (True, False):
        cfg = {"responseMimeType": "application/json", "maxOutputTokens": 8000}
        if thinking:
            cfg["thinkingConfig"] = {"thinkingLevel": "low"}
        try:
            r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
                timeout=40, headers={"x-goog-api-key": key},
                json={"systemInstruction": {"parts": [{"text": system}]},
                      "contents": [{"role": "user", "parts": [{"text": ask}]}],
                      "generationConfig": cfg})
        except requests.exceptions.RequestException:
            return {"error": {"message": "Request timed out."}}, 504
        status = r.status_code
        body = r.json() if r.headers.get("content-type", "").startswith("application/json") else {}
        if status == 400 and thinking:
            continue  # this model may not accept thinkingConfig
        break
    return body, status

def ask_gemini(key, system, ask):
    """Try several models (each has its own capacity), with short waits, within about 100 seconds."""
    first = [m for m in (os.getenv("GEMINI_MODEL"), "gemini-3.8-flash", "gemini-4-hydrogen") if m]
    started, tried, limit_hit = time.time(), [], None
    body, status = {}, 0
    queue = list(dict.fromkeys(first))
    while queue or len(tried) < 6:
        if not queue:
            queue = [m for m in discover_models(key) if m not in tried][:3]
            if not queue:
                break
        model = queue.pop(0)
        tried.append(model)
        for attempt in (1, 2):
            body, status = _call_model(key, model, system, ask)
            if status == 200:
                return body, 200
            if status == 429 and limit_hit is None:
                limit_hit = (body, status)
            if status == 503 and attempt == 1 and time.time() - started < 60:
                time.sleep(2)  # busy: one quick retry on the same model
                continue
            break
        if time.time() - started > 100:
            break
    return limit_hit or (body, status)

def gate():
    """Common check for every action that uses the AI or stored data."""
    if not allowed():
        return jsonify(error="Please log in again."), 401
    if not session.get("admin"):
        try:
            rec = user_get(session.get("user", ""))
            if not rec or rec.get("disabled"):
                session.clear()
                return jsonify(error="Please log in again."), 401
        except Exception:
            pass
    return None

def backup_text(system, ask):
    """Optional backup AI (Groq, OpenAI-compatible). Used only if Gemini fails and GROQ_API_KEY is set."""
    key = os.getenv("GROQ_API_KEY")
    if not key:
        return None
    try:
        r = requests.post("https://api.groq.com/openai/v1/chat/completions", timeout=45,
            headers={"Authorization": f"Bearer {key}"},
            json={"model": os.getenv("GROQ_MODEL", "openai/gpt-oss-120b"), "temperature": 0.7, "max_tokens": 6000,
                  "messages": [{"role": "system", "content": system}, {"role": "user", "content": ask}]})
        if r.ok:
            return r.json()["choices"][0]["message"]["content"]
        app.logger.error("backup AI %s %s", r.status_code, r.text[:300])
    except Exception:
        app.logger.exception("backup AI failed")
    return None

def ai_json(system, ask):
    """Return (data, None) or (None, (json_body, http_status)). Gemini first, backup AI second."""
    key = os.getenv("GEMINI_API_KEY")
    text, err = None, ({"code": "config", "error": "The service is not set up correctly. Please contact the admin."}, 500)
    if key:
        body, status = ask_gemini(key, system, ask)
        if status == 200:
            try:
                text = "".join(p.get("text", "") for p in body["candidates"][0]["content"]["parts"] if not p.get("thought"))
            except Exception:
                text = None
        else:
            err = friendly(body, status)
    if text is None:
        text = backup_text(system, ask)
    if text is None:
        return None, err
    try:
        return json.loads(text[text.find("{"):text.rfind("}") + 1]), None
    except Exception:
        app.logger.exception("AI reply was not JSON")
        return None, ({"code": "error", "error": "The AI reply could not be understood. Please try again."}, 502)

def quota_reply(kind, limit):
    what = "presentations" if kind == "deck" else "slide rewrites"
    return jsonify(code="quota", error=f"You have used all {limit} {what} for today.", limit=limit, what=what,
                   reset_at=next_utc_midnight().isoformat()), 429

@app.post("/api/generate")
def generate():
    g = gate()
    if g:
        return g
    ok, used, limit = quota_left("deck")
    if not ok:
        return quota_reply("deck", limit)
    d = request.get_json(silent=True) or {}
    try:
        n = min(12, max(3, int(d.get("count") or 6)))
    except (TypeError, ValueError):
        n = 6
    system = ('Write a natural, specific presentation, like an experienced human teacher or consultant. '
              'Vary slide titles; avoid cliches. Do not invent statistics. Reply with JSON only: '
              '{"title":str,"subtitle":str,"emoji":str,"image":str,"notes":str,"slides":[{"title":str,"emoji":str,"bullets":[str],"image":str,"notes":str}]}. '
              'Use the number of bullets per slide that the Detail option asks for (3-6), each under 10 words, and match the requested tone and audience. "emoji" is ONE emoji that fits the topic. '
              '"image" is a 2-4 word ENGLISH photo search query that visually matches that slide. '
              '"notes" is a 2-3 sentence speaker script for that slide, in the presentation language.')
    ask = (f"Type: {d.get('type')}\nSuggested flow: {TYPES.get(d.get('type'), '')}\nLanguage: {language(d)} (write title, subtitle, bullets and notes only in this language)\n"
           f"Content slides: {n}\nTone: {str(d.get('tone') or 'Professional')[:40]}\nAudience: {str(d.get('aud') or 'General audience')[:40]}\n"
           f"Detail: {str(d.get('detail') or 'Balanced (4-5 points)')[:40]}\nRequest: {str(d.get('prompt'))[:2000]}")
    data, err = ai_json(system, ask)
    if err:
        return jsonify(err[0]), err[1]
    bump("deck")
    return jsonify(data)

@app.post("/api/regen")
def regen():
    g = gate()
    if g:
        return g
    ok, used, limit = quota_left("regen")
    if not ok:
        return quota_reply("regen", limit)
    d = request.get_json(silent=True) or {}
    sl, topic, instr = clean_slide(d.get("slide")), clip(d.get("topic"), 200), clip(d.get("instruction"), 300)
    sample = " ".join([sl["title"], topic] + sl["bullets"])
    lang = "Bangla" if re.search("[\u0980-\u09ff]", sample) else "English"
    system = ('You rewrite ONE slide of a presentation. Reply with JSON only: '
              '{"title":str,"emoji":str,"bullets":[str],"image":str,"notes":str}. 3-6 bullets, each under 10 words. '
              '"image" is a 2-4 word ENGLISH photo search query. "notes" is a 2-3 sentence speaker script. Do not invent statistics.')
    ask = (f"Presentation topic: {topic}\nLanguage: {lang}\nCurrent slide title: {sl['title']}\nCurrent bullets: {' | '.join(sl['bullets'])}\n"
           f"Change request: {instr or 'Rewrite this slide with fresh, clearer wording.'}")
    data, err = ai_json(system, ask)
    if err:
        return jsonify(err[0]), err[1]
    new = clean_slide(data)
    if not new["bullets"]:
        return jsonify(code="error", error="The AI reply could not be understood. Please try again."), 502
    # Keep the user's uploaded picture across a text-only rewrite.
    new["mediaType"], new["customImage"], new["imageCropMeta"] = sl["mediaType"], sl["customImage"], sl["imageCropMeta"]
    bump("regen")
    return jsonify(new)

@app.get("/api/me")
def me():
    if not allowed():
        return jsonify(error="Please log in again."), 401
    ok, used, limit = quota_left("deck")
    return jsonify(user=session.get("user"), admin=bool(session.get("admin")), used=used, limit=limit)

# ---------- history ("My presentations") ----------
def hkey():
    return f"slide:hist:{session.get('user', '')}"

@app.get("/api/history")
def hist_list():
    g = gate()
    if g:
        return g
    try:
        items = []
        for raw in kv_hgetall(hkey()).values():
            r = json.loads(raw)
            items.append({"id": r["id"], "title": r.get("title", ""), "updated": r.get("updated", 0), "slides": len(r["deck"]["slides"])})
        items.sort(key=lambda x: -x["updated"])
        return jsonify(items=items)
    except Exception:
        return jsonify(error="Could not load your presentations. Please try again."), 502

@app.get("/api/history/<hid>")
def hist_get(hid):
    g = gate()
    if g:
        return g
    try:
        raw = kv_hget(hkey(), hid) if re.fullmatch(r"[a-f0-9]{12}", hid) else None
        if not raw:
            return jsonify(error="That presentation was not found."), 404
        r = json.loads(raw)
        return jsonify(id=r["id"], deck=r["deck"], theme=r.get("theme", "Midnight"))
    except Exception:
        return jsonify(error="Could not open the presentation. Please try again."), 502

@app.post("/api/history")
def hist_save():
    g = gate()
    if g:
        return g
    d = request.get_json(silent=True) or {}
    deck = clean_deck(d.get("deck"))
    if not deck["slides"]:
        return jsonify(error="Nothing to save."), 400
    theme = d.get("theme") if d.get("theme") in THEMES else "Midnight"
    try:
        hid, created = str(d.get("id") or ""), int(time.time())
        old = kv_hget(hkey(), hid) if re.fullmatch(r"[a-f0-9]{12}", hid) else None
        if old:
            created = json.loads(old).get("created", created)
        else:
            hid = secrets.token_hex(6)
        kv_hset(hkey(), hid, json.dumps({"id": hid, "title": deck["title"], "created": created, "updated": int(time.time()), "theme": theme, "deck": deck}))
        rows = sorted((json.loads(v) for v in kv_hgetall(hkey()).values()), key=lambda r: r.get("updated", 0))
        for r in rows[:-30]:  # keep the 30 newest
            kv_hdel(hkey(), r["id"])
        return jsonify(id=hid)
    except Exception:
        return jsonify(error="Could not save. Please try again."), 502

@app.post("/api/history/delete")
def hist_delete():
    g = gate()
    if g:
        return g
    hid = str((request.get_json(silent=True) or {}).get("id", ""))
    try:
        if re.fullmatch(r"[a-f0-9]{12}", hid):
            kv_hdel(hkey(), hid)
        return hist_list()
    except Exception:
        return jsonify(error="Could not delete. Please try again."), 502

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
    deck = clean_deck((request.get_json(silent=True) or {}).get("deck"))
    wb = Workbook()
    ws = wb.active
    ws.title = "Slides"
    ws.append(["Slide", "Title", "Points", "Speaker notes"])
    ws.append([1, deck["title"], deck["subtitle"], deck["notes"]])
    for n, item in enumerate(deck["slides"], 2):
        ws.append([n, str(item.get("title", "")), "\n".join("• " + b for b in item["bullets"]), item["notes"]])
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = "s"  # never treat text as a formula
            face = "Kalpurush" if re.search("[\u0980-\u09ff]", str(cell.value)) else "Calibri"
            cell.font = Font(name=face, bold=cell.row == 1, color="FFFFFF" if cell.row == 1 else "000000")
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="3B2A8C")
    for col, width in zip("ABCD", (8, 38, 70, 60)):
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
    d = request.get_json(silent=True) or {}
    return send_file(build(clean_deck(d.get("deck")), d.get("theme"), bool(d.get("noimg"))), as_attachment=True, download_name="presentation.pptx",
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation")

PAGE = r"""<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover"><meta name="theme-color" content="#0b1026"><title>AI Slide Maker</title>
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

body{position:relative;overflow-x:hidden}
body::before,body::after{content:"";position:fixed;z-index:-1;border-radius:50%;filter:blur(70px);opacity:.5;animation:drift 18s ease-in-out infinite alternate}
body::before{width:440px;height:440px;left:-140px;top:8%;background:#6d4aff}
body::after{width:400px;height:400px;right:-120px;bottom:4%;background:#14b8a6;animation-delay:-9s}
@keyframes drift{to{transform:translate3d(70px,-50px,0) scale(1.15)}}
.top{justify-content:flex-end}
.hero{display:grid;grid-template-columns:1.25fr .75fr;align-items:center;gap:20px;margin:0 0 22px}
.hero h1{margin:0 0 6px;font-size:2.8rem;line-height:1.1}.hero .sub{margin:0 0 14px}
.badges{display:flex;flex-wrap:wrap;gap:8px}.badges span{font-size:13px;padding:5px 12px;border-radius:20px;background:#ffffff1a;border:1px solid #ffffff2a}
.stack{position:relative;height:200px;perspective:900px}
.stack i{position:absolute;left:50%;top:34px;width:230px;height:132px;margin-left:-115px;border-radius:16px;box-shadow:0 34px 40px #000a,inset 0 1px 0 #fff6;
 background:linear-gradient(#ffffffaa,#ffffffaa) 18px 20px/80px 9px no-repeat,linear-gradient(#ffffff66,#ffffff66) 18px 46px/150px 6px no-repeat,linear-gradient(#ffffff55,#ffffff55) 18px 62px/120px 6px no-repeat,linear-gradient(#ffffff55,#ffffff55) 18px 78px/136px 6px no-repeat,linear-gradient(#0b102655,#0b102655) 170px 70px/44px 44px no-repeat,linear-gradient(135deg,#8ea2ff,#5eead4)}
.stack i:nth-child(1){animation:f1 7s ease-in-out infinite;opacity:.6}.stack i:nth-child(2){animation:f2 6s ease-in-out infinite;filter:hue-rotate(60deg)}.stack i:nth-child(3){animation:f3 5s ease-in-out infinite;filter:hue-rotate(150deg)}
@keyframes f1{0%,100%{transform:rotateY(-26deg) rotateX(14deg) translate3d(-70px,0,-90px)}50%{transform:rotateY(-26deg) rotateX(14deg) translate3d(-70px,-10px,-90px)}}
@keyframes f2{0%,100%{transform:rotateY(-26deg) rotateX(14deg) translate3d(-10px,14px,0)}50%{transform:rotateY(-26deg) rotateX(14deg) translate3d(-10px,2px,0)}}
@keyframes f3{0%,100%{transform:rotateY(-26deg) rotateX(14deg) translate3d(52px,28px,90px)}50%{transform:rotateY(-26deg) rotateX(14deg) translate3d(52px,14px,90px)}}
.panel{transform:none}
.step{display:flex;align-items:center;gap:10px;margin:22px 0 10px;font-weight:700}
.step:first-child{margin-top:0}
.step b{width:28px;height:28px;border-radius:50%;display:grid;place-items:center;font-size:14px;background:linear-gradient(135deg,#5eead4,#8ea2ff);color:#062925;box-shadow:0 4px 10px #0006}
.cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(100px,1fr));gap:12px;perspective:800px}
button.cardopt{margin:0;padding:14px 8px;font:600 14px Poppins,sans-serif;color:#fff;text-align:center;border:1px solid #ffffff30;border-radius:16px;
 background:linear-gradient(145deg,#ffffff22,#ffffff08);box-shadow:0 10px 20px #0005,inset 0 1px 0 #fff3;transition:transform .2s,box-shadow .2s}
button.cardopt:hover{transform:translateY(-4px) rotateX(8deg)}button.cardopt:active{transform:translateY(0)}
button.cardopt.on{border-color:#5eead4;box-shadow:0 0 0 2px #5eead4,0 16px 28px #0008,0 0 24px #5eead455;background:linear-gradient(145deg,#5eead43a,#ffffff10)}
.cardopt .ico{display:block;font-size:30px;margin-bottom:4px;filter:drop-shadow(0 6px 6px #0008)}
.cardopt .mini{display:block;height:46px;border-radius:10px;margin-bottom:8px;position:relative;box-shadow:0 8px 14px #0007,inset 0 1px 0 #fff4}
.cardopt .mini::before{content:"";position:absolute;left:10px;top:10px;width:22px;height:22px;border-radius:50%;background:var(--a);box-shadow:0 4px 8px #0006}
.cardopt .mini::after{content:"";position:absolute;right:10px;top:14px;width:46%;height:6px;border-radius:3px;background:var(--t);opacity:.8;box-shadow:0 12px 0 -1px var(--t)}
.opts{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:6px 14px}
.opts label{font-size:13px;opacity:.95;display:block}.opts label>select,.opts label>.seg,.opts label>input{margin-top:4px}
input[type=range]{padding:0;border:0;background:none;accent-color:#5eead4;height:30px;margin-bottom:6px}
.seg{display:flex;gap:4px;padding:4px;border-radius:12px;background:#10173a;border:1px solid #ffffff30;margin-bottom:12px}
.seg button{flex:1;margin:0;padding:7px 4px;font-size:13px;background:transparent;color:#cdd6ff;box-shadow:none;border-radius:9px}
.seg button.on{background:linear-gradient(135deg,#5eead4,#8ea2ff);color:#062925}
.pic{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:10px 14px;margin-top:4px;border-radius:12px;background:#10173a;border:1px solid #ffffff30}
.switch{position:relative;display:inline-block;width:52px;height:28px;flex:none}.switch input{position:absolute;opacity:0;width:0;height:0;margin:0;padding:0}
.switch i{position:absolute;inset:0;border-radius:20px;background:#ffffff33;transition:.2s}
.switch i::after{content:"";position:absolute;left:3px;top:3px;width:22px;height:22px;border-radius:50%;background:#fff;transition:.2s;box-shadow:0 2px 6px #0006}
.switch input:checked+i{background:#14b8a6}.switch input:checked+i::after{transform:translateX(24px)}
#make{font-size:18px;padding:16px 36px;background:linear-gradient(135deg,#5eead4,#8ea2ff);box-shadow:0 7px 0 #3f7fa8,0 18px 28px #000a,0 0 30px #5eead444}
#make:active{transform:translateY(5px);box-shadow:0 2px 0 #3f7fa8,0 8px 14px #000a}
#more{padding:14px 20px}
@media(max-width:700px){.hero{grid-template-columns:1fr}.stack{display:none}.hero h1{font-size:2.2rem}}
@media(prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}
#prog{padding:12px 14px 12px 18px;background:#1c1b1a;border-color:#ffffff22}
#prog .top{display:flex;align-items:center;gap:12px}.ptxt{font-size:16px;color:#b7b4ae;flex:1;min-width:0}.ptxt #elapsed{margin-left:6px;color:#8d8a84}
#prog .top b{margin-left:0;font-size:14px;color:#e8825f}#stage-label{margin:6px 0 0 32px;font-size:12.5px;color:#8d8a84;min-height:1em}
.dots{display:grid;grid-template-columns:repeat(2,8px);gap:5px;flex:none;transform:rotate(45deg)}
.dots i{width:8px;height:8px;border-radius:50%;background:#e8825f;animation:dotp 1.2s ease-in-out infinite}
.dots i:nth-child(2){animation-delay:.15s}.dots i:nth-child(4){animation-delay:.3s}.dots i:nth-child(3){animation-delay:.45s}
@keyframes dotp{0%,100%{opacity:.25;transform:scale(.7)}50%{opacity:1;transform:scale(1.15)}}
#bar{height:6px;margin-top:8px}#fill{background:linear-gradient(90deg,#e8825f,#f6b48f)}
.promptrow{display:flex;gap:14px;align-items:flex-start}.promptrow textarea{flex:1}
button.mic{position:relative;flex:none;width:46px;height:46px;margin:0;padding:0;border-radius:50%;color:#062925;display:grid;place-items:center;
 background:radial-gradient(circle at 32% 26%,#ffffffcc 0,#ffffff00 34%),radial-gradient(circle at 50% 40%,#8ef5e2,#2fb8a2 70%,#1a7f6f);
 box-shadow:0 5px 0 #12695c,0 10px 14px #000a,inset 0 -4px 6px #0b6b5d88,inset 0 3px 5px #ffffff88;transition:transform .15s,box-shadow .15s}
button.mic:hover{transform:translateY(-2px)}button.mic:active{transform:translateY(4px);box-shadow:0 1px 0 #12695c,0 4px 8px #000a,inset 0 -4px 6px #0b6b5d88,inset 0 3px 5px #ffffff88}
button.mic .ring{position:absolute;inset:-4px;border-radius:50%;border:2px solid transparent;pointer-events:none}
button.mic.live{color:#fff;background:radial-gradient(circle at 32% 26%,#ffffffbb 0,#ffffff00 34%),radial-gradient(circle at 50% 40%,#ff8a9b,#e11d48 70%,#9f1239);box-shadow:0 5px 0 #7f1233,0 10px 14px #000a,inset 0 -4px 6px #7f123388,inset 0 3px 5px #ffffff77}
button.mic.live .ring{border-color:#fb7185;animation:ringp 1.2s ease-out infinite}
@keyframes ringp{0%{transform:scale(.9);opacity:1}100%{transform:scale(1.45);opacity:0}}
#micnote{min-height:1.4em;margin:-4px 0 10px;font-size:13px;color:#fda4af}
@media(max-width:500px){button.mic{width:42px;height:42px}}
#menu{width:min(470px,94vw);padding:22px}
dialog{background:linear-gradient(150deg,#262e70,#141845);border-color:#ffffff33}
dialog::backdrop{background:#000b;backdrop-filter:blur(4px)}
dialog[open]{animation:dlg .38s cubic-bezier(.2,.9,.3,1.15)}
@keyframes dlg{from{opacity:0;transform:perspective(900px) rotateX(-16deg) translateY(28px) scale(.93)}to{opacity:1;transform:none}}
.dh{display:flex;justify-content:space-between;align-items:flex-start;gap:10px;margin-bottom:16px}.dh h3{margin:0;font-size:1.25rem}.dh p{margin:2px 0 0;font-size:13px;opacity:.7}
dialog button.x{display:grid;place-items:center;width:34px;height:34px;margin:0;padding:0;border-radius:50%;background:#ffffff22;color:#fff;box-shadow:none;font-size:14px}
dialog button.x:hover{background:#f43f5e}
.fmt{display:grid;grid-template-columns:1fr 1fr;gap:16px;perspective:900px}
dialog button.tile{margin:0;padding:18px 10px 14px;display:flex;flex-direction:column;align-items:center;gap:6px;color:#fff;font:700 15px Poppins,sans-serif;text-align:center;
 background:linear-gradient(160deg,#ffffff1f,#ffffff08);border:1px solid #ffffff2a;border-radius:22px;box-shadow:0 12px 22px #0007,inset 0 1px 0 #fff3;transition:transform .2s,box-shadow .2s}
dialog button.tile small{font:400 11.5px Poppins,sans-serif;opacity:.7}
dialog button.tile:hover{transform:translateY(-5px);box-shadow:0 20px 32px #000b,inset 0 1px 0 #fff4}dialog button.tile:active{transform:translateY(1px)}
.ti{width:70px;height:70px;margin-bottom:8px;border-radius:22px;display:grid;place-items:center;background:var(--g);
 box-shadow:0 7px 0 var(--d),0 16px 20px #0009,inset 0 3px 6px #ffffff88,inset 0 -6px 10px #0003;animation:bob 3.6s ease-in-out infinite}
.ti svg{filter:drop-shadow(0 3px 3px #0004)}
.ti-ppt{--g:linear-gradient(145deg,#ffb067,#e0522b);--d:#a63a1c}.ti-pdf{--g:linear-gradient(145deg,#ff8095,#d6244a);--d:#98183a;animation-delay:-.9s}
.ti-xls{--g:linear-gradient(145deg,#5eea8f,#15803d);--d:#0e5a2a;animation-delay:-1.8s}.ti-prn{--g:linear-gradient(145deg,#7db8ff,#2563eb);--d:#1a45a8;animation-delay:-2.7s}
@keyframes bob{0%,100%{transform:translateY(0)}50%{transform:translateY(-3px)}}
.ti-ppt .b1,.ti-ppt .b2,.ti-ppt .b3{transform-box:fill-box;transform-origin:50% 100%;animation:grow 2.6s ease-in-out infinite}
.ti-ppt .b2{animation-delay:.25s}.ti-ppt .b3{animation-delay:.5s}@keyframes grow{0%,100%{transform:scaleY(.6)}50%{transform:scaleY(1)}}
.ti-pdf .scan{animation:scan 2.8s ease-in-out infinite;opacity:0}@keyframes scan{0%{transform:translateY(0);opacity:0}15%,80%{opacity:.4}100%{transform:translateY(20px);opacity:0}}
.ti-xls .c{animation:cell 2.4s ease-in-out infinite}.ti-xls .c:nth-of-type(2){animation-delay:.15s}.ti-xls .c:nth-of-type(3){animation-delay:.3s}.ti-xls .c:nth-of-type(4){animation-delay:.45s}
.ti-xls .c:nth-of-type(5){animation-delay:.6s}.ti-xls .c:nth-of-type(6){animation-delay:.75s}.ti-xls .c:nth-of-type(7){animation-delay:.9s}.ti-xls .c:nth-of-type(8){animation-delay:1.05s}.ti-xls .c:nth-of-type(9){animation-delay:1.2s}
@keyframes cell{0%,100%{opacity:1}50%{opacity:.45}}
.ti-prn .out{animation:slide 2.8s ease-in-out infinite}.ti-prn .paper{animation:slide 2.8s ease-in-out infinite reverse;opacity:.9}@keyframes slide{0%,100%{transform:translateY(-3px)}50%{transform:translateY(2px)}}
#pop #popicon{animation:popin .5s cubic-bezier(.2,1.4,.4,1)}@keyframes popin{from{transform:scale(.3) rotate(-30deg);opacity:0}to{transform:none;opacity:1}}
[hidden]{display:none!important}
/* slow colour-shifting background: blue on the left, green on the right, drifting through other colours */
body::before,body::after{width:46vmax;height:46vmax;filter:blur(90px);opacity:.55;animation:drift 45s ease-in-out infinite alternate,hue 90s linear infinite}
body::before{left:-18vmax;top:-6vmax;bottom:auto;background:#2563eb}
body::after{right:-18vmax;bottom:-8vmax;top:auto;left:auto;background:#10b981;animation-delay:-20s,-45s}
@keyframes hue{from{filter:blur(90px) hue-rotate(0deg)}to{filter:blur(90px) hue-rotate(360deg)}}
@keyframes drift{to{transform:translate3d(8vmax,5vmax,0) scale(1.12)}}
.slidewrap{margin:26px 0}.slidewrap .holder{margin:0 0 10px}
.tb{display:flex;flex-wrap:wrap;gap:8px}
.tb button{margin:0;padding:7px 12px;font-size:13px;border-radius:10px;background:#ffffff1c;color:#fff;box-shadow:none;border:1px solid #ffffff2a}
.tb button:hover{background:#ffffff33}.tb button:disabled{opacity:.35}.tb button.rw{background:linear-gradient(135deg,#5eead4,#8ea2ff);color:#062925;border:0}
#quota{font-size:13px;opacity:.8;margin:4px 0 0}
#ed{width:min(520px,94vw);max-height:92vh;overflow:auto}#ed label{display:block;font-size:13px;margin:0 0 2px}
.edbtn{display:grid;grid-template-columns:1fr 1fr;gap:12px}.edbtn button{margin:0}
#ed .seg{margin-bottom:12px}#ed-mediaseg button{display:block;width:auto}
#ed .names{display:block;margin:0 0 6px}
.picbox{display:flex;align-items:center;gap:12px;padding:10px;margin:0 0 8px;border-radius:12px;background:#10173a;border:1px dashed #ffffff44;transition:border-color .2s,background .2s}
.picbox.over{border-color:#5eead4;background:#5eead420}
#edthumb{width:92px;height:76px;flex:none;border-radius:10px;object-fit:cover;background:#ffffff14;border:1px solid #ffffff2a;box-shadow:0 6px 12px #0006}
#edph{flex:1;min-width:0;font-size:12.5px;color:#cdd6ff;opacity:.8}
#edpicacts{display:flex;flex-wrap:wrap;gap:6px;justify-content:flex-end}
#edpicacts button,#ed-choose{display:inline-block;width:auto;margin:0;padding:7px 11px;font:600 12.5px Poppins,sans-serif;border-radius:9px;background:#ffffff22;color:#fff;border:1px solid #ffffff2a;box-shadow:none;cursor:pointer}
#edpicacts button:hover,#ed-choose:hover{background:#ffffff33}
#ed-choose{background:linear-gradient(135deg,#5eead4,#8ea2ff);color:#062925;border:0}
#edpicacts button.rw{background:linear-gradient(135deg,#5eead4,#8ea2ff);color:#062925;border:0}
#edpicacts button.danger{background:#e11d48;color:#fff;border:0}
#edpicacts button:disabled{opacity:.35;cursor:not-allowed}
#ed-picerr{font-size:12.5px;min-height:1.2em;margin:0 0 10px}
#crop{width:min(520px,94vw);max-height:94vh;overflow:auto}
#crop .opts{margin-bottom:12px}
#cropview{position:relative;width:100%;max-width:440px;margin:0 auto 14px;border-radius:12px;overflow:hidden;background:#080d20;border:1px solid #ffffff33;box-shadow:0 18px 30px #0008;touch-action:none;cursor:grab}
#cropview.grabbing{cursor:grabbing}
#cropcanvas{display:block;width:100%;height:100%}
#cropgrid{position:absolute;inset:0;pointer-events:none;box-shadow:inset 0 0 0 2px #5eead4;background:linear-gradient(90deg,transparent 33.2%,#ffffff33 33.3%,#ffffff33 33.5%,transparent 33.6%,transparent 66.4%,#ffffff33 66.5%,#ffffff33 66.7%,transparent 66.8%),linear-gradient(0deg,transparent 33.2%,#ffffff33 33.3%,#ffffff33 33.5%,transparent 33.6%,transparent 66.4%,#ffffff33 66.5%,#ffffff33 66.7%,transparent 66.8%)}
#crophint{font-size:12px;opacity:.7;text-align:center;margin:-6px 0 12px}
#hist{width:min(520px,94vw);max-height:90vh;overflow:auto}#acc{width:min(600px,94vw);max-height:90vh;overflow:auto}
#hlist .hrow{display:flex;gap:8px;align-items:center;padding:10px 0;border-top:1px solid #ffffff22}.hrow .ht{flex:1;min-width:0}
.hrow b{display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.hrow small{opacity:.65}
#hlist .hrow button{display:inline-block;width:auto;margin:0;padding:6px 12px;font-size:13px;box-shadow:none}#hlist .hrow button.danger{background:#e11d48;color:#fff}
#accs>div{flex-wrap:wrap}#accs>div>span:last-child{display:flex;gap:6px;flex-wrap:wrap}
#accs button{background:#ffffff26;color:#fff}#accs button.danger{background:#e11d48}
#pm{position:fixed;inset:0;z-index:50;background:#05060f;overflow:hidden}
#pmstage{position:absolute;left:50%;top:calc(50% - 32px);width:960px;height:540px;cursor:pointer}
#pmnotes{position:absolute;left:0;right:0;bottom:calc(60px + env(safe-area-inset-bottom));padding:14px 22px;background:#000d;color:#e8ecff;font-size:18px;line-height:1.5;max-height:34vh;overflow:auto}
.pmbar{position:absolute;left:0;right:0;bottom:0;min-height:56px;display:flex;align-items:center;justify-content:center;gap:10px;padding:0 10px env(safe-area-inset-bottom)}
.pmbar button{margin:0;padding:8px 16px;font-size:15px;background:#ffffff22;color:#fff;box-shadow:none}.pmbar span{min-width:70px;text-align:center;color:#cdd6ff}
#prog{bottom:calc(22px + env(safe-area-inset-bottom))}
#present{padding:14px 20px}
@media(max-width:600px){
 main{padding:16px 12px 40px}.panel{padding:14px;border-radius:16px}.hero h1{font-size:2rem}.tools{gap:6px}.icon{width:38px;height:38px}
 .cards{grid-template-columns:repeat(3,1fr);gap:8px}button.cardopt{font-size:12px;padding:10px 4px}.cardopt .ico{font-size:24px}.cardopt .mini{height:38px}
 .opts{grid-template-columns:1fr}#make{width:100%;margin:0 0 10px;font-size:17px}#more,#present{margin:0 8px 10px 0}
 .tb button{flex:1 1 calc(33% - 8px)}.chips button{font-size:12px}.fmt{gap:12px}.ti{width:60px;height:60px}
 .pmbar button{padding:8px 12px}#pmnotes{font-size:16px}}
@media print{.tb,#pm,#quota{display:none!important}.slidewrap{margin:0}}
.ticks{grid-column:1/-1;display:flex;flex-flow:row wrap;gap:8px}.ticks>span{flex-basis:100%}.tick{flex:1 1 150px}.tick{display:flex;flex-direction:row;align-items:center;gap:10px;margin:0;padding:10px 12px;border-radius:12px;background:#131a3f;border:1px solid #ffffff2b;cursor:pointer}
.tick:has(:checked){border-color:#5eead4}.tick input{appearance:auto;width:18px;height:18px;margin:0;padding:0;flex:none;accent-color:#14b8a6}
.ticks .tick{display:flex;flex-direction:row;align-items:center;gap:10px;margin:0}.ticks .tick input{margin:0;width:18px;height:18px}
</style></head><body><main>
<header class="top"><div class="tools"><span id="me"></span>
<button class="icon" id="histbtn" title="My presentations" aria-label="My presentations"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg></button>
<!--ADMIN--><button class="icon" id="addacc" title="Add account" aria-label="Add account"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M19 8v6M22 11h-6"/></svg></button><!--/ADMIN-->
<a class="icon" href="/logout" title="Log out" aria-label="Log out"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><path d="M16 17l5-5-5-5"/><path d="M21 12H9"/></svg></a></div></header>
<section class="hero"><div><h1>AI Slide Maker</h1><p class="sub">Describe your topic and get a designed presentation with pictures, ready for PowerPoint, PDF or Excel.</p>
<div class="badges"><span>&#127912; 5 themes</span><span>&#128444; Pictures on every slide</span><span>&#127911; English &amp; Bangla</span><span>&#128190; PPT &middot; PDF &middot; Excel</span></div></div>
<div class="stack" aria-hidden="true"><i></i><i></i><i></i></div></section>
<div class="panel">
<div class="step"><b>1</b>Choose a presentation type</div><div class="cards" id="types"></div><input type="hidden" id="type" value="">
<div class="step"><b>2</b>Pick a look</div><div class="cards" id="themes"></div><input type="hidden" id="theme" value="Midnight">
<div class="step"><b>3</b>Customize</div>
<div class="opts">
<label>Language<div class="seg" id="langseg"><button type="button" data-v="Auto" class="on">Auto</button><button type="button" data-v="English">English</button><button type="button" data-v="Bangla">&#2476;&#2494;&#2434;&#2482;&#2494;</button></div></label>
<label>Tone<select id="tone"><option>Professional</option><option>Friendly</option><option>Academic</option><option>Persuasive</option><option>Storytelling</option><option>Simple and clear</option></select></label>
<label>Audience<select id="aud"></select></label>
<label>Detail<select id="detail"><option>Balanced (4-5 points)</option><option>Concise (3-4 points)</option><option>Detailed (5-6 points)</option></select></label>
<label>Number of slides: <b id="cval">7</b><input id="count" type="range" min="3" max="12" value="7"></label>
<div class="ticks" role="radiogroup" aria-label="Slide visuals"><span>Slide visuals</span><label class="tick"><input type="radio" name="visual" value="photo" checked><span>Photos that match the topic</span></label><label class="tick"><input type="radio" name="visual" value="emoji"><span>Emoji</span></label><label class="tick"><input type="radio" name="visual" value="text"><span>Text only</span></label></div>
</div><input type="hidden" id="lang" value="Auto">
<div class="step"><b>4</b>Describe your topic</div>
<div class="promptrow"><textarea id="prompt" rows="4" placeholder="Type or speak: what is your presentation about?"></textarea>
<button type="button" id="mic" class="mic" title="Speak your topic" aria-label="Speak your topic"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="2" width="6" height="12" rx="3" fill="currentColor" fill-opacity=".25"/><path d="M5 11a7 7 0 0 0 14 0"/><path d="M12 18v4M8 22h8"/></svg><span class="ring"></span></button></div>
<div id="micnote"></div>
<div class="chips"><button type="button">Climate change for Class 10</button><button type="button">Startup pitch for a food delivery app</button><button type="button">Video editing portfolio</button></div>
<button id="make">&#10024; Create slides</button><button id="present" type="button" hidden>&#9654; Present</button><button id="more" type="button" aria-label="Export options" hidden>&#8943;</button><p id="quota"></p><p id="status"></p></div>
<div id="preview"></div>
<div id="pm" hidden><div id="pmstage"></div><div id="pmnotes" hidden></div><div class="pmbar"><button id="pmprev" type="button">&#8249;</button><span id="pmcount"></span><button id="pmnext" type="button">&#8250;</button><button id="pmn" type="button">Notes</button><button id="pmx" type="button">&#10005; Exit</button></div></div>
<div id="prog" hidden><div class="top"><span class="dots" aria-hidden="true"><i></i><i></i><i></i><i></i></span>
<span class="ptxt"><span id="ptitle">Creating your presentation</span> <span id="elapsed">0s</span></span><b id="pct">0%</b>
<button id="cancel" type="button" title="Cancel" aria-label="Cancel">&#10005;</button></div>
<div id="stage-label"></div><div id="bar"><i id="fill"></i></div></div>
<dialog id="menu"><div class="dh"><div><h3>Export presentation</h3><p>Choose a format</p></div><button id="close" class="x" type="button" aria-label="Close">&#10005;</button></div>
<div class="fmt">
<button id="save" class="tile" type="button"><span class="ti ti-ppt"><svg viewBox="0 0 48 48" width="38" height="38"><rect x="6" y="8" width="36" height="26" rx="4" fill="#fff"/><rect class="b1" x="13" y="22" width="5" height="9" rx="1.5" fill="#e0522b"/><rect class="b2" x="21.5" y="17" width="5" height="14" rx="1.5" fill="#ff9a5a"/><rect class="b3" x="30" y="13" width="5" height="18" rx="1.5" fill="#e0522b"/><path d="M24 34v6M17 40h14" stroke="#fff" stroke-width="3" stroke-linecap="round"/></svg></span>PowerPoint<small>.pptx &middot; editable slides</small></button>
<button id="pdf" class="tile" type="button"><span class="ti ti-pdf"><svg viewBox="0 0 48 48" width="38" height="38"><path d="M12 5h17l9 9v27a3 3 0 0 1-3 3H12a3 3 0 0 1-3-3V8a3 3 0 0 1 3-3z" fill="#fff"/><path d="M29 5v9h9z" fill="#ffc2cd"/><rect x="15" y="21" width="18" height="3" rx="1.5" fill="#e11d48"/><rect x="15" y="28" width="14" height="3" rx="1.5" fill="#fda4af"/><rect x="15" y="35" width="16" height="3" rx="1.5" fill="#fda4af"/><rect class="scan" x="11" y="16" width="26" height="3" rx="1.5" fill="#e11d48"/></svg></span>PDF<small>.pdf &middot; share anywhere</small></button>
<button id="xlsx" class="tile" type="button"><span class="ti ti-xls"><svg viewBox="0 0 48 48" width="38" height="38"><rect x="6" y="6" width="36" height="36" rx="5" fill="#fff"/><rect class="c" x="10" y="10" width="8" height="8" rx="2" fill="#15803d"/><rect class="c" x="20" y="10" width="8" height="8" rx="2" fill="#16a34a"/><rect class="c" x="30" y="10" width="8" height="8" rx="2" fill="#16a34a"/><rect class="c" x="10" y="20" width="8" height="8" rx="2" fill="#4ade80"/><rect class="c" x="20" y="20" width="8" height="8" rx="2" fill="#4ade80"/><rect class="c" x="30" y="20" width="8" height="8" rx="2" fill="#86efac"/><rect class="c" x="10" y="30" width="8" height="8" rx="2" fill="#86efac"/><rect class="c" x="20" y="30" width="8" height="8" rx="2" fill="#4ade80"/><rect class="c" x="30" y="30" width="8" height="8" rx="2" fill="#16a34a"/></svg></span>Excel<small>.xlsx &middot; text in a table</small></button>
<button id="print" class="tile" type="button"><span class="ti ti-prn"><svg viewBox="0 0 48 48" width="38" height="38"><rect class="paper" x="14" y="5" width="20" height="15" rx="2" fill="#fff"/><rect x="5" y="18" width="38" height="17" rx="5" fill="#dbeafe"/><circle cx="36" cy="24" r="2" fill="#2563eb"/><rect class="out" x="13" y="29" width="22" height="14" rx="2" fill="#fff" stroke="#93c5fd" stroke-width="1.5"/><rect class="out" x="17" y="34" width="14" height="2.4" rx="1.2" fill="#60a5fa"/><rect class="out" x="17" y="38.5" width="10" height="2.4" rx="1.2" fill="#bfdbfe"/></svg></span>Print<small>Paper or Save as PDF</small></button>
</div></dialog>
<dialog id="ed"><div class="dh"><div><h3 id="edtitle">Edit slide</h3><p>Changes are saved automatically</p></div></div>
<label>Title<input id="ed-t" maxlength="150"></label>
<label>Visual<div class="seg" id="ed-mediaseg"><button type="button" data-v="emoji" class="on">Emoji</button><button type="button" data-v="picture">Picture</button></div></label>
<label id="ed-el">Emoji<input id="ed-e" maxlength="8"></label>
<div id="ed-pl" hidden>
 <span class="names">Custom picture</span>
 <div class="picbox" id="ed-drop">
  <img id="edthumb" alt="Cropped picture" hidden>
  <span id="edph">Drop a picture here or choose a file</span>
  <div id="edpicacts">
   <button id="ed-choose" type="button">Choose picture</button>
   <button id="ed-crop" type="button">Crop / Resize</button>
   <button id="ed-remove" type="button" class="danger">Remove</button>
  </div>
 </div>
 <input type="file" id="ed-file" accept="image/*" hidden>
 <p id="ed-picerr" class="err"></p>
</div>
<label id="ed-sl" hidden>Subtitle<input id="ed-s" maxlength="250"></label>
<label id="ed-bl">Points (one per line, up to 6)<textarea id="ed-b" rows="6"></textarea></label>
<label>Picture keywords (fallback for stock photos)<input id="ed-i" maxlength="80"></label>
<label>Speaker notes<textarea id="ed-n" rows="3"></textarea></label>
<div class="edbtn"><button id="ed-save" type="button">Save</button><button id="ed-cancel" type="button" class="plain">Cancel</button></div></dialog>
<dialog id="crop"><div class="dh"><div><h3>Crop picture</h3><p>Fit your picture to the slide's visual area</p></div><button id="crop-x" class="x" type="button" aria-label="Close">&#10005;</button></div>
 <div class="opts">
  <label>Shape<select id="crop-ratio"><option value="slot">Slide visual slot</option><option value="16:9">16:9</option><option value="4:3">4:3</option><option value="1:1">1:1</option><option value="free">Original</option></select></label>
  <label>Zoom<input id="crop-zoom" type="range" min="1" max="4" step="0.01" value="1"></label>
 </div>
 <div id="cropview"><canvas id="cropcanvas"></canvas><div id="cropgrid"></div></div>
 <p id="crophint">Drag the picture to reposition &middot; scroll to zoom</p>
 <div class="edbtn"><button id="crop-ok" type="button">Apply crop</button><button id="crop-cancel" type="button" class="plain">Cancel</button></div></dialog>
<dialog id="hist"><div class="dh"><div><h3>My presentations</h3><p>Saved automatically after you create them</p></div><button id="histx" class="x" type="button" aria-label="Close">&#10005;</button></div><div id="hlist"></div></dialog>
<dialog id="pop"><div id="popicon"></div><h3 id="poptitle"></h3><p id="popmsg"></p><button id="popok">OK</button></dialog>
<!--ADMIN--><dialog id="acc"><h3>Accounts</h3><input id="nu" placeholder="New username" autocomplete="off"><input id="np" type="password" placeholder="New password (min 6 characters)" autocomplete="new-password">
<button id="mkacc">Create account</button><p id="accmsg"></p><div id="accs"></div><button id="accclose" class="plain" style="margin-top:14px">Close</button></dialog><!--/ADMIN-->
</main>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
<script>
const $=i=>document.getElementById(i);
const THEMES=__THEMEJSON__,TYPELIST=__TYPELIST__,ADMIN=__ADMIN__,ME=__ME__;
const ICONS={"Education":"\u{1F4DA}","Business Pitch":"\u{1F4BC}","Project Report":"\u{1F4CB}","Marketing Plan":"\u{1F4E3}","Research":"\u{1F52C}","Product Launch":"\u{1F680}","Portfolio":"\u{1F3A8}"};
const PX=72,BN=/[\u0980-\u09ff]/;
const EMO="'Segoe UI Emoji','Apple Color Emoji','Noto Color Emoji',sans-serif";
let deck=null,imgs=[],ctl=null,cancelled=false,usePics=true,curId=null,saveT=null;
$("me").textContent=ME;
const aborted=()=>{if(cancelled)throw new DOMException("Cancelled","AbortError")};

/* popup */
function popup(kind,title,msg){$("popicon").className="k-"+kind;$("popicon").textContent=kind==="ok"?"\u2713":kind==="wait"?"\u23F3":"\u2715";
  $("poptitle").textContent=title;$("popmsg").textContent=msg;$("pop").showModal()}
$("popok").onclick=()=>$("pop").close();
const when=iso=>new Date(iso).toLocaleString([],{weekday:"short",day:"numeric",month:"short",hour:"numeric",minute:"2-digit",timeZoneName:"short"});
function explain(e){
  if(e.code==="quota"){const t=e.reset?when(e.reset):"";return{kind:"wait",title:"Daily limit reached",msg:"You have used all "+e.limit+" "+(e.what||"presentations")+" for today."+(t?" You can use it again on "+t+".":" Please try again tomorrow.")}}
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
let tick,t0;
const fmt=n=>n<60?n+"s":Math.floor(n/60)+"m "+(n%60)+"s";
function startP(title){clearInterval(crawler);clearInterval(tick);cur=0;t0=Date.now();$("ptitle").textContent=title;$("stage-label").textContent="";$("elapsed").textContent="0s";
  tick=setInterval(()=>{$("elapsed").textContent=fmt(Math.floor((Date.now()-t0)/1000))},1000);setP(0);$("prog").hidden=false}
function endP(){clearInterval(crawler);clearInterval(tick);setP(100,"Done");$("prog").hidden=true}
async function task(btn,label,limit,job,okTitle,okMsg){
  btn.disabled=true;$("status").textContent="";cancelled=false;ctl=new AbortController();startP(label);if(limit)crawl(limit);
  try{const note=await job();endP();if(okTitle)popup("ok",okTitle,okMsg+(note?" "+note:""))}
  catch(e){clearInterval(crawler);clearInterval(tick);$("prog").hidden=true;
    if(cancelled||e.name==="AbortError")$("status").textContent="Cancelled.";
    else{const m=explain(e);popup(m.kind,m.title,m.msg)}}
  btn.disabled=false}
$("cancel").onclick=()=>{cancelled=true;if(ctl)ctl.abort();clearInterval(crawler);clearInterval(tick);$("prog").hidden=true};
async function post(url,data){
  let r;try{r=await fetch(url,{method:"POST",headers:{"content-type":"application/json"},body:JSON.stringify(data),signal:ctl?ctl.signal:undefined})}
  catch(e){if(e.name==="AbortError")throw e;const x=Error("Could not reach the server. Please check your internet connection and try again.");x.code="net";throw x}
  if(r.status===401){location.href="/login";throw Error("Please log in again.")}
  if(!r.ok){const j=await r.json().catch(()=>null);
    const x=Error((j&&j.error)||(r.status===504?"The server took too long to respond. Please try again.":"Server issue ("+r.status+"). Please try again in a moment."));
    x.code=j&&j.code;x.reset=j&&j.reset_at;x.daily=j&&j.daily;x.limit=j&&j.limit;x.what=j&&j.what;throw x}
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
      justifyContent:o.end?"flex-end":o.mid?"center":"flex-start",fontWeight:o.bold?"700":"400"});
    lines.forEach(l=>{const p=document.createElement("div");p.textContent=l;p.style.fontFamily=fam(l,o.head);p.style.marginBottom=(o.gap||0)+"px";d.append(p)})};
  const mode=deck.visual,own=item.mediaType==="picture"&&validImageUrl(item.customImage),has=mode==="emoji"||own||(mode==="photo"&&!!imgs[i]);
  const badge=(x,y,d,size)=>{if(mode!=="emoji")return;const b=box(x,y,d,d,{borderRadius:"50%",background:acc,color:bg1,boxShadow:shadow,display:"flex",alignItems:"center",justifyContent:"center",fontSize:size+"px",fontFamily:EMO});b.textContent=item.emoji||"\u2728"};
  const soft=(x,y,w,h,a,round=true)=>box(x,y,w,h,{background:acc+Math.round(a*255).toString(16).padStart(2,"0"),borderRadius:round?"50%":"0"});
  const visual=(x,y,w,h)=>{
    if(!has)return;
    const r=own&&item.imageCropMeta&&+item.imageCropMeta.aspect;
    if(r>0){const nw=Math.min(w,h*r),nh=nw/r;x+=(w-nw)/2;y+=(h-nh)/2;w=nw;h=nh}
    const src=own?item.customImage:imgs[i];
    if(src){soft(x+.2,y+.2,w,h,.35,false);
      box(x,y,w,h,{boxShadow:shadow,backgroundImage:`url("${src}")`,backgroundSize:"cover",backgroundPosition:"center"});return}
    const cx=x+w/2,cy=y+h/2,d=Math.min(w,h),ring=(k,a)=>soft(cx-d*k/2,cy-d*k/2,d*k,d*k,a);
    ring(1,.1);ring(.8,.18);
    const v=box(cx-d*.3,cy-d*.3,d*.6,d*.6,{background:card,borderRadius:"50%",boxShadow:shadow,display:"flex",alignItems:"center",justifyContent:"center",fontSize:"96px",fontFamily:EMO});
    v.textContent=item.emoji||"\u2728"};
  soft(10.9,-1.9,4.2,4.2,.12);soft(-1.5,6,3,3,.12);soft(0,0,.14,7.5,1,false);
  for(let k=0;k<18;k++)soft(11.5+(k%6)*.26,.45+Math.floor(k/6)*.26,.07,.07,.55);
  if(cover){
    badge(.8,1.1,1,40);txt(.8,2.3,has?6.4:11.5,2.2,[item.title],item.title.length<=32?50:40,{bold:1,head:1,end:1});
    box(.9,4.7,2.2,.12,{background:acc,borderRadius:"6px"});txt(.8,5.05,has?6.4:11.5,1.6,[item.sub||""],24);visual(7.5,.9,5,5.7);
  }else{
    const b=item.bullets.slice(0,6),size=(b.length>=5?19:23)-(b.join("").length>260?2:0);
    txt(mode==="emoji"?1.8:.7,.45,9.4,1.1,[item.title],item.title.length<=42?36:30,{bold:1,head:1,mid:1});badge(.7,.55,.9,28);
    box(.7,1.9,has?7:11.9,5,{background:card,borderRadius:"29px",boxShadow:shadow});soft(.7,2.5,.09,3.8,1,false);
    txt(1,2.2,has?6.4:11.3,4.4,b.map(x=>"\u2022 "+x),size,{gap:10,mid:1});visual(8.1,1.9,4.5,5);
  }
  return st}
function fit(){document.querySelectorAll(".holder").forEach(h=>{h.firstChild.style.transform=`scale(${h.clientWidth/960})`})}
addEventListener("resize",fit);
function cards(boxId,hid,names,draw,after){const box=$(boxId);
  names.forEach((n,i)=>{const b=document.createElement("button");b.type="button";b.className="cardopt"+(i?"":" on");draw(b,n);
    b.onclick=()=>{box.querySelectorAll(".cardopt").forEach(x=>x.classList.remove("on"));b.classList.add("on");$(hid).value=n;if(after)after()};box.append(b)});
  $(hid).value=names[0]}
const AUD={"Education":["School students","University students","Teachers","Parents","General learners"],
"Business Pitch":["Investors","Potential customers","Business partners","Executive team","Mentors and judges"],
"Project Report":["Manager or supervisor","Team members","Clients","Stakeholders","Board of directors"],
"Marketing Plan":["Marketing team","Management","Clients","Sales team","Investors"],
"Research":["Academic panel","Supervisors","Researchers and peers","Students","General audience"],
"Product Launch":["Customers","Media and press","Sales team","Investors","Internal team"],
"Portfolio":["Hiring managers","Clients","Recruiters","Admissions committee","Peers and community"]};
function setAud(){const sel=$("aud");sel.textContent="";(AUD[$("type").value]||["General audience"]).forEach(x=>sel.add(new Option(x)))}
cards("types","type",TYPELIST,(b,n)=>{const i=document.createElement("span");i.className="ico";i.textContent=ICONS[n]||"\u2728";b.append(i,n)},setAud);setAud();
cards("themes","theme",Object.keys(THEMES),(b,n)=>{const t=THEMES[n],m=document.createElement("span");m.className="mini";
  m.style.cssText=`background:linear-gradient(135deg,#${t[0]},#${t[1]});--a:#${t[3]};--t:#${t[4]}`;b.append(m,n)},()=>render());
document.querySelectorAll("#langseg button").forEach(b=>b.onclick=()=>{document.querySelectorAll("#langseg button").forEach(x=>x.classList.remove("on"));b.classList.add("on");$("lang").value=b.dataset.v});
$("count").oninput=()=>$("cval").textContent=$("count").value;


/* voice typing (Chrome / Edge): Bangla or English, following the Language choice */
const SR=window.SpeechRecognition||window.webkitSpeechRecognition;
let rec=null,listening=false;
function micLang(){const v=$("lang").value;if(v==="Bangla")return["bn-BD","Bangla"];if(v==="English")return["en-US","English"];
  return BN.test($("prompt").value)?["bn-BD","Bangla"]:["en-US","English"]}
$("mic").onclick=()=>{
  if(!SR)return popup("err","Voice typing not available","Your browser does not support voice typing. Please use Google Chrome or Microsoft Edge.");
  if(listening){rec.stop();return}
  const [code,name]=micLang();rec=new SR();rec.lang=code;rec.continuous=true;rec.interimResults=true;
  const base=$("prompt").value.replace(/\s+$/,"");let finalText="",problem="";
  rec.onstart=()=>{listening=true;$("mic").classList.add("live");$("micnote").style.color="#5eead4";$("micnote").textContent="Listening in "+name+"... tap the mic to stop"+($("lang").value==="Auto"?" (choose a language above to change it)":"")};
  rec.onresult=e=>{let interim="";for(let i=e.resultIndex;i<e.results.length;i++){const t=e.results[i][0].transcript;if(e.results[i].isFinal)finalText+=t+" ";else interim+=t}
    $("prompt").value=(base?base+" ":"")+finalText+interim};
  rec.onerror=e=>{const m={"not-allowed":"Microphone access is blocked. Allow the microphone for this site in your browser address bar, then try again.",
    "service-not-allowed":"Microphone access is blocked. Allow the microphone for this site in your browser address bar, then try again.",
    "audio-capture":"No microphone was found. Please connect one and try again.","network":"Voice typing needs a working internet connection.",
    "language-not-supported":"Your browser does not support voice typing in "+name+"."}[e.error];
    problem=e.error==="no-speech"?"I could not hear anything. Please try again.":m||"";if(m)popup("err","Voice typing stopped",m)};
  rec.onend=()=>{listening=false;$("mic").classList.remove("live");$("prompt").value=$("prompt").value.trim();
    $("micnote").style.color="#fda4af";$("micnote").textContent=problem&&!/blocked|microphone|internet|support/.test(problem)?problem:""};
  try{rec.start()}catch(e){}};

/* create */
/** @typedef {'emoji'|'picture'} MediaType @typedef {{preset:string,aspect:number,zoom:number,panX:number,panY:number,w:number,h:number}} CropMeta @typedef {{mediaType:MediaType,customImage:string,imageCropMeta:CropMeta|null}} SlideMedia */
const validImageUrl=s=>typeof s==="string"&&s.startsWith("data:image/")&&s.includes(";base64,");
function cleanSlide(s){s=s||{};return{title:String(s.title||""),emoji:String(s.emoji||"\u2728"),image:String(s.image||""),notes:String(s.notes||""),bullets:(Array.isArray(s.bullets)?s.bullets:[]).slice(0,6).map(String),
   customImage:validImageUrl(s.customImage)?s.customImage:"",mediaType:s.mediaType==="picture"&&validImageUrl(s.customImage)?"picture":"emoji",
   imageCropMeta:validImageUrl(s.customImage)&&s.imageCropMeta&&typeof s.imageCropMeta==="object"?s.imageCropMeta:null}}
function cleanDeck(d){return{title:String(d.title||""),subtitle:String(d.subtitle||""),emoji:String(d.emoji||"\u2728"),image:String(d.image||""),notes:String(d.notes||""),lang:d.lang||"",pics:d.pics!==false,visual:["photo","emoji","text"].includes(d.visual)?d.visual:d.pics===false?"emoji":"photo",
  customImage:validImageUrl(d.customImage)?d.customImage:"",mediaType:d.mediaType==="picture"&&validImageUrl(d.customImage)?"picture":"emoji",
  imageCropMeta:validImageUrl(d.customImage)&&d.imageCropMeta&&typeof d.imageCropMeta==="object"?d.imageCropMeta:null,
  slides:d.slides.slice(0,12).map(cleanSlide)}}
async function fetchImgs(d,from,span){const own=s=>s.mediaType==="picture"&&validImageUrl(s.customImage);
  const jobs=[own(d)?["",""]:[d.image,""],...d.slides.map(s=>own(s)?["",""]:[s.image,d.image])];
  imgs=new Array(jobs.length).fill(null);if(!d.pics)return;
  setP(from,"Finding pictures 0/"+jobs.length);let done=0,next=0;
  await Promise.all([0,1,2,3].map(async()=>{while(next<jobs.length&&!cancelled){const k=next++;imgs[k]=await loadImg(...jobs[k]);done++;setP(from+done/jobs.length*span,"Finding pictures "+done+"/"+jobs.length)}}))}
async function loadImg(q,t){try{const r=await fetch("/api/photo?q="+encodeURIComponent(q)+"&t="+encodeURIComponent(t),{signal:ctl.signal});
  return r.ok?URL.createObjectURL(await r.blob()):null}catch(e){return null}}
document.querySelectorAll(".chips button").forEach(b=>b.onclick=()=>$("prompt").value=b.textContent);
$("make").onclick=()=>{
  if(listening&&rec)rec.stop();
  const data={};["type","lang","count","prompt","tone","aud","detail"].forEach(k=>data[k]=$(k).value);
  if(!data.prompt.trim())return $("status").textContent="Please write a prompt first.";
  task($("make"),"Creating your presentation",34,async()=>{
    setP(0,"Writing the content");
    let d;
    for(let a=1;;a++){try{d=await(await post("/api/generate",data)).json();break}
      catch(e){if(e.code==="busy"&&a<3&&!cancelled){setP(cur,"Server is busy, trying again ("+(a+1)+"/3)...");await new Promise(r=>setTimeout(r,4000));aborted();continue}throw e}}
    if(!d||!Array.isArray(d.slides)||!d.slides.length){const x=Error("The AI reply could not be understood. Please try again.");throw x}
    deck=cleanDeck(d);deck.lang=$("lang").value;deck.visual=document.querySelector("input[name=visual]:checked").value;deck.pics=deck.visual==="photo";usePics=deck.pics;curId=null;
    await fetchImgs(deck,38,58);
    aborted();setP(98,"Designing slides...");render();await saveNow();loadQuota();
    return usePics&&imgs.every(x=>!x)?"Photos could not be loaded, so these slides are text only. Check PEXELS_API_KEY in Vercel.":""},
    "Success!","Your presentation is ready. Check the slides below.")};

/* export */
function save(blob,name){const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=name;a.click()}
$("more").onclick=()=>$("menu").showModal();
$("close").onclick=()=>$("menu").close();
$("menu").addEventListener("click",e=>{if(e.target===$("menu")||e.target.closest("button.tile"))$("menu").close()});
$("print").onclick=()=>setTimeout(()=>window.print(),100);
$("save").onclick=()=>task($("more"),"Preparing your PowerPoint",92,async()=>save(await(await post("/api/download",{deck,theme:$("theme").value,noimg:!usePics})).blob(),"presentation.pptx"),"Downloaded","Your PowerPoint file has been saved.");
$("xlsx").onclick=()=>task($("more"),"Preparing your Excel file",92,async()=>save(await(await post("/api/excel",{deck})).blob(),"presentation.xlsx"),"Downloaded","Your Excel file has been saved.");
$("pdf").onclick=()=>task($("more"),"Preparing your PDF",0,async()=>{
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

/* quota line */
async function loadQuota(){try{const r=await fetch("/api/me");if(!r.ok)return;const j=await r.json();
  $("quota").textContent=j.limit==null?"Unlimited presentations (master account)":"Today: "+j.used+" of "+j.limit+" presentations used"}catch(e){}}
loadQuota();

/* autosave to My presentations */
async function saveNow(){if(!deck)return;try{const r=await fetch("/api/history",{method:"POST",headers:{"content-type":"application/json"},body:JSON.stringify({id:curId,deck,theme:$("theme").value})});
  if(r.ok){const j=await r.json();curId=j.id;$("status").textContent="Saved to My presentations."}}catch(e){}}
function scheduleSave(){clearTimeout(saveT);saveT=setTimeout(saveNow,1200)}

/* preview with edit tools */
const getItem=i=>i===0?deck:deck.slides[i-1];
function render(){
  const box=$("preview");box.textContent="";if(!deck)return;
  const t=THEMES[$("theme").value],n=deck.slides.length;
  [{title:deck.title,sub:deck.subtitle,emoji:deck.emoji,notes:deck.notes,mediaType:deck.mediaType,customImage:deck.customImage,imageCropMeta:deck.imageCropMeta},...deck.slides].forEach((item,i)=>{
    const w=document.createElement("div");w.className="slidewrap";
    const h=document.createElement("div");h.className="holder";h.append(slideEl(item,i,t));
    const tb=document.createElement("div");tb.className="tb";
    const add=(label,fn,cls,dis)=>{const b=document.createElement("button");b.type="button";b.textContent=label;if(cls)b.className=cls;b.disabled=!!dis;b.onclick=()=>fn(b);tb.append(b)};
    add("\u270E Edit",()=>openEd(i));
    if(i>0){add("\u2191 Up",()=>moveSlide(i,-1),"",i===1);add("\u2193 Down",()=>moveSlide(i,1),"",i===n);add("\u2715 Delete",()=>delSlide(i),"",n<=1);add("\u21BB Rewrite",b=>rewrite(i,b),"rw")}
    w.append(h,tb);box.append(w)});
  fit();$("more").hidden=false;$("present").hidden=false}
$("theme").addEventListener("change",render);
function moveSlide(i,d){const j=i+d;if(j<1||j>deck.slides.length)return;
  [deck.slides[i-1],deck.slides[j-1]]=[deck.slides[j-1],deck.slides[i-1]];[imgs[i],imgs[j]]=[imgs[j],imgs[i]];render();scheduleSave()}
function delSlide(i){if(deck.slides.length<=1)return;if(!confirm("Delete this slide?"))return;deck.slides.splice(i-1,1);imgs.splice(i,1);render();scheduleSave()}
function rewrite(i,btn){const ins=prompt("How should this slide change? (optional, for example: make it shorter, or add an example)","");if(ins===null)return;
  task(btn,"Rewriting your slide",90,async()=>{
    const ns=await(await post("/api/regen",{topic:deck.title,slide:deck.slides[i-1],instruction:ins})).json();
    const old=deck.slides[i-1];deck.slides[i-1]=cleanSlide(ns);
    if(usePics&&(deck.slides[i-1].image!==old.image||!imgs[i]))imgs[i]=await loadImg(deck.slides[i-1].image,deck.image);
    aborted();render();scheduleSave();loadQuota()})}

/* slide editor: Emoji / custom Picture with interactive crop */
let edI=0,edDraft=null;
const MAX_PIC=10*1024*1024,MAX_DATA=650000,RATIOS=["slot","16:9","4:3","1:1","free"];
const slotAspect=i=>i===0?5/5.7:4.5/5;
function edErr(msg){$("ed-picerr").textContent=msg||""}
function edMediaUI(){
  const m=edDraft.mediaType,has=validImageUrl(edDraft.customImage);
  document.querySelectorAll("#ed-mediaseg button").forEach(b=>b.classList.toggle("on",b.dataset.v===m));
  $("ed-el").hidden=m!=="emoji";$("ed-pl").hidden=m!=="picture";
  if(has){$("edthumb").src=edDraft.customImage;$("edthumb").hidden=false;$("edph").hidden=true}
  else{$("edthumb").removeAttribute("src");$("edthumb").hidden=true;$("edph").hidden=false;
    $("edph").textContent=edDraft.customImage?"Saved picture could not be read. Choose a new one.":"Drop a picture here or choose a file"}
  $("ed-crop").disabled=!has;$("ed-remove").disabled=!has;
}
function openEd(i){edI=i;const it=getItem(i),cover=i===0;
  edDraft={mediaType:it.mediaType==="picture"&&validImageUrl(it.customImage)?"picture":"emoji",
    customImage:validImageUrl(it.customImage)?it.customImage:"",imageCropMeta:it.imageCropMeta||null};
  $("edtitle").textContent=cover?"Edit title slide":"Edit slide "+i;
  $("ed-t").value=it.title;$("ed-e").value=it.emoji;$("ed-i").value=it.image||"";$("ed-n").value=it.notes||"";
  $("ed-sl").hidden=!cover;$("ed-bl").hidden=cover;$("ed-s").value=cover?it.subtitle:"";$("ed-b").value=cover?"":it.bullets.join("\n");
  edErr("");edMediaUI();$("ed").showModal()}
$("ed-cancel").onclick=()=>$("ed").close();
$("ed-save").onclick=async()=>{const it=getItem(edI),cover=edI===0,oldImg=it.image;
  it.title=$("ed-t").value.trim()||it.title;it.emoji=$("ed-e").value.trim().slice(0,8)||it.emoji;it.image=$("ed-i").value.trim().slice(0,80);it.notes=$("ed-n").value.trim().slice(0,800);
  it.mediaType=edDraft.mediaType;it.customImage=edDraft.customImage;it.imageCropMeta=edDraft.imageCropMeta;
  if(cover)it.subtitle=$("ed-s").value.trim();else{const b=$("ed-b").value.split("\n").map(x=>x.trim()).filter(Boolean).slice(0,6);if(b.length)it.bullets=b}
  $("ed").close();render();scheduleSave();
  if(usePics&&!it.customImage&&it.image&&it.image!==oldImg){ctl=new AbortController();cancelled=false;imgs[edI]=await loadImg(it.image,cover?"":deck.image);render()}};
document.querySelectorAll("#ed-mediaseg button").forEach(b=>b.onclick=()=>{edDraft.mediaType=b.dataset.v;edErr("");edMediaUI()});
$("ed-choose").onclick=()=>$("ed-file").click();
$("ed-file").onchange=()=>{const f=$("ed-file").files[0];if(f)acceptFile(f);$("ed-file").value=""};
function acceptFile(f){
  edErr("");
  if(!f.type||!f.type.startsWith("image/"))return edErr("Please choose an image file (JPG, PNG, WebP or GIF).");
  if(f.size>MAX_PIC)return edErr("That image is too large (max 10 MB). Please choose a smaller file.");
  const url=URL.createObjectURL(f),img=new Image();
  img.onload=()=>{URL.revokeObjectURL(url);openCrop(img,{preset:"slot",zoom:1,panX:0,panY:0})};
  img.onerror=()=>{URL.revokeObjectURL(url);edErr("That file could not be read as an image. Please try another file.")};
  img.src=url;
}
function reopenCrop(){
  if(!validImageUrl(edDraft.customImage))return;
  const img=new Image();
  img.onload=()=>openCrop(img,edDraft.imageCropMeta||{preset:"slot",zoom:1,panX:0,panY:0});
  img.onerror=()=>edErr("Could not open the saved picture for cropping.");
  img.src=edDraft.customImage;
}
$("ed-crop").onclick=reopenCrop;
$("ed-remove").onclick=()=>{edDraft.customImage="";edDraft.imageCropMeta=null;edErr("");edMediaUI()};
const dz=$("ed-drop");
["dragenter","dragover"].forEach(ev=>dz.addEventListener(ev,e=>{e.preventDefault();if(edDraft.mediaType==="picture")dz.classList.add("over")}));
["dragleave","drop"].forEach(ev=>dz.addEventListener(ev,e=>{e.preventDefault();dz.classList.remove("over")}));
dz.addEventListener("drop",e=>{if(edDraft.mediaType!=="picture")return;const f=e.dataTransfer&&e.dataTransfer.files[0];if(f)acceptFile(f)});

/* crop modal: drag to pan, wheel or slider to zoom, aspect presets */
const cropView=$("cropview"),cropCv=$("cropcanvas"),cropCtx=cropCv.getContext("2d");
let crop=null,cropDraw=null,drag=null;
function cropAspect(){const r=crop.ratio;
  if(r==="slot")return slotAspect(edI);
  if(r==="free")return crop.img.naturalWidth/crop.img.naturalHeight;
  const [a,b]=r.split(":").map(Number);return a/b}
function cropBox(){const a=cropAspect(),mw=420,mh=340;let w=Math.min(mw,mh*a),h=w/a;
  if(h>mh){h=mh;w=h*a}return{w:Math.max(80,Math.round(w)),h:Math.max(80,Math.round(h))}}
function drawCrop(){const {w,h}=cropBox();
  if(cropCv.width!==w||cropCv.height!==h){cropCv.width=w;cropCv.height=h}
  cropView.style.width=w+"px";cropView.style.height=h+"px";
  const s=Math.max(w/crop.img.naturalWidth,h/crop.img.naturalHeight)*crop.zoom;
  const dw=crop.img.naturalWidth*s,dh=crop.img.naturalHeight*s;
  crop.panX=Math.max(-Math.max(0,(dw-w)/2),Math.min(Math.max(0,(dw-w)/2),crop.panX));
  crop.panY=Math.max(-Math.max(0,(dh-h)/2),Math.min(Math.max(0,(dh-h)/2),crop.panY));
  const dx=(w-dw)/2+crop.panX,dy=(h-dh)/2+crop.panY;
  cropCtx.fillStyle="#080d20";cropCtx.fillRect(0,0,w,h);cropCtx.drawImage(crop.img,dx,dy,dw,dh);
  cropDraw={w,h,dx,dy,dw,dh};
}
function openCrop(img,meta){crop={img,ratio:RATIOS.includes(meta&&meta.preset)?meta.preset:"slot",
    zoom:Math.max(1,Math.min(4,parseFloat(meta&&meta.zoom)||1)),panX:parseFloat(meta&&meta.panX)||0,panY:parseFloat(meta&&meta.panY)||0};
  $("crop-ratio").value=crop.ratio;$("crop-zoom").value=crop.zoom;drawCrop();$("crop").showModal();
}
function closeCrop(){drag=null;crop=null;$("crop").close()}
$("crop-ratio").onchange=()=>{crop.ratio=$("crop-ratio").value;drawCrop()};
$("crop-zoom").oninput=()=>{crop.zoom=parseFloat($("crop-zoom").value)||1;drawCrop()};
cropView.addEventListener("wheel",e=>{e.preventDefault();crop.zoom=Math.max(1,Math.min(4,crop.zoom*(e.deltaY<0?1.08:1/1.08)));
  $("crop-zoom").value=crop.zoom;drawCrop()},{passive:false});
cropView.addEventListener("pointerdown",e=>{drag={x:e.clientX,y:e.clientY,px:crop.panX,py:crop.panY};
  cropView.classList.add("grabbing");cropView.setPointerCapture(e.pointerId)});
cropView.addEventListener("pointermove",e=>{if(!drag)return;crop.panX=drag.px+e.clientX-drag.x;crop.panY=drag.py+e.clientY-drag.y;drawCrop()});
["pointerup","pointercancel"].forEach(ev=>cropView.addEventListener(ev,()=>{drag=null;cropView.classList.remove("grabbing")}));
$("crop-cancel").onclick=closeCrop;$("crop-x").onclick=closeCrop;
$("crop").addEventListener("close",()=>{drag=null;crop=null});
$("crop-ok").onclick=()=>{const {w,h,dx,dy,dw,dh}=cropDraw,iw=crop.img.naturalWidth,ih=crop.img.naturalHeight;
  const scale=iw/dw,sx=Math.max(0,-dx*scale),sy=Math.max(0,-dy*scale);
  const sw=Math.min(iw-sx,w*scale),sh=Math.min(ih-sy,h*scale);
  const ratio=w/h,maxSide=720;let cw=Math.round(maxSide*Math.min(1,ratio)),ch=Math.round(cw/ratio);
  if(ch>maxSide){ch=maxSide;cw=Math.round(ch*ratio)}
  let q=0.82,data="";
  for(let k=0;k<4;k++){
    const c=document.createElement("canvas");c.width=Math.max(64,Math.round(cw));c.height=Math.max(64,Math.round(ch));
    const x=c.getContext("2d");x.fillStyle="#fff";x.fillRect(0,0,c.width,c.height);
    x.drawImage(crop.img,sx,sy,sw,sh,0,0,c.width,c.height);
    data=c.toDataURL("image/jpeg",q);
    if(data.length<=MAX_DATA)break;
    q=Math.max(0.45,q-0.12);cw*=0.8;ch*=0.8;
  }
  edDraft.customImage=data;edDraft.mediaType="picture";
  edDraft.imageCropMeta={preset:crop.ratio,aspect:+(w/h).toFixed(4),zoom:+crop.zoom.toFixed(3),
    panX:Math.round(crop.panX),panY:Math.round(crop.panY),w:Math.max(64,Math.round(cw)),h:Math.max(64,Math.round(ch))};
  edErr("");edMediaUI();closeCrop();
};

/* my presentations */
const fmtDate=sec=>new Date(sec*1000).toLocaleString([],{day:"numeric",month:"short",hour:"numeric",minute:"2-digit"});
async function histCall(url,data){try{const r=await fetch(url,data?{method:"POST",headers:{"content-type":"application/json"},body:JSON.stringify(data)}:{});
  if(r.status===401){location.href="/login";return{}}return await r.json()}catch(e){return{error:"Could not reach the server."}}}
function histShow(j){const box=$("hlist");box.textContent="";const items=j.items||[];
  if(j.error){box.textContent=j.error;return}
  if(!items.length){box.textContent="No saved presentations yet. New ones are saved automatically.";return}
  items.forEach(it=>{const row=document.createElement("div");row.className="hrow";
    const t=document.createElement("div");t.className="ht";const b=document.createElement("b");b.textContent=it.title||"Untitled";
    const sm=document.createElement("small");sm.textContent=fmtDate(it.updated)+" \u00B7 "+it.slides+" slides";t.append(b,sm);
    const o=document.createElement("button");o.textContent="Open";o.onclick=()=>openHist(it.id);
    const x=document.createElement("button");x.textContent="Delete";x.className="danger";
    x.onclick=async()=>{if(!confirm("Delete this presentation?"))return;if(it.id===curId)curId=null;histShow(await histCall("/api/history/delete",{id:it.id}))};
    row.append(t,o,x);box.append(row)})}
$("histbtn").onclick=async()=>{$("hist").showModal();$("hlist").textContent="Loading...";histShow(await histCall("/api/history"))};
$("histx").onclick=()=>$("hist").close();
function pickTheme(n){const names=Object.keys(THEMES),i=names.indexOf(n);if(i<0)return;$("themes").querySelectorAll(".cardopt").forEach((x,k)=>x.classList.toggle("on",k===i));$("theme").value=n}
function openHist(id){$("hist").close();
  task($("make"),"Opening your presentation",0,async()=>{
    const r=await fetch("/api/history/"+id);if(!r.ok)throw Error("That presentation could not be opened.");const j=await r.json();
    deck=cleanDeck(j.deck);usePics=deck.visual==="photo";deck.pics=usePics;curId=j.id;pickTheme(j.theme);
    await fetchImgs(deck,5,90);aborted();render();setP(100);$("preview").scrollIntoView({behavior:"smooth"})})}

/* presenter mode */
let pmI=0,pmNotes=false;
function pmShow(){const t=THEMES[$("theme").value],items=[{title:deck.title,sub:deck.subtitle,emoji:deck.emoji,notes:deck.notes,mediaType:deck.mediaType,customImage:deck.customImage,imageCropMeta:deck.imageCropMeta},...deck.slides];
  pmI=Math.max(0,Math.min(items.length-1,pmI));
  const st=$("pmstage");st.textContent="";st.append(slideEl(items[pmI],pmI,t));
  const sc=Math.min(innerWidth/960,(innerHeight-70)/540);st.style.transform=`translate(-50%,-50%) scale(${sc})`;
  $("pmcount").textContent=(pmI+1)+" / "+items.length;
  const note=(pmI===0?deck.notes:deck.slides[pmI-1].notes)||"";$("pmnotes").textContent=note||"No speaker notes for this slide.";$("pmnotes").hidden=!pmNotes}
function pmOpen(){if(!deck)return;pmI=0;$("pm").hidden=false;pmShow();if($("pm").requestFullscreen)$("pm").requestFullscreen().catch(()=>{})}
function pmClose(){$("pm").hidden=true;if(document.fullscreenElement)document.exitFullscreen().catch(()=>{})}
$("present").onclick=pmOpen;$("pmx").onclick=pmClose;$("pmprev").onclick=()=>{pmI--;pmShow()};$("pmnext").onclick=()=>{pmI++;pmShow()};
$("pmn").onclick=()=>{pmNotes=!pmNotes;pmShow()};$("pmstage").onclick=()=>{pmI++;pmShow()};
addEventListener("keydown",e=>{if($("pm").hidden)return;
  if(["ArrowRight"," ","PageDown","Enter"].includes(e.key)){pmI++;pmShow();e.preventDefault()}
  else if(["ArrowLeft","PageUp","Backspace"].includes(e.key)){pmI--;pmShow();e.preventDefault()}
  else if(e.key==="Escape")pmClose();else if(e.key==="n"||e.key==="N"){pmNotes=!pmNotes;pmShow()}});
document.addEventListener("fullscreenchange",()=>{if(!document.fullscreenElement&&!$("pm").hidden)pmClose()});
addEventListener("resize",()=>{if(!$("pm").hidden)pmShow()});
let tx=0;$("pm").addEventListener("touchstart",e=>{tx=e.touches[0].clientX},{passive:true});
$("pm").addEventListener("touchend",e=>{const dx=e.changedTouches[0].clientX-tx;if(Math.abs(dx)>50){pmI+=dx<0?1:-1;pmShow()}},{passive:true});

/* accounts (admin only: the markup is not even sent to other users) */
if(ADMIN){
async function accCall(url,data){const r=await fetch(url,data?{method:"POST",headers:{"content-type":"application/json"},body:JSON.stringify(data)}:{});
  if(r.status===401||r.status===403){location.href="/login";return null}return r.json().catch(()=>({error:"Server issue. Please try again."}))}
function accShow(j){
  const list=$("accs");list.textContent="";
  (j.users||[]).forEach(u=>{const row=document.createElement("div"),info=document.createElement("span"),bt=document.createElement("span");
    info.textContent=u.name+(u.disabled?" (disabled)":"")+" \u00B7 today "+u.used+"/"+u.limit;if(u.disabled)info.style.opacity=".6";
    const mk=(label,fn,cls)=>{const b=document.createElement("button");b.textContent=label;if(cls)b.className=cls;b.onclick=fn;bt.append(b)};
    mk("Limit",async()=>{const v=prompt("Presentations per day for "+u.name+" (0-200):",u.limit);if(v===null)return;accShow(await accCall("/api/accounts/update",{username:u.name,limit:v}))});
    mk("Password",async()=>{const v=prompt("New password for "+u.name+" (at least 6 characters):");if(!v)return;accShow(await accCall("/api/accounts/update",{username:u.name,password:v}))});
    mk(u.disabled?"Enable":"Disable",async()=>accShow(await accCall("/api/accounts/update",{username:u.name,disabled:!u.disabled})));
    mk("Remove",async()=>{if(!confirm("Remove "+u.name+" and their saved presentations?"))return;accShow(await accCall("/api/accounts/delete",{username:u.name}))},"danger");
    row.append(info,bt);list.append(row)});
  if(!(j.users||[]).length)list.textContent="No extra accounts yet.";
  $("accmsg").textContent=j.error||j.message||(j.persistent===false?"Note: accounts and saved presentations are stored temporarily. Connect Redis storage in Vercel to keep them permanently.":"Default limit: "+(j.default_limit||"")+" presentations per account per day.");
  $("accmsg").className=j.error?"err":""}
$("addacc").onclick=async()=>{$("acc").showModal();accShow(await accCall("/api/accounts")||{})};
$("accclose").onclick=()=>$("acc").close();
$("mkacc").onclick=async()=>{const j=await accCall("/api/accounts",{username:$("nu").value,password:$("np").value});
  if(!j)return;accShow(j);if(!j.error){$("nu").value="";$("np").value=""}};
}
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
        if rec.get("disabled"):
            return login_page("This account is disabled. Please contact the admin."), 403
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
    html = PAGE
    if not admin_only():  # only the master account ever receives the account-management markup
        html = re.sub(r"<!--ADMIN-->.*?<!--/ADMIN-->", "", html, flags=re.S)
    return (html.replace("__THEMEJSON__", json.dumps(THEMES))
                .replace("__TYPELIST__", json.dumps(list(TYPES)))
                .replace("__ADMIN__", "true" if admin_only() else "false")
                .replace("__ME__", json.dumps(session.get("user", ""))))

if __name__ == "__main__":
    app.run(debug=False)
