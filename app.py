"""AI Slide Maker (Flask). Env: GEMINI_API_KEY, APP_PASSWORD, PEXELS_API_KEY (photos).
Local: pip install -r requirements.txt && python app.py"""
import hashlib, hmac, io, json, os, re
from concurrent.futures import ThreadPoolExecutor

import requests
from flask import Flask, request, jsonify, send_file, session, redirect
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn, nsdecls
from pptx.util import Inches as In, Pt

app = Flask(__name__)
# Master login. Override with MASTER_USER / MASTER_PASS environment variables.
USER = os.getenv("MASTER_USER", "slide2026")
PASS = os.getenv("MASTER_PASS", "slide2026")
app.secret_key = hashlib.sha256(f"{os.getenv('GEMINI_API_KEY', '')}|{PASS}|slides".encode()).digest()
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

def style(paragraph, text, size, color, bold, heading):
    run = paragraph.add_run()
    run.text = text
    bangla = bool(re.search("[\u0980-\u09ff]", text))
    face = "Kalpurush" if bangla else ("Georgia" if heading else "Segoe UI")
    f = run.font
    f.size, f.bold, f.name = Pt(size), bold, face
    f.color.rgb = rgb(color)
    rpr = run._r.get_or_add_rPr()
    rpr.set("lang", "bn-BD" if bangla else "en-US")
    at = list(rpr).index(rpr.find(qn("a:latin"))) + 1
    for i, tag in enumerate(("ea", "cs")):
        rpr.insert(at + i, parse_xml(f'<a:{tag} {nsdecls("a")} typeface="{face}"/>'))

def write(shape, lines, size, color, bold=False, heading=False):
    tf = shape.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(12)
        style(p, line, size, color, bold, heading)

def text(slide, x, y, w, h, lines, size, color, **kw):
    write(slide.shapes.add_textbox(In(x), In(y), In(w), In(h)), lines, size, color, **kw)

def photo(query):
    key = os.getenv("PEXELS_API_KEY")
    if not key or not query:
        return None
    try:
        r = requests.get("https://api.pexels.com/v1/search", headers={"Authorization": key},
                         params={"query": query, "per_page": 1, "orientation": "landscape"}, timeout=10)
        url = r.json()["photos"][0]["src"]["large"]
        img = requests.get(url, timeout=15)
        img.raise_for_status()
        return img.content
    except Exception:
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
    with ThreadPoolExecutor(6) as pool:
        photos = list(pool.map(photo, [deck.get("image")] + [s.get("image") for s in slides]))
    prs = Presentation()
    prs.slide_width, prs.slide_height = In(13.333), In(7.5)

    def new(title, x, y, w, h, size):
        s = prs.slides.add_slide(prs.slide_layouts[5])  # title only
        fill = s.background.fill
        fill.gradient()
        fill.gradient_angle = 45
        fill.gradient_stops[0].color.rgb = rgb(bg1)
        fill.gradient_stops[1].color.rgb = rgb(bg2)
        t = s.shapes.title
        t.left, t.top, t.width, t.height = In(x), In(y), In(w), In(h)
        write(t, [title], size, ink, bold=True, heading=True)
        return s

    img = photos[0]
    s = new(deck["title"], 0.8, 1.7, 6 if img else 11.5, 2.6, 40)
    box(s, 0.9, 4.45, 2.2, 0.12, accent)
    text(s, 0.8, 4.8, 6 if img else 11.5, 1.5, [deck.get("subtitle", "")], 20, ink)
    if img:
        picture(s, img, 7.3, 0.8, 5.3, 5.9)

    for n, (item, img) in enumerate(zip(slides, photos[1:])):
        bullets = item.get("bullets", [])[:4]
        left = bool(img) and n % 2 == 1
        if img:  # photo + 3D panel, sides alternate
            tx = 6.1 if left else 0.7
            s = new(item["title"], tx, 0.4, 6.5, 1.4, 30)
            box(s, tx, 2.0, 6.5, 4.8, card)
            text(s, tx + 0.35, 2.3, 5.8, 4.2, ["• " + b for b in bullets], 20, ink)
            picture(s, img, 0.7 if left else 7.6, 1.2, 5, 5.2)
        else:  # numbered 3D cards
            s = new(item["title"], 0.7, 0.4, 11.9, 1.4, 32)
            w = 11.9 / max(len(bullets), 1)
            for i, b in enumerate(bullets):
                x = 0.7 + i * w
                box(s, x + 0.1, 2.5, w - 0.3, 4, card)
                c = box(s, x + 0.4, 2.1, 0.9, 0.9, accent, MSO_SHAPE.OVAL)
                write(c, [str(i + 1)], 18, bg1, bold=True)
                text(s, x + 0.2, 3.4, w - 0.5, 3, [b], 19, ink)
    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out

def allowed():
    return session.get("ok") is True

@app.post("/api/generate")
def generate():
    if not allowed():
        return jsonify(error="Please log in again."), 401
    d = request.get_json()
    key = os.getenv("GEMINI_API_KEY")
    if not key:
        return jsonify(error="GEMINI_API_KEY is not set."), 500
    n = min(12, max(3, int(d.get("count") or 6)))
    system = ('Write a natural, specific presentation, like an experienced human teacher or consultant. '
              'Vary slide titles; avoid cliches. Do not invent statistics. Reply with JSON only: '
              '{"title":str,"subtitle":str,"image":str,"slides":[{"title":str,"bullets":[str],"image":str}]}. '
              '3-4 bullets per slide, each under 12 words. "image" is a 2-4 word ENGLISH photo search query.')
    try:
        ask = f"Type: {d.get('type')}\nSuggested flow: {TYPES.get(d.get('type'), '')}\nLanguage: {language(d)} (write title, subtitle and bullets only in this language)\nContent slides: {n}\nRequest: {str(d.get('prompt'))[:2000]}"
        r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/{os.getenv('GEMINI_MODEL', 'gemini-3.8-flash')}:generateContent",
            timeout=120, headers={"x-goog-api-key": key},
            json={"systemInstruction": {"parts": [{"text": system}]},
                  "contents": [{"role": "user", "parts": [{"text": ask}]}],
                  "generationConfig": {"responseMimeType": "application/json"}})
        body = r.json()
        if r.status_code == 429:
            return jsonify(error="Free limit reached. Please try again later."), 429
        if not r.ok:
            return jsonify(error=body.get("error", {}).get("message", "API error")), 502
        t = "".join(p.get("text", "") for p in body["candidates"][0]["content"]["parts"] if not p.get("thought"))
        return jsonify(json.loads(t[t.find("{"):t.rfind("}") + 1]))
    except Exception as e:
        return jsonify(error=f"Could not create slides: {e}"), 502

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

PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>AI Slide Maker</title>
<link href="https://fonts.googleapis.com/css2?family=Hind+Siliguri:wght@400;700&family=Poppins:wght@400;700&display=swap" rel="stylesheet">
<style>
*{box-sizing:border-box}body{margin:0;min-height:100vh;color:#f4f7ff;background:radial-gradient(circle at 20% 0,#3b2a8c,#0b1026 60%);font:16px/1.6 Poppins,Kalpurush,'Hind Siliguri',sans-serif}
main{max-width:860px;margin:auto;padding:30px 16px}h1{font-size:2.4rem;text-shadow:0 2px 0 #5b4bc4,0 4px 0 #3b2a8c,0 12px 20px #0009}
.panel{background:#ffffff14;border:1px solid #ffffff30;border-radius:20px;padding:20px;box-shadow:0 24px 50px #0008,inset 0 1px 0 #fff4}
.row{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px}
input,select,textarea{width:100%;font:inherit;padding:10px;margin-bottom:12px;border-radius:10px;border:1px solid #ffffff30;background:#10173a;color:#fff}
button{font:700 16px Poppins,sans-serif;padding:12px 22px;margin-right:10px;border:0;border-radius:12px;background:#5eead4;color:#062925;box-shadow:0 6px 0 #148f7d,0 12px 20px #0008;cursor:pointer}
button:active{transform:translateY(4px);box-shadow:0 2px 0 #148f7d}button:disabled{opacity:.5}
.slide{margin:28px 0;padding:24px;border-radius:18px;background:linear-gradient(135deg,#1b2450,#2b1b5e);box-shadow:0 30px 45px #000a;transform:perspective(900px) rotateX(5deg);transition:.3s}
.slide:hover{transform:perspective(900px) rotateX(0) translateY(-6px)}.slide h3{margin:0;color:#5eead4}
header{display:flex;justify-content:space-between;align-items:center;gap:12px}header a{color:#5eead4}.sub{margin-top:-18px;opacity:.8}
.row{grid-template-columns:repeat(4,1fr)}.names{font-size:13px;opacity:.75}
.chips button{font-size:13px;font-weight:400;padding:6px 12px;margin:0 8px 14px 0;background:#ffffff1c;color:#fff;box-shadow:none}
@media(max-width:600px){.row{grid-template-columns:1fr 1fr}.names{display:none}}
.login{max-width:400px;padding-top:12vh}.login button{width:100%}.err{color:#fda4af}
#more{font-size:24px;line-height:1}dialog{width:min(340px,92vw);border:1px solid #ffffff30;border-radius:18px;background:#1b2450;color:#fff;box-shadow:0 30px 60px #000c}
dialog::backdrop{background:#000a}dialog button{display:block;width:100%;margin:0 0 14px}dialog .plain{background:#ffffff22;color:#fff;box-shadow:none}
@media print{body{background:#fff;color:#000}header,.sub,.panel,dialog{display:none}.slide{background:#fff;color:#000;box-shadow:none;transform:none;border:1px solid #999;break-inside:avoid;break-after:page;min-height:160mm;margin:0}.slide h3{color:#1e3a8a}}
</style></head><body><main>
<header><h1>AI Slide Maker</h1><a href="/logout">Log out</a></header>
<p class="sub">Professional presentations in English or Bangla, ready for PowerPoint.</p><div class="panel">
<div class="row names"><span>Presentation type</span><span>Theme</span><span>Language</span><span>Slides</span></div>
<div class="row"><select id="type">__TYPES__</select>
<select id="theme">__THEMES__</select><select id="lang"><option value="Auto">Language: Auto</option><option>English</option><option>Bangla</option></select><input id="count" type="number" min="3" max="12" value="7" aria-label="Number of slides"></div>
<textarea id="prompt" rows="4" placeholder="What is your presentation about?"></textarea>
<div class="chips"><button type="button">Climate change for Class 10</button><button type="button">Startup pitch for a food delivery app</button><button type="button">Video editing portfolio</button></div>
<button id="make">Create slides</button><button id="more" type="button" aria-label="Export options" hidden>&#8943;</button><p id="status"></p></div>
<div id="preview"></div>
<dialog id="menu"><h3>Export presentation</h3><button id="save">PowerPoint (.pptx)</button><button id="pdf">PDF (.pdf)</button>
<button id="xlsx">Excel (.xlsx)</button><button id="print">Print</button><button id="close" class="plain">Close</button></dialog></main><script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
<script>
const $=i=>document.getElementById(i);let deck;
async function post(url,data){const r=await fetch(url,{method:"POST",headers:{"content-type":"application/json"},body:JSON.stringify(data)});
if(r.status===401){location.href="/login";throw Error("Please log in again.")}
if(!r.ok){const e=await r.json().catch(()=>({}));throw Error(e.error||"Server error "+r.status)}return r}
async function run(btn,msg,job){btn.disabled=true;$("status").textContent=msg;try{await job();$("status").textContent="Done."}catch(e){$("status").textContent=e.message}btn.disabled=false}
document.querySelectorAll(".chips button").forEach(b=>b.onclick=()=>$("prompt").value=b.textContent);
$("make").onclick=()=>run($("make"),"Creating slides...",async()=>{
const data={};["type","lang","count","prompt"].forEach(k=>data[k]=$(k).value);
deck=await(await post("/api/generate",data)).json();$("preview").textContent="";
for(const s of [{title:deck.title,bullets:[deck.subtitle]},...deck.slides]){const d=document.createElement("section");d.className="slide";
const h=document.createElement("h3");h.textContent=s.title;d.append(h);for(const b of s.bullets){const p=document.createElement("p");p.textContent=b;d.append(p)}$("preview").append(d)}
$("more").hidden=false});
$("save").onclick=()=>run($("save"),"Preparing PowerPoint...",async()=>{
const r=await post("/api/download",{deck,theme:$("theme").value});
const a=document.createElement("a");a.href=URL.createObjectURL(await r.blob());a.download="presentation.pptx";a.click()});

function save(blob,name){const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=name;a.click()}
$("more").onclick=()=>$("menu").showModal();
$("close").onclick=()=>$("menu").close();
$("menu").addEventListener("click",e=>{if(e.target.tagName==="BUTTON")$("menu").close()});
$("print").onclick=()=>setTimeout(()=>window.print(),100);
$("xlsx").onclick=()=>run($("more"),"Preparing Excel...",async()=>save(await(await post("/api/excel",{deck})).blob(),"presentation.xlsx"));
$("pdf").onclick=()=>run($("more"),"Preparing PDF...",async()=>{
await document.fonts.ready;const pdf=new jspdf.jsPDF({orientation:"landscape",unit:"mm",format:"a4"});
const list=[...document.querySelectorAll(".slide")];
for(let i=0;i<list.length;i++){const c=await html2canvas(list[i],{scale:2,onclone:(doc,el)=>{el.style.transform="none";el.style.transition="none";el.style.boxShadow="none"}});
const k=Math.min(277/c.width,190/c.height),w=c.width*k,h=c.height*k;if(i)pdf.addPage();
pdf.addImage(c.toDataURL("image/jpeg",.92),"JPEG",(297-w)/2,(210-h)/2,w,h)}
pdf.save("presentation.pdf")});
</script></body></html>"""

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
    user = request.form.get("username", "").strip()
    pw = request.form.get("password", "")
    if hmac.compare_digest(user.encode(), USER.encode()) and hmac.compare_digest(pw.encode(), PASS.encode()):
        session["ok"] = True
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
    return PAGE.replace("__TYPES__", "".join(f"<option>{t}</option>" for t in TYPES)).replace("__THEMES__", "".join(f"<option>{t}</option>" for t in THEMES))

if __name__ == "__main__":
    app.run(debug=False)
