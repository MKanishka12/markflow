import io, json, os, re, threading, uuid
from pathlib import Path
from dotenv import load_dotenv
from flask import Flask, Response, abort, redirect, render_template_string, request, send_file, send_from_directory
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Inches
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Side
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, Image

BASE = Path(__file__).parent
load_dotenv(BASE / ".env")
PHOTOS, PASS, MAX = BASE / "photos", 25, 50   # pass mark and maximum mark
PHOTOS.mkdir(exist_ok=True)
PASSWORD, LOCK = os.getenv("APP_PASSWORD"), threading.Lock()
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024

def load(name, default):
    f = BASE / name
    return json.loads(f.read_text("utf-8")) if f.exists() else default

def config():
    c = load("cat_config.json", {})
    c["subjects"] = [[t, c["head"]["Subject Name"], c["head"]["Staff"], ""] for t in ("CAT-I", "CAT-II", "CAT-III")]
    return c

def marks_file():
    return "cat_marks_" + re.sub(r"\W", "", load("cat_config.json", {})["head"]["Subject Code"]) + ".json"

def store(name, data):
    (BASE / name).write_text(json.dumps(data, indent=1), "utf-8")

@app.before_request
def guard():  # password is needed when phones can reach the laptop
    if PASSWORD and (not request.authorization or request.authorization.password != PASSWORD):
        return Response("Login needed", 401, {"WWW-Authenticate": "Basic"})

PAGE = """<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>MarkFlow</title><style>body{font-family:system-ui;margin:16px;background:#FFF5F7}h1{color:#922E50}
button,label.b{display:inline-block;background:#922E50;color:#fff;border:0;border-radius:6px;padding:10px 14px;margin:4px}
td,th{border:1px solid #ccc;padding:3px;background:#fff}table{border-collapse:collapse}td input{width:48px}
.f{background:#ffe08a}textarea{width:100%;height:120px}.w{overflow:auto}</style><h1>MarkFlow</h1>
<h3>{{ c.head['Subject Code'] }} {{ c.head['Subject Name'] }}</h3>
{% for s in c.subjects %}<label class="b">{{ s[0] }} photos<input type="file" accept="image/*" multiple hidden onchange="send(this,'{{ s[0] }}')"></label>{% endfor %}
<div id="log"></div><button onclick="location.reload()">Refresh table</button>
<form method="post" action="/save"><div class="w"><table><tr><th>Roll No<th>Name{% for s in c.subjects %}<th>{{ s[0] }}{% endfor %}</tr>
{% for _, roll, name in c.students %}<tr><td>{{ roll }}<td>{{ name }}{% for s in c.subjects %}{% set m = marks.get(roll,{}).get(s[0],{}) %}
<td class="{{ 'f' if m.flag }}"><input name="{{ roll }}|{{ s[0] }}" value="{{ m.v }}">
{% if m.img %}<a href="/photo/{{ m.img }}" target="_blank">📷</a>{% endif %}
{% if m.flag %}<br><small>{{ m.flag }}</small><br><input type="checkbox" name="ok|{{ roll }}|{{ s[0] }}" style="width:auto">OK{% endif %}{% endfor %}</tr>{% endfor %}</table></div>
<button>Save marks</button> Absent = type AB</form>
<p>Download: <a href="/get/docx">Word</a> | <a href="/get/xlsx">Excel</a> | <a href="/get/pdf">PDF</a></p>
<details><summary>Class settings</summary><form method="post" action="/settings">
{% for k, v in c.head.items() %}<p>{{ k }} <input name="{{ k }}" value="{{ v }}" size="50">{% endfor %}
<p>Students: register no | roll no | name<textarea name="students">{% for r in c.students %}{{ r|join('|') }}
{% endfor %}</textarea><button>Save settings</button></form></details>
<script>async function send(el,cat){for(const f of el.files){const line=document.createElement('p');line.textContent=f.name+' : reading...';log.append(line);
const d=new FormData();d.append('photo',f);d.append('cat',cat);try{const r=await fetch('/scan',{method:'POST',body:d});line.textContent=f.name+' : '+await r.text()}
catch(e){line.textContent=f.name+' : failed, try again'}}if(!/NOT|fail/i.test(log.textContent))setTimeout(()=>location.reload(),1500);el.value=''}</script>
<style>
:root{color-scheme:light;--ink:#42152A;--wine:#922E50;--rose:#E7A6B8;--paper:#FFF5F7;--pen:#c8173f}
body{margin:0;padding:0 24px 40px;background:var(--paper) repeating-linear-gradient(transparent 0 31px,#f3dbe2 31px 32px);color:var(--ink);font-family:'Segoe UI',system-ui,sans-serif}
.hero{margin:0 -24px 20px;padding:22px 24px;background:var(--ink);color:#fff;display:flex;justify-content:space-between;align-items:center;gap:16px;flex-wrap:wrap}
.hero h1{margin:0;color:#fff;font:700 40px Georgia,serif}.hero p{margin:6px 0 0;color:var(--rose)}
.sheet{position:relative;width:92px;height:118px;background:#fff;border-radius:4px;overflow:hidden;transform:rotate(4deg);transition:transform .3s}
.sheet i{display:block;height:5px;margin:11px 10px 0;background:var(--rose);border-radius:3px}
.sheet b{position:absolute;right:10px;bottom:8px;color:var(--pen);font:italic 700 28px 'Segoe Print',cursive}
.sheet:after{content:"";position:absolute;left:0;right:0;top:0;height:3px;background:var(--pen);box-shadow:0 0 14px 6px #c8173f66;animation:scan 3s ease-in-out infinite}
@keyframes scan{50%{top:115px}}
.scanning .sheet{transform:rotate(0) scale(1.1)}.scanning .sheet:after{animation-duration:.8s}
button,label.b{cursor:pointer;transition:transform .15s,background .15s;font-weight:600}
button:hover,label.b:hover{background:var(--ink);transform:translateY(-2px)}
label.b:focus-within{outline:3px solid var(--pen)}
.bar{height:10px;background:#fff;border:1px solid var(--rose);border-radius:9px;margin:14px 0 4px;overflow:hidden}
.bar span{display:block;height:100%;width:0;background:var(--wine);transition:width 1s}
#log p{background:#fff;border-left:5px solid var(--wine);padding:8px 12px;margin:6px 0;animation:in .3s}
#log p.bad{border-color:#d98a00}#log p.busy{animation:pulse 1s infinite alternate}
@keyframes in{from{opacity:0;transform:translateX(-12px)}}@keyframes pulse{to{opacity:.45}}
table{width:100%;box-shadow:0 6px 20px #42152a1a}th{background:var(--wine);color:#fff;padding:9px}
td{border-color:var(--rose);padding:6px}tr:hover td{background:#fdeaf0}
td input{border:0;border-bottom:2px solid var(--rose);background:transparent;color:var(--pen);font:700 17px 'Segoe Print',cursive;text-align:center}
td input:focus{outline:2px solid var(--wine)}tr:hover td.f,td.f{background:#ffe08a}
p>a[href^="/get/"]{display:inline-block;background:#fff;border:2px solid var(--wine);color:var(--wine);border-radius:8px;padding:10px 22px;text-decoration:none;font-weight:700;transition:.15s}
p>a[href^="/get/"]:hover{background:var(--wine);color:#fff}
@media(prefers-reduced-motion:reduce){*,*:after{animation:none!important;transition:none!important}}
</style>
<script>
(()=>{const h=document.querySelector('h1'),hero=document.createElement('div');hero.className='hero';
hero.innerHTML='<div><h1>MarkFlow</h1><p>Scan the booklet, check the marks, download the report.</p></div><div class="sheet" aria-hidden="true"><i></i><i></i><i></i><i></i><b>41</b></div>';h.replaceWith(hero);
const cells=[...document.querySelectorAll('td input:not([type=checkbox])')],done=cells.filter(i=>i.value).length;
const box=document.createElement('div');box.innerHTML='<div class="bar"><span></span></div><p>'+done+' of '+cells.length+' marks entered</p>';
const log=document.getElementById('log');log.before(box);
setTimeout(()=>box.querySelector('span').style.width=(cells.length?done*100/cells.length:0)+'%',100);
new MutationObserver(()=>{let busy=false;for(const p of log.children){const b=p.textContent.endsWith('reading...');busy=busy||b;
p.classList.toggle('busy',b);p.classList.toggle('bad',/NOT|fail/i.test(p.textContent))}
document.body.classList.toggle('scanning',busy)}).observe(log,{childList:true,subtree:true,characterData:true})})();
</script>
"""

@app.get("/")
def home():
    return render_template_string(PAGE, c=config(), marks=load(marks_file(), {}))

@app.post("/scan")
def scan():
    photo, c = request.files["photo"], config()
    data = photo.read()
    prompt = ('Front page of an exam answer booklet. Return JSON only: {"register_number":"","roll_number":"",'
              '"subject_code":"","total":"","question_marks":[]}. total is the final Grand Total at the bottom right. '
              'question_marks is every awarded mark as numbers (no totals). Use "" if unreadable. Never guess.')
    try:
        client = genai.Client(api_key=os.getenv("GEMINI_API_KEY")); reply = client.models.generate_content(
            model=os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite"),
            contents=[types.Part.from_bytes(data=data, mime_type=photo.mimetype), prompt],
            config=types.GenerateContentConfig(response_mime_type="application/json"))
        r = json.loads(reply.text)
    except Exception as e:
        app.logger.exception("Scan failed")
        return f"Scan failed: {e}"
    norm = lambda v: re.sub(r"\W", "", str(v)).upper()
    num = lambda v: int(re.findall(r"\d+", str(v))[-1]) if re.findall(r"\d+", str(v)) else None
    code = request.form["cat"] if norm(c["head"]["Subject Code"]) == norm(r.get("subject_code")) else None
    reg = norm(r.get("register_number"))
    by_reg = next((s for s in c["students"] if reg and norm(s[0]) == reg), None)
    by_roll = next((s for s in c["students"] if num(s[1]) == num(r.get("roll_number")) is not None), None)
    student = by_reg or by_roll
    if not code or not student:
        return f"NOT MATCHED (roll {r.get('roll_number')}, subject {r.get('subject_code')}). Type it in the table."
    total, flags = str(r.get("total", "")).strip(), []
    if by_reg != by_roll and (by_reg or student[0]):
        flags.append("check reg/roll no")
    try:
        if abs(sum(map(float, r["question_marks"])) - float(total)) > 0.01 or not 0 <= float(total) <= MAX:
            flags.append("check total")
    except (ValueError, TypeError, KeyError):
        flags.append("check total")
    name = uuid.uuid4().hex + ".jpg"
    (PHOTOS / name).write_bytes(data)
    with LOCK:
        marks = load(marks_file(), {})
        cell = marks.setdefault(student[1], {})
        if code in cell and cell[code]["v"] not in ("", total):
            flags.append(f"was {cell[code]['v']}")
        cell[code] = {"v": total, "flag": ", ".join(flags), "img": name}
        store(marks_file(), marks)
    return f"{student[1]} {code} = {total} {', '.join(flags)}"

@app.get("/photo/<name>")
def photo(name):
    return send_from_directory(PHOTOS, name)

@app.post("/save")
def save():
    with LOCK:
        marks = load(marks_file(), {})
        for key, v in request.form.items():
            if key.startswith("ok|"):
                continue
            roll, code = key.split("|")
            v = v.strip().upper()
            cell = marks.setdefault(roll, {}).setdefault(code, {"v": "", "flag": "", "img": ""})
            if v != cell["v"] or f"ok|{key}" in request.form:
                cell.update(v=v, flag="")
        store(marks_file(), marks)
    return redirect("/")

@app.post("/settings")
def settings():
    c, f = config(), request.form
    c["head"] = {k: f[k] for k in c["head"]}
    for key, n in (("students", 3),):
        rows = [[x.strip() for x in re.split(r"[|\t]", line)] for line in f[key].splitlines() if line.strip()]
        if any(len(r) != n for r in rows):
            return f"Each {key} line needs {n} parts separated by |. Go back and fix it."
        c[key] = rows
    c.pop("subjects"); store("cat_config.json", c)
    return redirect("/")

def valid(v):
    if v == "AB":
        return True
    try:
        return 0 <= float(v) <= MAX
    except ValueError:
        return False

@app.get("/get/<kind>")
def get(kind):
    c, marks = config(), load(marks_file(), {})
    h, subs, studs = c["head"], c["subjects"], c["students"]
    short = lambda code: code[2:] if code.startswith("24") else code
    rows, fails, bad = [], [], 0
    for i, (_, roll, name) in enumerate(studs, 1):
        cells = [marks.get(roll, {}).get(s[0], {}) for s in subs]
        bad += sum(not valid(m.get("v", "")) or bool(m.get("flag")) for m in cells)
        vals = [m.get("v", "") for m in cells]
        failed = sum(v == "AB" or (valid(v) and float(v) < PASS) for v in vals)
        fails.append(failed)
        rows.append([f"{i}.", roll, name, *vals, str(failed)])
    if bad or not studs:
        return f"{bad} cells are empty, invalid or highlighted. Fix them (or tick OK), save, then download."
    main = [["S.No", "Roll.No", "Student Name", *[f"{short(s[0])}\n{s[3]}" for s in subs], "No. of\nCATs\nfailed"]] + rows
    summary = [["S.No", "Exam", "Subject Name", "Staff Name", "Appeared", "Passed", "Failed", "Pass %"]]
    for i, s in enumerate(subs):
        got = [float(r[3 + i]) for r in rows if r[3 + i] != "AB"]
        ok = sum(x >= PASS for x in got)
        summary.append([str(i + 1), s[0], s[1], s[2], str(len(got)), str(ok), str(len(got) - ok),
                        str(int(ok * 100 / len(got) + .5)) if got else "-"])
    clear = fails.count(0)
    dist = [["No. of CATs Failed", "All clear", *map(str, range(1, len(subs) + 1))],
            ["No. of Students", str(clear), *[str(fails.count(n)) for n in range(1, len(subs) + 1)]]]
    top = [h["Department"], h["Year line"], h["Title"]]
    info = [f"Year/ Sem : {h['Year/Sem']}          Room No : {h['Room No']}",
            f"Subject : {h['Subject Code']} - {h['Subject Name']}", f"Staff : {h['Staff']}          Class Strength: {len(studs)}"]
    overall = f"Overall Pass % : {clear}/{len(studs)}={clear * 100 / len(studs):.1f}%"
    sign = "Subject Staff                         HoD/CSE                         Principal"
    logo, out = str(BASE / "logo.png"), io.BytesIO()
    if kind == "docx":
        d = Document()
        s = d.sections[0]
        s.page_width, s.page_height = Inches(8.27), Inches(11.69)
        s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Inches(.6)
        d.styles["Normal"].font.name, d.styles["Normal"].font.size = "Cambria", 127000
        d.add_picture(logo, width=Inches(3.9)); d.paragraphs[-1].alignment = 1
        for t in top:
            p = d.add_paragraph(); p.alignment = 1; p.add_run(t).bold = True
        for t in info:
            d.add_paragraph(t)
        for block in (main, summary, overall, sign, dist):
            if isinstance(block, str):
                d.add_paragraph("\n" + block + "\n")
                continue
            t = d.add_table(rows=len(block), cols=len(block[0]), style="Table Grid")
            for row, values in zip(t.rows, block):
                for cell, v in zip(row.cells, values):
                    cell.text = v
            if block is main:
                for row in t.rows:
                    row.cells[2].width = Inches(2)
        d.save(out)
    elif kind == "xlsx":
        wb = Workbook(); ws = wb.active
        line, width = Side(style="thin"), max(len(main[0]), 8)
        ws.add_image(XLImage(logo), "C1"); ws.row_dimensions[1].height = 120
        ws.append([])
        for block in (*top, *info, main, summary, overall, sign, dist):
            if isinstance(block, str):
                ws.append([block]); ws.merge_cells(start_row=ws.max_row, end_row=ws.max_row, start_column=1, end_column=width)
                ws.cell(ws.max_row, 1).alignment = Alignment(horizontal="center")
                continue
            for values in block:
                ws.append([v.lstrip("=") for v in values])
                for cell in ws[ws.max_row][:len(values)]:
                    cell.border = Border(line, line, line, line)
                    cell.alignment = Alignment(wrap_text=True, vertical="center")
            ws.append([])
        for col, w in zip("ABCDEFGHI", (7, 12, 34, 16, 14, 13, 13, 13, 12)):
            ws.column_dimensions[col].width = w
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        wb.save(out)
    elif kind == "pdf":
        css = getSampleStyleSheet()
        mid, left = css["Title"], css["Normal"]
        mid.fontName, mid.fontSize, mid.leading, mid.spaceAfter = "Times-Bold", 12, 14, 0
        left.fontName = "Times-Bold"
        grid = [("GRID", (0, 0), (-1, -1), .7, "black"), ("FONT", (0, 0), (-1, -1), "Times-Roman", 9),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]
        wrap = lambda t: [[Paragraph(v.replace("&", "&amp;").replace("<", "&lt;"), css["BodyText"]) if len(v) > 14 else v for v in r] for r in t]
        story = [Image(logo, 280, 280 * Image(logo).imageHeight / Image(logo).imageWidth)]
        story += [Paragraph(t, mid) for t in top] + [Paragraph(t.replace("          ", " &nbsp;" * 20), left) for t in info]
        each = 270 / len(subs)
        story += [Table(wrap(main), [30, 45, 140, *[each] * len(subs), 45], style=grid), Spacer(1, 12),
                  Table(wrap(summary), [28, 62, 130, 90, 55, 40, 40, 40], style=grid), Spacer(1, 14),
                  Paragraph(overall, left), Spacer(1, 40), Paragraph(sign.replace("                         ", " &nbsp;" * 30), left),
                  Spacer(1, 20), Table(dist, style=grid)]
        SimpleDocTemplate(out, leftMargin=20, rightMargin=20, topMargin=20).build(story)
    else:
        abort(404)
    out.seek(0)
    return send_file(out, as_attachment=True, download_name=f"CAT_Marks_{h['Subject Code']}.{kind}")

if __name__ == "__main__":
    app.run(host="0.0.0.0" if PASSWORD else "127.0.0.1", port=5000)
