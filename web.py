import hashlib, hmac, io, json, os, time
from pathlib import Path
from flask import Flask, request, session, redirect, jsonify, send_file, render_template_string
from google import genai
from google.genai import types
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.shared import Inches
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, Side
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.utils import ImageReader
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, Image
from scan import PROMPT   # also loads .env

USER, PASSWORD = os.getenv("APP_USERNAME", "staff"), os.getenv("APP_PASSWORD")
if not PASSWORD:
    raise RuntimeError("Set APP_PASSWORD first")
LOGO = str(Path(__file__).with_name("logo.png"))
app = Flask(__name__)
app.secret_key = hashlib.sha256((PASSWORD + os.getenv("GEMINI_API_KEY", "")).encode()).hexdigest()
app.config.update(SESSION_COOKIE_SAMESITE="Lax", SESSION_COOKIE_SECURE=bool(os.getenv("RENDER")),
                  MAX_CONTENT_LENGTH=10 * 1024 * 1024, MAX_FORM_MEMORY_SIZE=5 * 1024 * 1024)

STYLE = """<meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>MarkFlow</title><style>
body{margin:0;font-family:'Segoe UI',system-ui;background:#FFF5F7;color:#42152A}
header{background:#42152A;color:#fff;padding:22px;display:flex;justify-content:space-between;align-items:center}
h1{font-family:Georgia,serif;margin:0}main{max-width:1000px;margin:auto;padding:16px}
input,select{box-sizing:border-box;width:100%;padding:10px;border:1px solid #E7A6B8;border-radius:8px;font:inherit}
button,.b{display:inline-block;background:#922E50;color:#fff;border:0;border-radius:8px;padding:12px 20px;margin:4px;font-weight:700;cursor:pointer;transition:transform .15s}
button:hover,.b:hover{transform:translateY(-3px)}
.doc{position:relative;width:60px;height:76px;border-radius:4px;overflow:hidden;background:repeating-linear-gradient(#fff 0 10px,#E7A6B8 10px 14px)}
.doc:after{content:"";position:absolute;left:0;right:0;top:0;height:3px;background:#c8173f;box-shadow:0 0 12px 5px #c8173f88;animation:scan 2s infinite alternate}
.busy .doc:after{animation-duration:.5s}@keyframes scan{to{top:73px}}@keyframes in{from{opacity:0;transform:translateY(16px)}}
.drop{display:block;border:3px dashed #E7A6B8;background:#fff;border-radius:16px;text-align:center;padding:30px;cursor:pointer}
.bar{height:10px;background:#f0d5dc;border-radius:9px;margin:12px 0}.bar span{display:block;height:100%;width:0;background:#922E50;border-radius:9px;transition:width .5s}
.card{background:#fff;border-radius:14px;padding:16px;margin:12px 0;box-shadow:0 6px 18px #42152a1c;animation:in .4s;display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px}
.card small{display:block}.wide{grid-column:1/-1}.warn{color:#b35c00;font-weight:700}
form.login{max-width:300px;margin:14vh auto;background:#fff;padding:30px;border-radius:14px;text-align:center;animation:in .5s}form.login input{margin:6px 0}</style>"""

LOGIN = STYLE + """<style>body{background:#42152A}</style><form method="post" class="login"><h1>MarkFlow</h1><p>Staff login</p>
<p class="warn">{{ error }}</p><input name="user" placeholder="Username" required>
<input name="password" type="password" placeholder="Password" required><button>Login</button></form>"""

PAGE = STYLE + """<style>
body{display:flex;min-height:100vh}nav{width:210px;flex-shrink:0;background:#42152A;color:#fff;padding:20px 12px;display:flex;flex-direction:column;gap:6px;position:sticky;top:0;height:100vh;box-sizing:border-box}
nav a{color:#E7A6B8;padding:12px;border-radius:8px;text-decoration:none;cursor:pointer}nav a.on,nav a:hover{background:#922E50;color:#fff}
main{flex:1;min-width:0;margin:0;max-width:none;padding:24px}section{display:none;animation:in .4s}section.on{display:block}
.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px}.stat,.panel{background:#fff;border-radius:14px;padding:18px;box-shadow:0 6px 18px #42152a1c}
.stat b{display:block;font-size:34px;color:#922E50}.panel{margin-top:16px;overflow-x:auto}.row{display:flex;align-items:center;gap:10px;margin:8px 0}.row span{width:70px}
.row i{height:18px;background:#922E50;border-radius:5px;transition:width .8s}table{width:100%;border-collapse:collapse}th{background:#922E50;color:#fff}th,td{padding:9px;border-bottom:1px solid #E7A6B8;text-align:left}
@media(max-width:700px){body{display:block}nav{width:auto;height:auto;flex-direction:row;flex-wrap:wrap;z-index:2}nav h1{display:none}}</style>
<nav><h1>MarkFlow</h1><a data-v="dash">📊 Dashboard</a><a data-v="scan">📷 Scan booklets</a><a data-v="rec">📋 Records</a><a href="/logout" id="bye">🚪 Logout</a></nav><main>
<section id="dash"><h2>Dashboard</h2><div class="stats" id="stats"></div><div class="panel"><h3>Marks spread</h3><div id="chart"></div></div></section>
<section id="scan"><h2>Scan booklets</h2>
<p><b>Which test is this batch?</b><select id="exam"><option value="">Choose</option>
<option>Continuous Assessment Test - I</option><option>Continuous Assessment Test - II</option><option>Continuous Assessment Test - III</option></select>
<label class="drop">📸 <b>Select booklet front page photos</b><br>You can select many at once
<input id="files" type="file" accept="image/jpeg,image/png" multiple hidden></label>
<div class="bar"><span id="bar"></span></div><div id="status"></div><div id="cards"></div>
</section><section id="rec"><h2>Records</h2><input id="find" placeholder="Search register no, roll no or name">
<div class="panel"><table><thead><tr><th>Register No<th>Roll No<th>Name<th>Subject<th>Total</thead><tbody id="body"></tbody></table></div><button type="button" id="wipe">Clear all records</button>
<form id="out" method="post" action="/export"><input type="hidden" name="data">
<button name="kind" value="docx">Word</button><button name="kind" value="pdf">PDF</button><button name="kind" value="xlsx">Excel</button></form></section></main>
<script>
const F={register_number:'Register No',roll_number:'Roll No',student_name:'Name',department:'Department',year:'Year',semester:'Semester',section:'Section',subject_code:'Subject Code',subject_name:'Subject Name',exam_date:'Date',session:'Session',max_marks:'Max Marks',total_marks:'Total',marks:'Question marks (question:mark)'};
function check(c){const v=k=>c.querySelector('[data-k='+k+']').value;const sum=v('marks').split(',').reduce((a,p)=>a+(Number(p.split(':').pop())||0),0);
c.querySelector('.warn').textContent=sum===Number(v('total_marks'))?'':'Check: question marks add to '+sum+', total says '+v('total_marks')}
function card(d,name){const c=document.createElement('div');c.className='card';c.innerHTML='<b class="wide"></b>';c.firstChild.textContent=name;
for(const k in F){const l=document.createElement('label'),i=document.createElement('input');l.innerHTML='<small>'+F[k]+'</small>';i.dataset.k=k;i.value=d[k]||'';if(k=='marks')l.className='wide';l.append(i);c.append(l)}
c.insertAdjacentHTML('beforeend','<div class="warn wide"></div><div class="wide"><button type="button">Remove</button></div>');
c.querySelector('button').onclick=()=>{c.remove();update()};c.oninput=()=>{check(c);update()};cards.append(c);check(c);c.dataset.file=name;update()}
files.onchange=async()=>{const list=[...files.files],failed=[];let n=0;files.disabled=true;document.body.classList.add('busy');
for(const f of list){msg.textContent='Reading '+(n+1)+' of '+list.length+': '+f.name;
try{const fd=new FormData();fd.append('photo',f);const r=await fetch('/read',{method:'POST',body:fd});const d=await r.json();if(d.error)throw d.error;card(d,f.name)}
catch(e){failed.push(f.name)}bar.style.width=(++n/list.length*100)+'%'}
msg.textContent=failed.length?'Failed (select these again): '+failed.join(', '):'Done. Check every value with the paper.';
files.disabled=false;files.value='';document.body.classList.remove('busy')};
out.onsubmit=e=>{const rows=[...cards.children].map(c=>Object.fromEntries([...c.querySelectorAll('[data-k]')].map(i=>[i.dataset.k,i.value])));
if(!exam.value||!rows.length){e.preventDefault();alert('Choose the test and scan at least one booklet.');return}
out.data.value=JSON.stringify({exam:exam.value,rows})};
const msg=document.getElementById('status');let ready=false;
const data=()=>[...cards.children].map(c=>Object.fromEntries([['file',c.dataset.file],...[...c.querySelectorAll('[data-k]')].map(i=>[i.dataset.k,i.value])]));
function update(){const rows=data();if(ready)localStorage.setItem('mf',JSON.stringify({exam:exam.value,rows}));
const got=rows.filter(r=>r.total_marks!==''&&!isNaN(r.total_marks)),marks=got.map(r=>Number(r.total_marks));
const pass=got.filter(r=>Number(r.total_marks)>=(Number(r.max_marks)||50)/2).length;
stats.innerHTML=[['Sheets scanned',rows.length],['Average mark',got.length?(marks.reduce((a,b)=>a+b,0)/got.length).toFixed(1):0],['Passed',pass],['Failed',got.length-pass]].map(x=>'<div class="stat">'+x[0]+'<b>'+x[1]+'</b></div>').join('');
chart.innerHTML=[['0-24',0,25],['25-34',25,35],['35-44',35,45],['45+',45,1e9]].map(([n,a,b])=>{const k=marks.filter(m=>m>=a&&m<b).length;return '<div class="row"><span>'+n+'</span><i style="width:'+(marks.length?k/marks.length*60:0)+'%"></i>'+k+'</div>'}).join('');
body.replaceChildren(...rows.filter(r=>(r.register_number+' '+r.roll_number+' '+r.student_name).toLowerCase().includes(find.value.toLowerCase())).map(r=>{const tr=document.createElement('tr');
for(const k of ['register_number','roll_number','student_name','subject_code','total_marks'])tr.insertCell().textContent=r[k];return tr}))}
function show(v){for(const s of document.querySelectorAll('section'))s.classList.toggle('on',s.id==v);for(const a of document.querySelectorAll('nav a[data-v]'))a.classList.toggle('on',a.dataset.v==v)}
for(const a of document.querySelectorAll('nav a[data-v]'))a.onclick=()=>show(a.dataset.v);
find.oninput=update;exam.onchange=update;
wipe.onclick=()=>{if(confirm('Delete all records from this browser?')){cards.replaceChildren();update()}};
bye.onclick=e=>{if(!confirm('Logout? Records in this browser will be cleared.'))e.preventDefault();else localStorage.removeItem('mf')};
const old=JSON.parse(localStorage.getItem('mf')||'{}');exam.value=old.exam||'';for(const r of old.rows||[])card(r,r.file);ready=true;update();show('dash');
</script>"""


@app.before_request
def need_login():
    if request.path != "/login" and not session.get("ok"):
        return redirect("/login")


@app.route("/login", methods=["GET", "POST"])
def login():
    error = ""
    if request.method == "POST":
        if request.form["user"].strip() == USER and hmac.compare_digest(
                request.form["password"].encode(), PASSWORD.encode()):
            session["ok"] = True
            return redirect("/")
        error = "Wrong username or password."
    return render_template_string(LOGIN, error=error)


@app.get("/logout")
def logout():
    session.clear()
    return redirect("/login")


@app.get("/")
def home():
    return render_template_string(PAGE)


@app.post("/read")
def read():
    photo = request.files["photo"]
    data = photo.read()
    for attempt in range(3):   # Google is sometimes busy, so try 3 times
        try:
            client = genai.Client(api_key=os.getenv("GEMINI_API_KEY"))
            reply = client.models.generate_content(
                model=os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite"),
                contents=[types.Part.from_bytes(data=data, mime_type=photo.mimetype), PROMPT],
                config=types.GenerateContentConfig(response_mime_type="application/json"))
            d = json.loads(reply.text)
            qs = d.pop("questions", [])
            labels = {str(q.get("q")) for q in qs}
            d["marks"] = ", ".join(
                f"{q.get('q')}{'(i)' if str(q.get('q')) + '(ii)' in labels else ''}:{q.get('marks')}" for q in qs)
            return jsonify(d)
        except Exception as e:
            app.logger.exception("Scan failed")
            error = str(e)
            time.sleep(3)
    return jsonify(error=error)


@app.post("/export")
def export():
    batch, kind = json.loads(request.form["data"]), request.form["kind"]
    rows = [{k: str(v).strip().lstrip("=") for k, v in r.items()} for r in batch["rows"]]
    if len({r["subject_code"].upper() for r in rows}) > 1:
        return "These booklets have different subject codes. Go back, then fix or remove the wrong ones."
    a = rows[0]
    info = [batch["exam"], f"Subject: {a['subject_code']} - {a['subject_name']}",
            f"Department: {a['department']}   Year/Sem: {a['year']}/{a['semester']} {a['section']}",
            f"Date: {a['exam_date']} {a['session']}   Max Marks: {a['max_marks']}"]
    table = [["S.No", "Register No", "Roll No", "Student Name", "Question-wise marks", "Total"]] + [
        [str(i), r["register_number"], r["roll_number"], r["student_name"], r["marks"], r["total_marks"]]
        for i, r in enumerate(rows, 1)]
    w, h = ImageReader(LOGO).getSize()
    out = io.BytesIO()
    if kind == "docx":
        doc = Document()
        s = doc.sections[0]
        s.orientation, s.page_width, s.page_height = WD_ORIENT.LANDSCAPE, Inches(11.69), Inches(8.27)
        doc.add_picture(LOGO, width=Inches(4))
        doc.paragraphs[-1].alignment = 1
        for line in info:
            doc.add_paragraph(line).alignment = 1
        t = doc.add_table(rows=len(table), cols=6, style="Table Grid")
        for row, values in zip(t.rows, table):
            for cell, value in zip(row.cells, values):
                cell.text = value
        doc.save(out)
    elif kind == "xlsx":
        wb = Workbook()
        ws = wb.active
        pic = XLImage(LOGO)
        pic.width, pic.height = 380, 380 * h / w
        ws.add_image(pic, "B1")
        ws.row_dimensions[1].height = pic.height * 0.8
        ws.append([""])
        for line in info:
            ws.append([line])
            ws.cell(ws.max_row, 1).font = Font(bold=True)
        edge = Side(style="thin")
        for values in table:
            ws.append(values)
            for cell in ws[ws.max_row]:
                cell.border = Border(edge, edge, edge, edge)
                cell.alignment = Alignment(wrap_text=True, vertical="center")
        for col, width in zip("ABCDEF", (7, 18, 9, 24, 55, 8)):
            ws.column_dimensions[col].width = width
        wb.save(out)
    else:
        kind, css = "pdf", getSampleStyleSheet()
        esc = lambda v: v.replace("&", "&amp;").replace("<", "&lt;")
        cells = [[Paragraph(esc(v), css["BodyText"]) for v in row] for row in table]
        SimpleDocTemplate(out, pagesize=landscape(A4)).build(
            [Image(LOGO, 280, 280 * h / w)] + [Paragraph(esc(x), css["Heading4"]) for x in info] + [
                Spacer(1, 8), Table(cells, [35, 105, 45, 130, 340, 45], repeatRows=1,
                                    style=[("GRID", (0, 0), (-1, -1), 0.5, "black")])])
    out.seek(0)
    return send_file(out, as_attachment=True, download_name=f"MarkFlow_Marks.{kind}")


if __name__ == "__main__":
    app.run(port=5000)
