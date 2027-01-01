import base64, re, urllib.request
from itsdangerous import BadData, URLSafeTimedSerializer
import hashlib, hmac, io, json, os, sqlite3, time
from werkzeug.security import check_password_hash, generate_password_hash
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
<p class="warn">{{ error }}</p><input name="user" placeholder="Username or email" required>
<input name="password" type="password" placeholder="Password" required><button>Login</button></form>"""

PAGE = STYLE + """<style>
body{display:flex;min-height:100vh}nav{width:210px;flex-shrink:0;background:#42152A;color:#fff;padding:20px 12px;display:flex;flex-direction:column;gap:6px;position:sticky;top:0;height:100vh;box-sizing:border-box}
nav a{color:#E7A6B8;padding:12px;border-radius:8px;text-decoration:none;cursor:pointer}nav a.on,nav a:hover{background:#922E50;color:#fff}
main{flex:1;min-width:0;margin:0;max-width:none;padding:24px}section{display:none;animation:in .4s}section.on{display:block}
.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px}.stat,.panel{background:#fff;border-radius:14px;padding:18px;box-shadow:0 6px 18px #42152a1c}
.stat b{display:block;font-size:34px;color:#922E50}.panel{margin-top:16px;overflow-x:auto}.row{display:flex;align-items:center;gap:10px;margin:8px 0}.row span{width:70px}
.row i{height:18px;background:#922E50;border-radius:5px;transition:width .8s}table{width:100%;border-collapse:collapse}th{background:#922E50;color:#fff}th,td{padding:9px;border-bottom:1px solid #E7A6B8;text-align:left}
@media(max-width:700px){body{display:block}nav{width:auto;height:auto;flex-direction:row;flex-wrap:wrap;z-index:2}nav h1{display:none}}</style>
<span id="who" hidden data-user="{{ user }}" data-name="{{ name }}"></span><nav><h1>MarkFlow</h1><a data-v="dash">📊 Dashboard</a><a data-v="scan">📷 Scan booklets</a><a data-v="rec">📋 Records</a><a href="/logout" id="bye">🚪 Logout</a></nav><main>
<section id="dash"><h2>Dashboard</h2><div class="stats" id="stats"></div><div class="panel"><h3>Marks spread</h3><div id="chart"></div></div></section>
<section id="scan"><h2>Scan booklets</h2>
<p><b>Which test is this batch?</b><select id="exam"><option value="">Choose</option>
<option>Continuous Assessment Test - I</option><option>Continuous Assessment Test - II</option><option>Continuous Assessment Test - III</option></select>
<label class="drop">📸 <b>Select booklet front page photos</b><br>You can select many at once
<input id="files" type="file" accept="image/jpeg,image/png" multiple hidden></label>
<div class="bar"><span id="bar"></span></div><div id="status"></div><div id="cards"></div>
</section><section id="rec"><h2>Records</h2><input id="srch" placeholder="Search register no, roll no or name">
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
function update(){const rows=data();if(ready)localStorage.setItem('mf:'+who.dataset.user,JSON.stringify({exam:exam.value,rows}));
const got=rows.filter(r=>r.total_marks!==''&&!isNaN(r.total_marks)),marks=got.map(r=>Number(r.total_marks));
const pass=got.filter(r=>Number(r.total_marks)>=(Number(r.max_marks)||50)/2).length;
stats.innerHTML=[['Sheets scanned',rows.length],['Average mark',got.length?(marks.reduce((a,b)=>a+b,0)/got.length).toFixed(1):0],['Passed',pass],['Failed',got.length-pass]].map(x=>'<div class="stat">'+x[0]+'<b>'+x[1]+'</b></div>').join('');
chart.innerHTML=[['0-24',0,25],['25-34',25,35],['35-44',35,45],['45+',45,1e9]].map(([n,a,b])=>{const k=marks.filter(m=>m>=a&&m<b).length;return '<div class="row"><span>'+n+'</span><i style="width:'+(marks.length?k/marks.length*60:0)+'%"></i>'+k+'</div>'}).join('');
body.replaceChildren(...rows.filter(r=>(r.register_number+' '+r.roll_number+' '+r.student_name).toLowerCase().includes(srch.value.toLowerCase())).map(r=>{const tr=document.createElement('tr');
for(const k of ['register_number','roll_number','student_name','subject_code','total_marks'])tr.insertCell().textContent=r[k];return tr}))}
function show(v){for(const s of document.querySelectorAll('section'))s.classList.toggle('on',s.id==v);for(const a of document.querySelectorAll('nav a[data-v]'))a.classList.toggle('on',a.dataset.v==v)}
for(const a of document.querySelectorAll('nav a[data-v]'))a.onclick=()=>show(a.dataset.v);
srch.oninput=update;exam.onchange=update;
wipe.onclick=()=>{if(confirm('Delete all records from this browser?')){cards.replaceChildren();update()}};
bye.onclick=e=>{if(!confirm('Logout? Records in this browser will be cleared.'))e.preventDefault();else localStorage.removeItem('mf:'+who.dataset.user)};
const old=JSON.parse(localStorage.getItem('mf:'+who.dataset.user)||'{}');exam.value=old.exam||'';for(const r of old.rows||[])card(r,r.file);ready=true;update();show('dash');
</script>"""


# UI theme
PAGE += """<link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;700&family=Playfair+Display:wght@700&display=swap" rel="stylesheet"><style>
body{font-family:'DM Sans','Segoe UI',sans-serif;background:radial-gradient(circle at 100% 0,#f6d3de 0,transparent 40%),#FFF5F7}
h1,h2,h3{font-family:'Playfair Display',Georgia,serif}h2{font-size:28px;margin-top:0}
nav{background:linear-gradient(170deg,#42152A,#6d2040);box-shadow:4px 0 24px #42152a40}nav a{transition:.2s}nav a:hover{padding-left:18px}nav a.on{background:#fff;color:#42152A;font-weight:700}
.hero{display:flex;justify-content:space-between;align-items:center;gap:16px;background:linear-gradient(120deg,#42152A,#922E50);color:#fff;border-radius:20px;padding:26px;margin-bottom:18px;overflow:hidden}
.hero h2{margin:0 0 6px}.hero button{background:#fff;color:#922E50;margin:14px 0 0}.hero .doc{width:96px;height:124px;flex-shrink:0;transform:rotate(7deg);animation:float 3s ease-in-out infinite alternate}
.hero .doc:after{animation:big 2.4s ease-in-out infinite alternate}@keyframes big{to{top:120px}}@keyframes float{to{transform:rotate(3deg) translateY(-8px)}}
.stat{border-top:5px solid #922E50;transition:transform .2s;animation:in .5s backwards}.stat:hover{transform:translateY(-6px)}
.stat:nth-child(2){border-color:#c58a00;animation-delay:.08s}.stat:nth-child(3){border-color:#23845a;animation-delay:.16s}.stat:nth-child(4){border-color:#c8173f;animation-delay:.24s}
.row i{background:linear-gradient(90deg,#922E50,#e0708f);animation:grow .9s}@keyframes grow{from{width:0}}
.duo{display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:16px}
.ring{width:150px;height:150px;border-radius:50%;margin:auto;display:grid;place-items:center;background:conic-gradient(#23845a calc(var(--p)*1%),#f0d5dc 0)}
.ring span{width:112px;height:112px;border-radius:50%;background:#fff;display:grid;place-items:center;font:700 26px 'DM Sans',sans-serif}
.drop{transition:.2s;font-size:17px}.drop:hover{border-color:#922E50;background:#fdeaf0;transform:scale(1.01)}
.card{border-left:6px solid #922E50}input:focus,select:focus{outline:3px solid #e7a6b880;border-color:#922E50}tbody tr:hover{background:#fdeaf0}
#body:empty:after{content:'No booklets yet. Scan one to see it here.';display:table-cell;padding:20px;color:#922E50}
@media(prefers-reduced-motion:reduce){*,*:after{animation:none!important;transition:none!important}}
</style><script>
(()=>{dash.querySelector('h2').outerHTML='<div class="hero"><div><h2>Welcome to MarkFlow</h2>From answer booklet to mark report in three steps: scan, check, download.<br><button type="button" id="go">📷 Scan booklets</button></div><div class="doc" aria-hidden="true"></div></div>';
go.onclick=()=>show('scan');dash.querySelector('.hero h2').textContent='Welcome to MarkFlow, '+who.dataset.name;
const panel=chart.parentNode,duo=document.createElement('div');duo.className='duo';panel.before(duo);
duo.innerHTML='<div class="panel"><h3>Pass rate</h3><div class="ring"><span></span></div></div>';duo.append(panel);
const ring=duo.querySelector('.ring');
const draw=()=>{const n=[...stats.querySelectorAll('b')].map(b=>Number(b.textContent)),t=n[2]+n[3],p=t?Math.round(n[2]*100/t):0;
ring.style.setProperty('--p',p);ring.firstChild.textContent=p+'%'};
new MutationObserver(draw).observe(stats,{childList:true});draw()})();
</script>"""
LOGIN += """<style>body{background:linear-gradient(135deg,#42152A,#922E50);min-height:100vh;font-family:'DM Sans','Segoe UI',sans-serif}
form.login{box-shadow:0 24px 60px #0006;border-radius:22px}form.login h1{font-size:40px}form.login button{width:100%}</style>"""


# Brand logo and footer
MARK = ('<svg class="logo" viewBox="0 0 64 64" role="img" aria-label="MarkFlow logo">'
        '<rect width="64" height="64" rx="16" fill="#fff"/>'
        '<path d="M15 10h24l10 10v34H15z" fill="#FFF5F7" stroke="#922E50" stroke-width="3" stroke-linejoin="round"/>'
        '<path d="M21 24h16M21 32h22" stroke="#E7A6B8" stroke-width="3" stroke-linecap="round"/>'
        '<path d="M21 44l7 7 16-17" fill="none" stroke="#c8173f" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/></svg>')
PAGE = PAGE.replace("<h1>MarkFlow</h1>", '<div class="brand">' + MARK + "<h1>MarkFlow</h1></div>", 1)
PAGE = PAGE.replace("</nav>", "<footer>Kanishka | CSE |<br>Kings College of Engineering</footer></nav>", 1)
LOGIN = LOGIN.replace("<h1>MarkFlow</h1>", MARK + "<h1>MarkFlow</h1>", 1)
PAGE += """<style>.brand{display:flex;align-items:center;gap:10px;margin-bottom:16px}.brand h1{font-size:25px}.logo{width:42px;height:42px;flex-shrink:0}
nav footer{margin-top:auto;padding:12px 4px 0;border-top:1px solid #ffffff30;font-size:12px;line-height:1.7;text-align:center;color:#f3d3dc}
@media(max-width:700px){.brand{margin:0 8px 0 0}.brand h1{display:none}nav footer{width:100%;margin:4px 0 0}nav footer br{display:none}}</style>"""
LOGIN += """<style>form.login .logo{width:72px;height:72px;filter:drop-shadow(0 6px 12px #42152a40)}form.login h1{margin:8px 0 0}</style>"""


# Register page, made from the login page
REGISTER = LOGIN.replace("Staff login", "Create staff account").replace("<button>Login</button></form>",
    '<input name="email" type="email" placeholder="Email ID" required>'
    '<input name="again" type="password" placeholder="Type password again" required>'
    '<input name="name" placeholder="Your name (shown on dashboard)" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<input name="code" type="password" placeholder="College code" required>'
    '<button>Register</button><p><a href="/login">Already registered? Login</a></p></form>')
REGISTER = REGISTER.replace('placeholder="Username or email"', 'placeholder="Username"')
LOGIN = LOGIN.replace("<button>Login</button></form>",
    '<button>Login</button><p><a href="/forgot">Forgot password?</a></p><p><a href="/register">New staff? Register here</a></p></form>')


# Forgot password: a signed link that works for 30 minutes
def form_page(title, fields):
    html = ('<form method="post" class="login">' + MARK + "<h1>MarkFlow</h1><p>" + title +
            '</p><p class="warn">{{ error }}</p>' + fields + '<p><a href="/login">Back to login</a></p></form>')
    return re.sub(r"<form.*</form>", lambda m: html, LOGIN, flags=re.S)


def send_mail(to, link):
    key, sender = os.getenv("BREVO_API_KEY"), os.getenv("MAIL_FROM")
    if not (key and sender):
        if not os.getenv("RENDER"):   # laptop testing: show the link in the terminal
            print("RESET LINK:", link)
        return
    body = {"sender": {"email": sender, "name": "MarkFlow"}, "to": [{"email": to}],
            "subject": "Reset your MarkFlow password",
            "textContent": "Open this link within 30 minutes to set a new password:\n" + link}
    req = urllib.request.Request("https://api.brevo.com/v3/smtp/email", json.dumps(body).encode(),
                                 {"api-key": key, "content-type": "application/json"})
    urllib.request.urlopen(req, timeout=20)


@app.route("/forgot", methods=["GET", "POST"])
def forgot():
    message = ""
    if request.method == "POST":
        email = request.form["email"].strip().lower()
        row = query("SELECT username, password FROM staff_accounts WHERE email=?", (email,))
        if row:
            token = URLSafeTimedSerializer(app.secret_key).dumps([row[0], row[1][-12:]])
            base = os.getenv("RENDER_EXTERNAL_URL") or request.url_root.rstrip("/")
            try:
                send_mail(email, base + "/reset/" + token)
            except Exception:
                app.logger.exception("Mail failed")
        message = "If that email is registered, a reset link has been sent. Check spam too."
    return render_template_string(form_page("Forgot password",
        '<input name="email" type="email" placeholder="Your email ID" required><button>Send reset link</button>'), error=message)


@app.route("/reset/<token>", methods=["GET", "POST"])
def reset(token):
    page = form_page("Set a new password",
        '<input name="password" type="password" placeholder="New password" required>'
        '<input name="again" type="password" placeholder="Type it again" required><button>Save password</button>')
    try:
        user, old = URLSafeTimedSerializer(app.secret_key).loads(token, max_age=1800)
    except BadData:
        user, old = "", ""
    row = query("SELECT name, password FROM staff_accounts WHERE username=?", (user,))
    if not row or row[1][-12:] != old:   # used or expired link
        return render_template_string(form_page("Link expired", '<p><a href="/forgot">Get a new link</a></p>'))
    error = ""
    if request.method == "POST":
        new = request.form["password"]
        if len(new) < 8 or new != request.form["again"]:
            error = "Passwords must match and have 8+ characters."
        else:
            query("UPDATE staff_accounts SET password=? WHERE username=?", (generate_password_hash(new), user))
            return sign_in(user, row[0])
    return render_template_string(page, error=error)


# Examiner desk: landing page and special features
WELCOME = STYLE + """<style>body{background:#FFF5F7 repeating-linear-gradient(transparent 0 33px,#f1d3dc 33px 34px);font-family:'Segoe UI',system-ui}
.desk{max-width:900px;margin:auto;padding:40px 24px 40px 60px;border-left:3px solid #c8173f;min-height:100vh;box-sizing:border-box}
.desk h1{font-size:clamp(34px,7vw,62px);line-height:1.1}.desk h1 em{color:#c8173f;font-family:'Segoe Print',cursive}
.go{text-decoration:none;font-size:18px}ol{list-style:none;padding:0;counter-reset:q}
ol li{counter-increment:q;background:#fff;margin:14px 0;padding:16px;border-radius:4px;box-shadow:3px 4px 0 #E7A6B8;animation:in .6s backwards}
ol li:before{content:"Q" counter(q) ". ";font-weight:700;color:#c8173f}li:nth-child(2){animation-delay:.2s;transform:rotate(-.6deg)}li:nth-child(3){animation-delay:.4s}</style>
<div class="desk"><p><b>MarkFlow</b> · Kings College of Engineering</p><h1>Red pen done?<br><em>We do the typing.</em></h1>
<p>Photograph the booklet front pages. Check what was read. Take the report.</p><a class="b go" href="/login">Open my desk →</a>
<ol><li>Scan a whole bundle of booklets in one go.</li><li>Hear each total read aloud while you hold the paper.</li><li>Download Word, PDF or Excel with the college logo.</li></ol></div>"""


# Landing background
WELCOME = WELCOME.replace('<div class="desk">', '<div class="desk"><div class="sheet" aria-hidden="true"><i></i><i></i><i></i><i></i><i></i><b>41</b></div>', 1)
WELCOME += """<style>body{background:radial-gradient(circle at 85% 15%,#c8173f66,transparent 40%),radial-gradient(circle at 0 100%,#f2a65a40,transparent 45%),linear-gradient(135deg,#1f0914,#42152A 50%,#70213f);background-attachment:fixed;color:#fff}
body:before{content:"";position:fixed;inset:0;z-index:-1;background:radial-gradient(#ffffff14 1.5px,transparent 2px) 0 0/26px 26px}
.desk{border:0;padding:40px 28px;max-width:1040px;position:relative}.desk h1 em{color:#ff9db4}.go{background:#fff;color:#922E50}
ol{max-width:600px}ol li{background:#ffffff14;border:1px solid #ffffff30;border-radius:12px;box-shadow:none;backdrop-filter:blur(8px)}ol li:before{color:#ffb3c4}
.sheet{display:none;position:absolute;right:30px;top:90px;width:230px;height:300px;background:#FFF5F7;border-radius:10px;box-shadow:0 30px 60px #0008;transform:rotate(7deg);overflow:hidden;animation:hover 3.5s ease-in-out infinite alternate}
.sheet i{display:block;height:10px;margin:30px 24px 0;background:#E7A6B8;border-radius:6px}.sheet b{position:absolute;right:26px;bottom:18px;font:italic 700 58px 'Segoe Print',cursive;color:#c8173f}
.sheet:after{content:"";position:absolute;left:0;right:0;top:0;height:4px;background:#c8173f;box-shadow:0 0 22px 10px #c8173f66;animation:sweep 2.6s ease-in-out infinite alternate}
@keyframes sweep{to{top:296px}}@keyframes hover{to{transform:rotate(3deg) translateY(-14px)}}
@media(min-width:760px){.sheet{display:block}.desk h1,.desk>p{max-width:64%}.desk h1{font-size:clamp(34px,5.4vw,60px)}ol{max-width:64%}}
@media(prefers-reduced-motion:reduce){*,*:after{animation:none!important}}</style>"""


# Landing logo
WELCOME = WELCOME.replace('<p><b>MarkFlow</b> · Kings College of Engineering</p>',
    '<div class="top">' + MARK + '<span>Mark<em>Flow</em></span></div>', 1)
WELCOME += """<style>.top{display:flex;align-items:center;gap:14px;font:700 32px Georgia,serif;margin-bottom:22px}
.top em{font-style:normal;color:#ff9db4}.top .logo{width:60px;height:60px;filter:drop-shadow(0 8px 18px #0007);transform:rotate(-6deg);transition:transform .3s}
.top:hover .logo{transform:rotate(6deg) scale(1.1)}</style>"""


@app.get("/welcome")
def welcome():
    return render_template_string(WELCOME)


PAGE += """<style>.card{position:relative;border-radius:4px;box-shadow:4px 5px 0 #E7A6B8}
.stamp{position:absolute;right:14px;top:8px;transform:rotate(-12deg);border:4px double;border-radius:8px;padding:2px 14px;font:900 22px Georgia,serif;color:#1f7a4d;animation:thud .35s}
.stamp.no{color:#c8173f}@keyframes thud{from{transform:rotate(-12deg) scale(2.5);opacity:0}}
.shot{grid-column:1/-1;max-height:130px;max-width:100%;cursor:zoom-in;border-radius:6px}.shot.big{max-height:none;cursor:zoom-out}
.podium{display:flex;align-items:flex-end;justify-content:center;gap:10px;text-align:center}.podium div{width:90px;background:#922E50;color:#fff;border-radius:8px 8px 0 0;padding:8px}
body.dark{background:#0d0d0f;color:#eef5ef}body.dark nav,body.dark .hero{background:#000000}
body.dark .stat,body.dark .panel,body.dark .card,body.dark .drop,body.dark .ring span{background:#1a1a1e;color:#eef5ef;box-shadow:none}
body.dark .stat b{color:#ffd9a0}body.dark input,body.dark select{background:#121215;color:#fff;border-color:#3a3a42}body.dark{background:radial-gradient(circle at 70% -10%,#c8173f40,transparent 50%),#0b0b0d}
body.dark td{color:#f2f2f2}body.dark h2{text-shadow:0 0 18px #ff2e63aa}body.dark nav{box-shadow:1px 0 0 #c8173f,6px 0 30px #c8173f30}
body.dark .stat,body.dark .panel,body.dark .card{border:1px solid #c8173f55;box-shadow:0 0 22px #c8173f22}body.dark .card{border-left:6px solid #ff2e63}body.dark tbody tr:hover{background:#2a2a31}</style><script>
(()=>{const shots={};files.addEventListener('change',()=>{for(const f of files.files)shots[f.name]=URL.createObjectURL(f)});
const el=(tag,text)=>{const e=document.createElement(tag);if(text)e.textContent=text;return e};
const extra=el('div');extra.className='duo';extra.innerHTML='<div class="panel"><h3>🏆 Top three</h3><div class="podium" id="top3"></div></div><div class="panel"><h3>🔎 Check these</h3><div id="look"></div><button type="button" id="copy">Copy summary</button></div>';
dash.append(extra);
const theme=el('a','🌙 Night Valuation');bye.before(theme);
const dark=on=>{document.body.classList.toggle('dark',on);localStorage.setItem('mf-dark',on?1:'');theme.textContent=on?'☀️ Day Valuation':'🌙 Night Valuation'};
theme.onclick=()=>dark(!document.body.classList.contains('dark'));dark(!!localStorage.getItem('mf-dark'));
const failed=r=>Number(r.total_marks)<(Number(r.max_marks)||50)/2;
function refresh(){for(const c of cards.children){const v=k=>c.querySelector('[data-k='+k+']').value;
if(!c.dataset.done){c.dataset.done=1;const say=el('button','🔊 Read aloud');say.type='button';
say.onclick=()=>{speechSynthesis.cancel();speechSynthesis.speak(new SpeechSynthesisUtterance('Roll number '+v('roll_number').split('').join(' ')+'. Total '+v('total_marks')))};
c.lastElementChild.append(say);if(shots[c.dataset.file]){const i=el('img');i.className='shot';i.alt='Booklet photo';i.src=shots[c.dataset.file];i.onclick=()=>i.classList.toggle('big');c.firstChild.after(i)}
const st=el('div');st.className='stamp';c.append(st)}
const st=c.querySelector('.stamp'),t=v('total_marks'),no=failed({total_marks:t,max_marks:v('max_marks')});st.hidden=t==='';st.textContent=no?'FAIL':'PASS';st.classList.toggle('no',no)}
const rows=data().filter(r=>r.total_marks!==''&&!isNaN(r.total_marks));
top3.replaceChildren(...[...rows].sort((a,b)=>b.total_marks-a.total_marks).slice(0,3).map((r,i)=>{const d=el('div',['🥇','🥈','🥉'][i]+' '+(r.student_name||r.roll_number)+' · '+r.total_marks);d.style.height=(100-i*22)+'px';return d}));
const odd=[...cards.children].filter(c=>c.querySelector('.warn').textContent||c.querySelector('.stamp.no:not([hidden])'));
look.replaceChildren(...(odd.length?odd.map(c=>el('p',c.querySelector('[data-k=roll_number]').value+': '+(c.querySelector('.warn').textContent||'below pass mark'))):[el('p','Nothing to check.')]))}
copy.onclick=()=>{const r=data();navigator.clipboard.writeText('MarkFlow: '+(exam.value||'Test')+', '+r.length+' sheets, '+r.filter(failed).length+' below pass mark').then(()=>copy.textContent='Copied ✓')};
new MutationObserver(refresh).observe(cards,{childList:true});cards.addEventListener('input',refresh);refresh()})();
</script>"""


@app.before_request
def need_login():
    if request.path.startswith("/brand/"):   # logo is public
        return None
    if SIMPLE and request.path.split("/")[1] in ("register", "forgot", "reset"):
        return redirect("/login")
    if request.path.split("/")[1] not in ("login", "register", "forgot", "reset") and not session.get("user") and request.path != "/welcome":
        return redirect("/welcome" if request.path == "/" else "/login")


# Staff accounts: online database if DATABASE_URL is set, else a local file
DB_URL = os.getenv("DATABASE_URL")
CODE = os.getenv("STAFF_CODE") or PASSWORD
SIMPLE = bool(os.getenv("RENDER")) and not DB_URL   # online without a database: one staff login


def query(sql, args=(), many=False):
    if DB_URL:
        import psycopg
        con, mark = psycopg.connect(DB_URL), "%s"
    else:
        con, mark = sqlite3.connect(Path(__file__).with_name("staff.db")), "?"
    try:
        with con:
            cur = con.cursor()
            cur.execute("CREATE TABLE IF NOT EXISTS staff_accounts (username TEXT PRIMARY KEY, name TEXT, email TEXT UNIQUE, password TEXT)")
            cur.execute(sql.replace("?", mark), args)
            return (cur.fetchall() if many else cur.fetchone()) if sql.startswith("SELECT") else None
    finally:
        con.close()


def sign_in(username, name):
    session.clear()
    session.update(ok=True, user=username, name=name)
    return redirect('/admin' if is_admin() else "/")


@app.route("/login", methods=["GET", "POST"])
def login():
    error = ""
    if request.method == "POST":
        user = request.form["user"].strip().lower()
        if SIMPLE:
            if user == USER and hmac.compare_digest(request.form["password"].encode(), PASSWORD.encode()):
                return sign_in(USER, "Staff")
            return render_template_string(LOGIN, error="Wrong username or password.")
        row = query("SELECT name, password, username FROM staff_accounts WHERE username=? OR email=?", (user, user))
        if row and check_password_hash(row[1], request.form["password"]):
            return sign_in(row[2], row[0])
        error = "Wrong username or password."
    return render_template_string(LOGIN, error=error)


@app.route("/register", methods=["GET", "POST"])
def register():
    error = ""
    if request.method == "POST":
        f = request.form
        user, name, email = f["user"].strip().lower(), f["name"].strip(), f["email"].strip().lower()
        if not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not hmac.compare_digest(f["code"].encode(), CODE.encode()):
            error = "Wrong college code."
        elif not name or len(user) < 3 or "@" in user or "@" not in email:
            error = "Enter name, a username of 3+ letters (no @) and a correct email."
        elif len(f["password"]) < 8 or f["password"] != f["again"]:
            error = "Passwords must match and have 8+ characters."
        elif query("SELECT 1 FROM staff_accounts WHERE username=? OR email=?", (user, email)):
            error = "That username or email is already used."
        else:
            query("INSERT INTO staff_accounts VALUES (?,?,?,?)", (user, name, email, generate_password_hash(f["password"])))
            return sign_in(user, name)
    return render_template_string(REGISTER, error=error)


if SIMPLE:   # hide the register and forgot links
    LOGIN = re.sub(r'<p><a href="/(forgot|register)">.*?</a></p>', "", LOGIN)


@app.get("/logout")
def logout():
    session.clear()
    return redirect("/login")


@app.get("/")
def home():
    return render_template_string(PAGE, user=session["user"], name=session["name"])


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


# Brand picture (stored inside this file, so only web.py needs to be uploaded)
BRAND = {"full.jpg": "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAUEBAQEAwUEBAQGBQUGCA0ICAcHCBALDAkNExAUExIQEhIUFx0ZFBYcFhISGiMaHB4fISEhFBkkJyQgJh0gISD/2wBDAQUGBggHCA8ICA8gFRIVICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICD/wAARCAHgAtADASIAAhEBAxEB/8QAHQAAAgEFAQEAAAAAAAAAAAAAAQIAAwQFBgcICf/EAF4QAAEDAwIEAgUHBwcGCQoGAwEAAgMEBREGIQcSMUETUQgiYXGBFBUyQpGhsSNSYnKCosEWM0OSwtHSFyQ0Y4OyGFNzdYSFk9PhJSc1NkRFZHSUsyZGVFWj8JW08f/EABsBAAMBAQEBAQAAAAAAAAAAAAABAgMEBQYH/8QAOREAAgIBAgMDCgUEAwADAAAAAAECEQMEIRIxQQUTUSIyYXGBkaGx0fAGFELB4RUzUvEjYpJDcqL/2gAMAwEAAhEDEQA/API7QXENaMlQtIJB2IQaSDkHBRJLjknJTPYBhM5jmYDhjKVM5znH1iSgBUxY4MDy31T3Spi9xYGknA7IAVM1jiC4DYdUqYOcAQDgFAAKjWuccNGSgi1xactOCgCHY4PZQbnYIE5O6PtQMLmlpwRgoKFxJyTuplABLXAAkbHogiXEgAnYdEAgA8pwSBshujzHGM7IZQMLQXHYKKAkdFEATcnChBBwUAUSc9UARQgjrsgoST1KAAjg4yojk4x2QAMogFBHJHRAwobqZUQAN8oqIoAGFEVEDJuplTKCAGUygogoOUcpe6KAQcqIIhAwqZQJQygY2VEAcooGMEUoIRygobOyiGVMoKDlMEiOUxoZMClCKC0PlHKRHKChsps7JEcoLQ4KIKTKYJFJhRyghlBQ4KKUFHKY0MolypkpDsfKcFUQSnBTKTKmVMpMog7pF2VAolBKOdkDDlEFLlMPagpDhHKHZTKRZN0wKXKIQNFQFEElU8pmlBaZUBUzukzumBQWmOCna44VIpggZUyiH7JOygKC0VWnKYnCpg7I5QaIJO6dpVPKdpSGmaU1pJwBknsgQWkgjBUa4tcCNioXFxJO5Ko+IB1RcxzfpDCCZz3PxzHKAETFrg0OI2PdBMXuLQ3OwQAqYNcWkgZASpg9zWloOAeqBiota5xw0ZQTNc5hy04KAFIOUQp1OSpnHTqgAuBacEYKVFzi45KiACWkAEjAKCLnkgAnYdEvVADYOM42S90wccFudkEDIAT0CiIJHRDKAJ7Aocg4woCiTk5JQAESCOqCJJPUoAHZTtlRTO2EARTBPRRHOOiAB3U3KiiBhRSooAKCmfNHCBgRCPKphBRCdkMqYUwgRAj0QUQBMqIKEoHYyiCiACplBRA7GCKUIk7IKTGBUSjKbKY0wjqilyiCgpMbKZIiCgpMfKISJh0QWmMiEqIQWhwjlJujlBSY2VEFEFWNlHOyVQFAWME2UuVEFWNlEFISiEDTKmVMpMpgkVYwcjlKiEFJjI5S90cIKscEqZKUJggpMbKOcJVEFWNlOCk7IgoLTHzumHmkBTApFIqZUBSBNlBaY+UQVTyiEFWVMo53SZUQVZV6ogqmCnCRSZpmCTgDJUIIOD1Ra4tORsQo5xc4lx3Ko+MBhFzS3YjCiL3uecuOcIGKjg4zg480O6cvcYww9AgBMpg0kEgbBLlMHua0tB2KAAoATsBkoJ2uLTlvVAC98I4QO5yeqIODkIAhBBwQgi5xc7J6oIGQg9SFAExcSACeiVABxtnGyCPMQMdilCACAT0URDiOiXqECCFDt1UG24UJJOUARA5CihJPVAER3x7EEcnGEARRAFHOEDAioogCBMlTDdA0QDdOBlRoyrmOIuPRBtCFlFrPYj4aycVDI8eq0lVfm2X8wpWd0dJNrZGG8M+SUsWZdb5R9Qq1lpHsBy1MiemlHmjHEYSkKu9mFSIQcco0IphMQgggCiKCBBUQUQMZRDKiB2MilRQUHKYbpEyZSYQigiEFIYJwErRlV2Rk9AkbQjYgCPKVciB3kmFO7yQdCxSLXlUwrk07h2VJzCEA8bRSRUPVBMzCogplADIgpAmQOwpgUoR6oKsPVMDhKFO6Bpj5UCUIpFWPlEFICigpMqZUBSjoogqyplQFLlEILTKmVAlTA5QWhgiEnuTAlBSHyjlJlFIpDhEFIiCgpFTKKVTPtQUOM5R5koyjhBVmogEnAGVCCDg9UWuLXcwO4Uc4ucXHqUz5AChaR1GEQUz3ukOXHogBFCDjONkE/O4tDCdggBMI8pI2HRTKZrnNBAOxQApCgBPTdFFri05CAFRwgTkog79UADBB3CiLnFxyUEDCQfggmLiQAeyVAAweqnRNzHGB0QQIHVQogkdFOyAApjCPRQnO6AApgoJ+YkboAXCnbKKGTjCAIoB5KIg4QAEVFMoGRMEidqCkV4xus5aqN1VUxwsZzPe4NaPMk4AWFiG623SRH8oLcD/+pi/3wkz19DBSyJM9byaV4Q8FNK27+WVoZfb5WMy8OhEziQBzcjXENYwE4ydz+GHHFz0fm5LuGZ//AMdT/wCNYn0sXlusbCO3yB//AN5y8wTVJyQCka4oxngjmyyk5S385pc+iR6xk4w+j0dncMif+raf/GtJ4l8S+DV90HXWnSegfmu7zGPwas0UMfhgPBd6zXEjLQR8V55dUHuVRkmJ7pmMnji7Tf8A6b/cWYgnZWxCuIIairqoqWmidNPM9sccbBkvcTgADzJIC9r6B9GPRdosNPLrWiN9vcjQ6eN0zm08Dj9RjWEc2OhcTuegAUykonnZciTPDxBUx7F76u/o08J7oHfJrNV2eQ/XoKx4A/ZfzBc2vfofZLn6b1sB+bFcqT+3Gf7KSyIx7xdTydhDC7RevRn4s2jmdTWelvUTfrW6rY8n9h/K77lzO86T1Np2V0d+09crW4HH+d0r4x9pGD9qq0NSi+TMFhTCqAZ3G49iHKmVQmNlE2FMJhQMKI4KmEDAEwQwogaGTBKDlMEy0VY+q65wf0hoLVdXdI9caqGn46aON1O4zRx+K4uIcPXBzgAdPNchacK6hmczoUmdeJ9Lo9bDg7wDJ9Xiw3/62m/wqp/kc4DdRxWb/wDW03+FeUmVj8Y5iq7KxwP0lNHoRTf/AMsvdH6HqqP0feF+o4Z6PR/EhtXcmML2s8WGcfFrMOx7R0XmrV+lLlpHUtbYLvCIqykfyvDTlrhjIc09wQQQfatn4U11RDxZ0tNTzOjk+coWczTvyueGuHuIJC3j0oWsHF1+GgH5vp8nz2chD4ZLL3cpcScW1aSappdPWed5GgFUT1VxMPWKoFUcE1TAEUqKZAcqJc7ohArGCOUqIQVY4KhSooKsYIlKESgpBymBSBFIdlTKIVMJwUFphCYJQUwQWgogoKIKHyiCkBRQUmPlNlIjugux0wSApgUikxs7IjqlRQVZUam6qmCnCCkzUQMnAGVMEHdMxxY4OHUKPcXuLndSmfJgChBHUIhF73PxzdkAIpg4zhRPzksDOwQAmEcbdFEQ9wBA6FACo4J6boJmvLTkIAXCiJ3OVASCgAEeaiLnFzslBABxsgmLiQAeyUoAmO6iPMcEJcoAON0EQSOiCBEUUGyhOSgAIjZBNnPVAAyoopnbCAIoooNkARFBFAyJgl6pggpFxEd1tOlXf/iK277fKYv98LU2EBZux1bKO70dTK4iOKeOR2Bk4DgT9wSZ6eknwzTPTPpcv5dX2Af/AAEn/wB4ryvM7ddv9IPibpriJf7RW6bfUuhpaV8UnyiHwyHGQuGBk52XCXuyhEqTjghB80hHOS8yUndDumcjkdl9G7S38peNNvqpoueksjHXKXI25m+rEP67gf2SvfeAvPfop6VFp4Z1mpp4sVN9qT4biN/Aiy1v2vMh+AXoPZcuR2zjk+KTYUEd8qYOM4OyzEIR8UHPc6MxOPPGRgsd6zT8DsiUpTHSfM0y+cLuHGoS5940RaJpHdZYoPk8h/aj5Sua3r0WuG1w5nWqtvNkkPQMmbUxj4PHN+8u9EKk4JqTRSVcjyDevRK1HAHP09q21XJo6R1bH0jz8fWb94XOL1wI4r2IPfU6MraqFv8AS0BbVNI8/wAmSfuXv942VseZjsxuLD5tOFayM0XF4nzHrKCst9Qae4Us1HM3Yx1Ebo3D4OAKt+VfTWvDLhAYLnT09xhOxjrIGTtP9YFc/vPCThXeuZ1ZoWkpZHf0ttlfSOHwaeX7lSymi4vA8EYUwvWl49GXRFTzOsuqbtanHoysgZVMHxbyuXPLt6NOtaUudZbtZL2z6rY6k08h/ZkAH7y0WSLHfijhuEy2+9cMuIGncuvGj7rTRjrK2nMsf9dmR961MtLXlhGHDYtPUfBUmnyKVMAThyXCO6ZqtioHlVo3klWw6Ko04KDaEmmdH4Uu/wDOrpXP/wC6U/8A9wLofpRH/wA8D/8Am+n/AAcuX8L62npuKWl56ueOCCO507pJZHBrWNEgySTsB7Vv/pLXe2XTi06ptNwpq+A0EDTLTStkZkc2RlpIypO3j/5Yv/q/mjhkp3VuVVkdklUSVRxze5FEAnaD5ZTMgAZTBpXUtEcK62810DLrSzOnnAdFb2Hkdy/nzO/o2+zqfYvVOn+AGg7fZyNRWWirJJG/zbI+RrPcfpH3krklqYqXCtzbJGOGKlldN8l1PAuMKLvXGfhRpnT9ZJV6KlkjZFEZp7fLL4vK0H1nMcd9huWnO2SDthcE7rXFljljxRE4uKTa5hRS5yVCthDApkgTIKRO+UwKVEFAxkQdkMqAoKTHBTApMogoKTHyFAd0qIGEFplQI43SgpkFoYKE+SVFIpMZEHCARwkWOCm7KmNk2UFIcJgVTCYIKTNXx5IEJgS1wcOoQcS5xJ7pnyoESMdkBsne8vwT2HZACKEbZUTF5LAzsEAKoomDiGlo6FACIqItJachACoqHc5UBxuOqAJhBMXFxyUEABBOXHAHklQBOyCYO2I7IIACigOOiCBEU7qDqid0ABHCCJdnCBAUUR3QMiIGUF0XSPDSe5Ufz/qmrFi0/GA90s3qyTD9AHoD5kb9gUro2xYZ5ZcMFZz5kUkhIiifIR1DGl2PsVwy2XGT+bt1U/8AVgef4LrNdxNjskbbToC1U1ttkOwmmh5pJz+cQT+OT7uisDxe144YF0hZ+rTM/uU2z0PyeJbOe/oW3zXyOfs05qCQZjsVxeP0aSQ/wVzFo/Vsu8el7s7/AKHJ/ct0/wAq2v3H/wBYpGfqxRj+ylPErXUoIdqasGfzeQfg1PcpaTF/k/d/JrDNA62duNKXX40zh+KuWcPtdZwNLXEe+MD8Ssw7W2sJv53UtwcP+Wx+CDdTahf9O+3B3vqH/wB6Vs6seixPq/gWLeGev3jmOmqlo/SfGPxckPDLXBODZS39aeMf2ll2Xi7S/TulY73zvP8AFXMVTUnL5auXAGS58pwB5kkotnfj7MwS5uXvX0Nbk4aaviaXTUUEYH51Uz+BWIk0zdYr9RWTkikr617IoY4pA88z3BrQcdNyFmL1rAs5qa0SF7ujql24H6gP4lb56MumJdS8aIbxVtM1PY4nV8j3780p9SLJ8+Yl37CG6Vs8TXrR4lwae2/G1Xy3Pb2nbFS6Y0ta9O0QAgttLHStI+tytwXfE5PxWVS5RGT0XKeLVFtcbjRWi11V0uNSymo6SJ000z9gxjRkkrzDZNafy2466Q1Z8+Bs1ZcaihgsrJTzUVE2F3I6Vv58jyXHqOnw9JX+wWbU9nfZ79R/LKCR7HvgMjmB5actzykZGR0OxWL1Bou2X3UGm73G4W+rsFYKqIwQMxMOXl8NxwDy48uiqLSNYSUbtGg0XE6ti49X3T1xmaNL01PNBTv5G/6XTwsmmAf1Pql2x8gqlr4xXWssOmmN0ZNdtS36lluMdut0zYmx0rXkNe50p6kDOAsTqrgldq3hebJarvDU6kN4nuj69+acTePzMlb3x+TLRjO/L7VZcQrFX02bLFoa8zVFmpIY9K33T+TIx4jDSyc83qDmG4xjGT7VWz5G1Y5Ol9/7Omaa4k6f1NJZqaBlZR113p5qiGmqYS1zRC4tla49AQQfYVn6O92a6WynudtulLV0dS90cM8co5ZHNJBDSepBBGB5Lg+sI9aXfidonTuA3UVy0y6irqyLYUniSAVMwxtkMa8DHdwx2Wv8PWmTSEmoa6N7dPcOKatfRxy7iouD5JHNf5Hw2GMD9IhLhDulXEeo3NcW5LSB7QrZwXCeHlLJpvR4v90pNYWistFrfcKg1ldzW+4kscRhnMfMHl9XoMqjoPiJqypvGjaKt1Ra9VDUET3VlLBA1lTbOVnNzPcw4IHQ8wB6+9S4l9296O5yNyrWRgwsDqvWQ0/W2q1UlnqbzervI9lHQU8jIy8MbzPc579mgD7VZ2/X9orbPQ11dT1dpmq7kbQKOoiLpGVQ6sPLkEfpDZKnzGoszU7OqxNSwHORlZGpuNubXzW811P8shjE0kHiDnYwnAcR2aT3VrUMPJzEHlPQ9ikaxMLJWVtJn5JVzQH/AFbyFrN5+R3bIv8AZbXeR51lIxz/AOuAHfetnqmbHZa/XRA52VI1ST5o5xcuEujNVz/JNMl2l73JtBDNM6aiqX9mZPrxE9vpD2LhmotM3vSl7nsuoLdLQV0J9aOQdR2c09HNPYjZelKxnhuL25aRuCOoPmunah0nZuL3De2z3yLlrJIMx1sbR4tPM0lry3zBLclp2OexwVqp1zM5rgarkzwL0QBwVtWttDXzQmoH2m9QAZBfBUMz4dSzP02H8R1B2K1Q7FbJ2HpRWbIR3RMpxhW+VMpj7x1RULspCVFEyGxmjJAHU7YW2WP5Vpu6RVMFHSVl4xmKOoYZG0h/OIyBz4888vvVKgtr7cYAyLxr7VY8CDH+itPR7v0yNwD9EblX8scVjp3xxTCaofvNP153eQ9n49VLSezO2OPu1cufy/n5evl0rS3HbUOhao/K7DZbxBI8SVHJG+nqHH9GTmcD7i3GV3g8Z9P6o0HJqPS9WZXNAZUUk2GT0bz2e3v3IcNjj2ELwXcrm97nNySXdT5KrpK+VFj1A2sjLnUr2+HVwtP87Dn1h7x9IHsQCuPPpoyhUFTPNeaH5lTlv49Tuoqai/6mNzkk5qSmEklQ9x2LeR3N8MLgTeg8uy7Fr2uh0npgaboZ2vq7o0ukew/RpubI9xecfAELjnUpaODUeLxPZ1so8Sgua5+2h1MoILvPPHCKUI5QNMZEYS5RygpBRCCgQVYyYJUUFIcFMEgRygtMdEFJlMEFpjZCYJMogpFJjhHICXKiC7HBTJAU4SKTGCbZICmBQUmawoR2TNJa4OHZRzi5xcepTPmBEVO6Z7y/GcbIELhTHdQJi8lgZ2CBid0UEwcQ0t23QIVFDKZri05CAFU7KE5OVO6AJ0QRJ5jkoIAiiJOQAggCbqFNzbYSoACCOcHZBAgqKIE5QBFFFOqACry2224Xe4RW+2UktXVSnDIom5J9vsHtOwWw6O0BedYTulgDaK1xH8vcJxiNgHUD84/cO5C3Sv1pp/RFtlsHDmES1Lxy1N6lAc+Q/oefs+qOwPVTfRHbh03Eu8yOo/F+r68ipSac0pw0p47hqx0d71GQJILZEQ6OA9i7PX3nbyB6rS9S6uvWq7j8qulTljSfCp49o4h7B5+07rATVM9TUSVFTM+aaRxc+SRxc5x8yT1KTKFHqzqeVcPd41Ufn6/ErApgVRDlUBTFFldpVZhVs0quwoOmDLphV3EN1axAqxrL5HATDR4lk7v6tb/f+CR1PNDDHiyOjOy1lNQtYZn+u8gMjG7nE7bD+Kwmpa+d9xfQCUiCINywbAuxkk+ax1pL6zUNM+oeZHGQOcXHPTdUbnP8pu1XN2fK7HuzgfgmcGp10sunbWybr2Jb370UOvde4fRU0x8z8KqnUE0fLUX2rc9rsb+DFljPgXeIV4lt1FU3O50tto2F9TVysgiaO73ODW/eQvqHp+y0um9M2vT9E0CnttNHSsx35GgE/E5PxWWR7UeG3bMtlW1dRQ3CkdSzvmYxxB5oZTG4EHbcKvlHK5yk3F2jAix3Wndmg1RWBo6R1kbahv2nBUdNq6l60dsuTB3ildA8/B2Qs7lAlOzf8w356T9n7qn8TX3anfTf+lNPXWi83thE7B8WE/gq1PqjTta4Miu9MHn+jld4TvsdhZnJG42VtVUVHWsLK2jgqW+UsYf+IRsVx4Zc4tep/s7+ZWa8OYJIS1wxgPZg7e8LXLho3Tdz0nWaWltsdPaKxxfLT0Z8AOcXB5PqY3LgCfNVDpKwseX0tLJQPP1qOd8X3A4+5U3Wa8U5zb9UVQA6MrIWTj7dij2lKGL9M69a+lmp1PCmmOkL3pqk1dfRSXSKOANrqj5Y2mY12SIw7BHMBynforqy6NmsHEy8Xy2No4LLdKGnhfAxvLJHNEA0OAAxyub1369lnXSavpzmSktdyaO8UroHn4OBCpP1FPCP/KGnLpSAdXsjE7PtYc/cjc1WKb81p+1fLn8DQ+KcZrLiKG66Lulzt0VN49su1ia59XSVnQg4I5G7N3xg/hqdVTa81FfuH+n7rdzbtQ2m2S3iqqZads/hyl/hxB7SQC7lwD7ST1XZotVadldytu8EUp/o5yYnfY4BX45Klolje2VvZzCHD7QnddB1LHtJV6zy9dG32v0zrq41VXFc7xertTaYpZaeLwWTiM+tyNyeUHp78lZi7Qz6F4bXi5UNiuelbxPJFboKZ9xNW0uc9p8WIAkA4Dhtv12XXr9ojS97tUdrq7TGymhqHVUbaZzoCyZ30pAWEesfNatdOGNPPaLfb6HUV0pTb675wp5qmQVjmyBoDQfE+q3GQPMlVxItSTNetNZqGu09cq60a0ivDKfZr7va3QGFzBzSB/KGuPq4A22VLSd61NqK009zu1ko6SiqoDNFUQVBJcebABjO4zuc5Wz3yy6qn4c3i0PvFNdL1VxSQxVPg/JW8jsDBAzvjm39oRoLT8z6foLW12W0lPHCMfotAP35SspO+RrVxj67LsPDEc/DmmDvqVVQ0e7mB/iuVV7Mk7LMaP4gR6Vpp7Xc6SaegfIZo3wYL4nEAO2JAcDgHqCD70GeaLlFUbvr/Rlm1rp2azXmAujOXwzMA8SnkxgPYfPzHQjYrwhrTRt50TqOazXeIcw9eGdgPJUR52e32eY6g5BXvOk4haKumGi+x0jj9StifD95Bb9613iRouycQ9HyULZ6eaaHMtFXUz2y/J5Mdy0n1HbBw+PUBOEnHmYq+Vbngg7KZV5d7VcLJeKq03SmdTVlLIY5Iz2PmD3BGCD3BBVkF1CTGG62a10bbXTwXSqg8auqP/R9I5uc74Erh5Z+iO536BW1loKeGmdfLtHz0MLuSGAnBq5R9X9UdXH4d1t1PHNQMdqG7EOvFWOaGMjHyaMjAdjscbAdgkejgx8KWR8+no9P09/LnS8JthpJjNN412qgTVTE5LM7lgPn5laXdbi5xPrZ8ldXS4l7nEvPXJJK1aomdLIT59k+RxavUVtEpucZH43JJW3aYsbKu90ts8OOd8pa+oie4t/Jk/RyPtO42WHoKeOiojdKlnO8nlp4v+Mf5+4LbSP5I6XLJHZv98jLpX/Wgpz1x5F+4H6PN5hZZG64VzZnpcPC+8yL0v0Lp7X8rZgb5cai632srqmpFQ+SQgPaMN5Rs0NHZoaBgeSx4Qx7Nk2FokkqRvbbthQRxsjhUOgBMgogAohDO6iBhRyhlTKCh8oqnzJ8oKTGCbKQeaZBSYyYJAUyC0xhuil5kQUF2PhFKEUikxgmzskBTZQWOEwIVMFMEDTNd6od0WuLXcw7KFxc4uPdB84LhA57p+6j3F5BICBC9lCoExkJYGbYCAERwgmDyAWjoUAKoFEzXcpyMIEKoodzlAHBQAUMolxccoIAmFEebIwggCdkE2dsJUAFBHOEMpADooisrYdO3jU1zbb7NRuqZju49GRj85zugH/9GUDjFyajFWzFNa572sY0uc44DQMknyAXVLJw8tenrdFqTiTUGjpj60FqYfy1QewcBuP1R8S1XzZNKcLIS2hMWoNXgYdO4fkaI+Q9v7x7lvRc3vF5ud+uMlxu1W+qqX/WedmjyaOjR7Ap3Z6UcENPvl8qXh0Xr8fV7zZdYcQrhqWNtsooW2mxQjlhoIMNBaOnPjY+4bD29VpWd0qKtKuRnPJLI+KTG5lMpAmB3QSmVAU7SqQTt6oNIsuWlO6aKCPxJn8rfvPuVjNXR0/qtAfJ5dh71YYqKyXnceY+fYJCnqlDyYbyLmruk1S0xR5ihPUA7u95/gqVPQVEzg5reVvm5XtNRsiw4jmd5lZaGPKBY9LPNLjzO2Y61U4o7xMamZsZgacZOMg9/sWIJbzO5TzDJwT39q2DUFIHUtPXNGS38jJ+LT+IWukjsgw1ce5aw1srfrv7o7V6NOmP5QcZ6Ovli56WxxOuDyRkc49SIf1nZ/ZXvUFedvRR0ybXw2r9TTR8s96qy2Mkf0MOWj7Xl/2BehsrlyO2ckN1ZV5lpuutfx6Igonu07crsa2ZlOx1LyNjbI93K1jnuP0j2AB6dlt/MAuZayodQ33iTo+nGlKuXTtruYrJq+GaJ4fJ4fLGXR8wc1rHuJJOdhkKVzNIpXvyOo+sD6wwe4UysHp6+SX6hnqXWq4W3wqmWmEdfD4T38jseIB+a7sVe3i5NtGn7jdTCZzRUstSIx9fkYXcvxxhImnyL1742cviPazmOG8zgOY+zPVR3XBG4Wg2LRVkutkpLvqmgpr/AHa4U8dRU1dazxd3tDuSIHaONucNa3Gwyck5V3pZr7Rqi+6Spp5Z7XRQ01ZRiaQyOpWzeIHQczsktBj5m5JIDsdAE6NHFLkzcCqbimwSVxXWPpD6Y0xfp7LQ2uqvk9K8xzywytiia8HBa1xB5iDscDGe5Qk3yHCEpuoqzshVNxx02Wo6B4i2DiJap6uzmWCopiBUUdQAJIs9Dts5pwcEeXZbc5JqiqadMtKqlpquMsq6eKoae0rA8fesBUaSsDyXQ0HyN/59JI6E/unC2Vw+1UXINoZJx810as6w3OnH+Yaor2AdGVTWVDfvAP3qxmGsqf6lpuTR+aX07z9uQtwe1W0jcJ2bLM35yT9hpE98uEGfnLTFygHd9OG1Df3Tn7ljptT6fld4brg2mk/MqWOhP7wC3qZu+Viq2kiqWls8LJm+UjQ4fejY0UoPmvd9s0ypZDUR+JBLHM09DG4OH3LXaylBzstnuGkbDO4uFtjhf+dATEf3SFa1NAGNDGA4AwMnJVFbdDRammcM4Cx8MdRR1bamknlpp2nIkhcWOHxC3Wag2PqrGS0BBJ5VSYHOOMc3zvbdPX2sDDdXeNRTyhoaZ2x8rmOcB3AeRlczs1pNxqZJamQ09upQJKqox9BvZo83O6ALfeJFPWXnWdn0xbmB0tPTc7gThrHSHmc5x7ANDSSrSmoaS6vbZqGUx6btR8Wrquhq5ehd7z0aOzd1tHkTixKU3OS2T978PV4/yPRRx13JqOvpWQ2ykHg22h7OI7nzAO5Pd3uWCvN3lqZpJJZS+R5yXFXl/u4kl5ImiKCJvhwxN6RsHQBaRW1Je4gHr1VoNVqOFNXuUKuoMrjg7firm0W75ZM6ad3h0sLeeWQ9GtH8SrOkpZa2qZDE0uc44AHdbXTW2S83Ol0hZ/XjDw6qmacB7u+/5rf4E9kpSSVs83T4+8l3sla6Lxfh9fQXunqWnq56jV13hLbLbAGwQdPFd0ZGPa49fIZPZYG5XWru13nudY5r6iZ/M71QWjsGgHsBgAeQWZ1ZeaOoNNYLK4fM1sy2NzdhUSdHSn39G+TR7StYCzgm/KfU78kq8hO/F+L+nRegzdFeKOINZXaeoK5ncjngf8HMcB9oK3axaf4b6sc2lgu9w01c5NmQVjmTwvd5Nfhv2Eg+9cxGyqs9bY7hW14F451zVnSb/wAGNY2aOSppII7xSsyS6kz4gHtjO/2ZXO3ROa5zHNLXNOCCMEHyK9JcFdbVl7oJtMXKV09VQxiSnmecufDkAtJ7lpIwfI+xbPrzhbadXUMtZSxx0d9aMx1IGGzH82Tzz+d1HtGyy7xp1I75aeMo8UPceQi3CVZOvt9TQ1k1JVwOgqIHmOSN4wWOBwQVj3tIK2Ts4ZwcRFMoKZVGYyiUFHKAsITAoIhBSGCOUqiChwU2UgTIKTCmakThBSKiKQFMg1QcopQd0yQxgU2UmcJmlBSNeAKOEzTynI7KOJc4k90Hz9CoYKKLnl2M42QITCOFExcSwN7IEIhuimDiGkDugKECmEUWuLTkBACKInJKmd8oEBREnJyogAYQTFxIA8kEADsgnyeXCVAgIoZUSA2zR+kG6knfPW3OC3W2B3LLK9453HGeVjfPHc7D29FvV2u9ZbLa/TeiYqSz2rpJUmpYJ6k93F2cjPn19w2XGMDO4ChAPUD7EqPT0+sx4MfCsflPm739XJ0vUbO+wTN9Z1xtzT/8yCqbrDKITO64UTYQceJ4uW58s4Wt8o8gtpdTtj4Yw1HeSskYfgWf3pl4smLLxeRVJvn4ewsXW+BpwbvRfB5P8Er6GkicWy3ema4dsOP8FhS5ZOro5qm3Ule0ghwMTjnu1M545YzUnCFtel8veM+O2t/97RuPsieqRkt7ela53uhKsfkzh1cFPk47u+5IwebJ/gl7/qXZqKMdJpD/ALP/AMVbz1RceWHIb+cdiUoph+efsVWKmaHAk83sTIbzT8nkUqem8Q8z9m/isrFE1oAa3A8kjGK7jag7dPgUORUjZnsr+CPyCowxlZGFoYwySFrI2/Se44A+Kk9vDjLiKiZWUtRQSDaojLQT2cN2n7Vz6GmqJq9tFHE41T5BC2PG5eTygfatwqNV0FEcUUTq2UfWJ5Ix/ErY+BtofrLj3ba2tp2Oho5H3Woa1uG/k/oD+uWJN0rPK7Wy4MnBHHK5Lbbw9fr+Z7j0lYIdKaMs2m4McltpI6ckfWcB67vi4uPxWdyqAfncpg7Oy4zy0q2K2UcjoFp+tH3plFTTUurKXSlphc6S43GSJr5WsDfVEZflg3653Pb223C693rUOgYLrfZPHmkqJmU9SYPANXTtdiOYs+qXDJ+9VWw+HazegSieQtLZGNka4EFrhkEHqCPJUuYhYi76ps1ilpqaumlkravPyeipYXT1E+OpbGwEkDu44A80kTVmIh01qazwC26b1RSw2eP1aenuVAamSjZ2ZHI2RnMwfVDwSBgZICzFhscdigqSaua4V9bL49ZXVGBJUPADRs3Aa1rQGtaNmj4k0Ldqu03K5G2ctZQXLkMoorjSvppXsHVzQ7Z4HctJx3ws0HJtst3W47m87SC8sJGOYdvavnTqWxXXS+o6yy3unfBVwSOBMmwkGTh7SfpNPUEea+ijifNWVZQUFe1gr6CmqwzdoqIWScvu5gcKoS4TfBmeJv0nmr0aNO3YXi66okjkgtj6X5JE9wIFQ8va48vmGhvXpl2PNemw0nYHdBoYxgYxjWMaMBrRgAeQHZTOBspk+J2GTI8kuJmi01PXawuN0qbhca6mstHWS0FLR0VQ6n8YxHlkllezD3ZfzBrQQAG5OSU4ZU6V1NaaGnudZX2a7yPpRT1sxnkpJ2xuka5kjvWLHBjwWuJwcEHqFcy2/UVjulwrNNNoa+iuMxqprdWyugMUxAD3xSta4YdgEsc3rkg7kKjRWW9V+oqbUGpZKSGSia9tDb6FzpI4HPHK+V8jgDI8t9UYaA0E9ScplL4G0FUJBlVXDLSD32VlJSNaPycsjPjlSJFOVisZW9VcPZVDpO1/6wVs8z/XiB9rSg0Rjp4wc7LGT04OdlnJBzZ9Ug+1WcrNkzRGuTUvkFZGja54DhgErY5Isrl3E/WjNOUPzZb3c93qhyxtbuWZ2zj+Hnj2qkm3SNYR4nu6XU5rql81Xqq52y08r7xd5iayYHampxsyEHsA0AvPwWLuFZR263Ms9ud/mlOcl56zyd3n+HkEwP8AJ21zUr3891rPWrJs5LQd/DB+8+ZWmXGs5iTnZdSVFZcqgttv2/nq/SW1wrC5xOdz0WH9aWQNHUlNI90j/MlZi2UsVFTPu1czmhiOI4z/AE0nZo9nmmzxUnnyV06vwRXa19noo4adpNzrRhgH0omHv7Ce3ktkrBHojS3zPA4fPt1iDqt4600Dhsz2OePsb+spYoI7NRza51LCJqqRxbQ0kg2mlx3H5rRgu9mB1ctOra6quVxnr66d09VUPMkkjurnHqVh/cl6EejKShFOOzqkvBePrl8vYUgmCQKo1bmER2q4jZuqUYyr+niLnAYSZ24YcTOocDY3t4o0hZnlNNUc+PLwz/HC9UBhcMYXEuAemXxi5annZhpb8hpye5OHSEe4Bg/aK7y1oA6Ljm7Z6svIfCeYePNiiodZU1yiYG/ONKJJMd3scWE/EBq4nK3rsvQfpB1bJtRWmhad6ah53ewySOI+4D7VwCcAOK6MfIy1EfIjJlmUqZ3VKtjyiIhBQFAhkQgogoZEJQjnCBocI5SgqIKTHymBVPJTNQUmVEeyGUMoNLHCKAKmUikxxuU4VMHHROCgtGBUKZp5SD5IOPM4k90jwRUMboovcXHJ7JiFURyiX5YG46JCoRTdFEOIBGOqYCqKIh3KchAhVETvugDhAARUJ5nZKCBEURJyAPJBAEQKOSBgJUCIooogREFEEAHfstylif8A5IKR5Bx84Tb4/wCTWm58jhdkvdRWnh1YY321sTGW1hETXjlxynfHm76R96R6vZuJZHlt/pfS+dHGsBZ+xg1Vrr7e05cwCojHu2d/Ba+AOUY8lkrBWCgv9LO84jLvDk/VdsUHFpMihmi5cns/U9v5FkYQ5U+X2LM3Wk+TV00IGzHHHu7LGFu6DtzYnCTiymGqoxpUDd1Va1MiMR2NV7CzKoMblGqr22+H1QHTu+gD0HtKR2pxxx458kXVVX09tYPFHiTEZbEDv7z5Ba1XXGruEmaiT1B9GNuzW+4fxVs+R8sjpJHl73HJcepKRB4up1s8/kraPh9QjK9c+idp0waev+qposOrJ2UMDiPqRjmfj3uc0fsryLlfRrhdp3+SXCrTtjezknjpWzVA/wBbJ+Uf97sfBZZXtRy4lcjeAUwd5KgCm5gBnPTdcx2Uc+1rw4uGrNT0l9i1R4ZogPk9uuFCysoo3AY5/DJHrHrk5PktqtkWrKe8UjLlU2motTbeG1D4I3xzPrObcsaSQ2Ll7EkrIUtwo61hko6uCpYDyl8MjZAD5ZaTurobp2U26plYEnbstPsjKaLijq01LgLrIykNMHfSdQiIAcn6Im8Xmx9YjPZbbz9libzp2y6gbD87ULZ305LoZWudHLCT1LJGEObnvg7oWwl6TEa4kjkq9K0TGA3l15p56MD6bI2HNQ/zDPC52uPQ8zR1IW4F7CctGAsDaNNWOxTzVFtoeSpnaGy1Msr55pGjo0ySFzsezOPYsxkFDBpdDWr9cb3U6gpdMadqIKSqkpzWVddNH4opYObkbyMJAdI92QObYBric7BWF0fqfSVslvz9Qz6gttGPFrqStp4WyiEfTkhfE1uHNGXcrgQQCMg4VzfaW7W7UsGqLHQtuTjS/Ia2h8RscksYfzsfE53q87XFw5XEBwd1BAWPus971ja5tPw6fuFloa1vg1tdcTGxzYT9NkUbXuLnuGW8xw1uSd9gqRolyN552Oa1zHh7HAOa4dCDuCknqIKWllqameOCCJpfJJK4Naxo6kk7Ae1I1kcUbWRt5WNAa1o7AbAfYtQ1kYay9aRtdfGH2mquLxOyT+bmmbC51PG/OxBeCQDsXNaFK3Eo2X0Ou9H1dRDBT36AvqHckLnsfHHM49Ax72hrie2Dv2Wfz2Oys7nDbau0VdBfY457dJE4VLJ92CPHrE56YG+e2MrCaHqa6r4fWCorpJJZ30bCZJfpvbvyOdnuWcpPvTLrwNjcdlQkcpLURRENkfg4z0VA1EL/AKMrT8UgSEcVReqz/NW73YGyDRFtIMq0kHVXjz5qymc1uXOcGgbknsgtGB1FX1FsslTWUtFLVzMGI448buPTJOwXneq0vrmgnqdcas07cWPn9anndA58MYP1y9uWgAbDJHcrY9S8X9QVerp6CzWOz1VBZ5HFrql73MkwfpOIIGTjGOw2XRNH+lfQVVXHbOINkFhD/UbX0DjLTjt67PpNHuJ9yqLyRtuOxWfN3UYxhu7351/Nfdnle6V/iyOIk5s782c59uVrNRMXu67L1dxl0BoTUEDr9pZ9Hb7jUR+OyejIFHWg9MgeqCd/Xbjf6Q6keV47dVSXB9E+B8c7JDG6Nww4OBwQQtsWaOVeScOojmk0nHzuRWs9sdXVXNI7w4WDnkeejWjqVknXymF0ZL8gbUUlM0sp4S8sDf0jjfJ7/iqV0kZb6f5mpXhxBBqZG/Wd+aPYPxWGC0atUzVy/LruYc+r9Ph7Pn6kZa8Xy4X2rZPXPaBEzw4YYm8scLOvK0dhnJPck5JJWOAQAyqjW7ppJKkYq5O3zC0ZVdjUrGklXkMJcRsg7MeNthhiyRst30dpK46nv1JabdEHTTu3e76MbRu57j2a0bn/AMVjrBp+tu1xpqChpZKmqqHiOOKNuXPcewXrjRGi6PQ9jNJG+Oe6VLR8tqWbjbcRMP5gPU/WO/QBYznR7mLGsEeJ83y+vq+fIztotFFYrPR2a2MIo6OPw4y4es85y57v0nOJJ9+OyyXNDGx8lTKIYI2mSWR3SNjRlzj7gCqbSR1XK+M2torZa3aQoZR8rqAHXB7T/Ns2LYfednO9zR5rmS4mRjxyzZFBe1+jq/vqcP4iai/lLq+5XgAsjqJPyTD9SMDlY34NA+9c7mOSVlK+fne45WHkdldkVSFrsicqjyWyKRSFMSkWp47ZMlEFDdQIJGymBSI7oKQ4UQCKBhCbKTOUcoKTHTA7JUUFj5Rykz2RQVY+SpkoAlEBBaGGSnB80rdimQUjCe5Agp2nlcHeSjzzOLumVJ4oihCPdF7i4gkIEJhTCKJcS0Nx0QIVDCZEOw0jA3QBTUwii08pymIUoYTHdAbHKABhBO48x3CVAgKJi7IASoERL3TZ2wlSAihRzhBMQFFFEhDwwvqJ44GDL5XBjR7ScD8V6A1nDDTn5DHvFTxspwPINaG/wXItA0HzlxDsVKRlvypsjh+iz1z/ALq6jqiV09RPIer3l32lT1PruwcdYcuX1L9zhMrTHM+PGCxxb9hVPfssheIvCvNU3HV/MPjurBUfJZYcE3HwZuNTdLNcKOmqqmu8CpETWSxiIucXDv5LEvrbIw4b8sm9uGtWDwgQg7MnaOSe7ir8ft0Zn5daT0gq2/ttKdldaCceLURHzfGCPuKwgjefYPam5Gge1BmtXl50vd9DYnVFHDC6dlVHM1ozhpw4+zBWuTzPqJ3TSHLnH7PYlISlBlqNTLMkmqQEESgg4Wbbw108dVcTtP2Mt5op6tjptv6Jnrv/AHWn7V9Gg/JLsYyc48l4/wDRXsPynV961JIzLLfStpoiR/SSnf8AcYf6y9dBy5sr3OvTx8ni8SuHZOyw+o6nTwt0do1JPCymvL/kDIZXuYKh7hnww5vQkDzCygdhY69Wa06itj7ZeqCGvo5CC6KZuRkdCO4I8xus0dKRzXhtamQcWNUhtooNPVVuoqekltNny+mkDjztnc84y/ALccoI75yuyBxHVaVHw90tTaflsdto5rTSy1MdVI+gqHxSyPYcjmkyXOHbBP2LcXyl7iSMZTY5O2WV9vlLYLQ6vnilqZHSMgp6WDHiVMzzysjbnbJPc7AAk7BYU1nEVrPlXzXYKkAcxt0FRMJcfmtmcORzve0NJ7jqpq+311RS2y6W6nNbU2evjrxSNIDqlga9j2NJ25+WQluepAHdW/8AlG0zy8lDLW1VaNm22OhmFU535nhlo5T7SQB54QhpeG5slnvFFfLNS3agc8wVDSQ2RvK9jgS1zHN7Oa4FpHmCr/JO4WuaQtlZatMxxXVrGXCpnnraiON3MyKSaV0hYD3DeYNz3IJVbVN6n0/o+83qlhE01DRS1EbCMgua0kZ9mUVuJrekZaSspYpGxTVEUcj/AKLHvDS73AnJTZ3PKML52XK4195uc10utXLWVs7ueSeZ3M5x9/b2AbBeqPR91dd77o64W26zSVXzVOyOCeUlzvDe0nkLjueUtOM9jjsFcocKs6J4HBXZ2suVncqChu1smttxpY6uknGHxSDY4OQfMEEAgjcEZCr5J6LVHapuNwrqqm0xYxcoqSV0E1ZU1QpoDK3ZzIzyudIWnYkANB2ySCs0ZJeBJNC2yoDIrldL1daJhBFDXXB8sBx0Dm7GQDyeXDzytn5gGgAYx5LBWrUDq6vntVyoJbVd6eMTPpZHtkbJETgSRSN2ezOx6EHYgZCzBcEOynfUDyDs4Aj2hWskFO7rE34bKs9yoOPdA0W7qdo+hI9vxVMtlaRmbmHkQq7nK2kd7UFopveuNcY9bVFBDHpGwSeJdrgOV/Id4mH8CfwW8a71jQ6O0vUXOpcHT4LaeLO8j+3wC8xOraylbU3+7PMl8uwLwXdaeI/gT+HxW2ON7msfJ3+/X9PT6i1uEtLaLY20Urg9zDzVMw/pZO/wC0evqDM4gnIV3cazmccFYljHzyYbuujkebqcvE+CJvWgdT1UDm6VrZibbWSYp3SbimqHbAjya44a4e49RvsHE2kpdM3C3y080b7zV0IbUcuCYXNdyhx/S5cNz5tWjwz0dhdSirom1lSHtmdC55YGAHLQSN9zjIHZYy73Wtvt5qbtcJvFqah/M49APIAdgBsAuXuqy8aOtZvy+DuW7n0/6+Pt8PDfwLPcnJ3TgIMblVmtXScMI2RrSq7GZRjiV/BTOeQAEmz0cWFy5CQwFxGy23S+lLrqK7Q2200b6mpk3DW7BoHVzidmtHcnYLPaI4a3bU7xUDFFbI3YlrZmnkB/NaOr3ewfEhekNP2m1aatHzVYqUwQvx4878GaqI7vcO3k0bD2ndYzme9h06xK2rf3z+ny5lLROi7Zoi3llK9lZdZmctTXAbAHrHFncN83dXewbLbGuGPJWkBdI9rGNLnuOA0DJJ8lpOu+J9u0lHJbrNNDXX4Za94w+GiPt7PkHl0b3ydlhvJjcJTnS3b+9/BfaM1r3XdNoe1+DTyMl1BOzmhiO4pGnpK8fnfmtPvO2M+S7xdpqyqlnnldLLI4ve97slxJyST3JKl3vlXcayaqq6mSeeVxfJJI4uc9x6kk9StenmLj1XRCFF5MsNPB44O2+b8f4XQSeXJJyrNzt0z3ZKokrZHgZJ8TGyggoqMQqII5QIIRCXumzhAxuyiXOUQUFWMiEM5RQUhgVEMkooLQQnSgnGOyPdA0MMogoAkAhQIKscHdOCqYJG4TNygtMxIUTNPK7mAzhBx5nE9MqTyBcKIovdzY2A9yAEwgUUxdlgbjogQihCOEQcNIHdAhEMJkQeXdAhFETuUucIEQoJnHJzhIgREMJycgBKmICmEc4GFEABBHKCQmBRFBAjY9Faip9LarhvFTSvqY2RyR4jIDm8zccwztkfxWzXjX9nrsupqOuaT/AMYGfwK5sglXU9DT9o59NjeLG9nvyL251rK+vdURxmNpaG4PU47qyUWSorW6eD5ZUkxU2cNP1pD5N/vTORLJqMjfNvcsYaeWdxETcgbknYN95VyKeOE9ed3mR+AV/I8BgjjYI4m9GN6e8+Z9qtH9Uzq7iOP0st3lUnKs5UXIOeaKRSEKo7ZKRlI5JIplQMJPkqgAValpZq2sgo6dpdNPI2KNo7ucQB95QRw+J7Q9Hex/MvB6lqnM5ZbtUSVriRuW55GfczPxXYA7AWJsttgsdht9lpgBDQU0dM328jQ3PxIJ+KyHMuNu2elCPDFIuA4la7qDW+ndM3G2227Vzo6y5Stip6eKMyPdk4Di0bhuSBk9/isvOah1LMKSSOOoLHCJ0jS5rX49UuA6jOMhcKm0/quk4jaWt1xtlFfK+Svdd625wTvbJVCP1WB5kaGxtZzZbG04ONhndOKstI9Bc25GemyYOON1h7Le7PfKGWss1wjroIZ30z5GAgCRhw5u4HmPtWUbzSuDGdScDKkTRVHrbDf2KGZ2OQvcR0xlaBaqar1bTy3u63W4wW+eWRtDQUNU6ma2JjywSSOZhz3uLS7GcNBAA6lXdvdcrDq2jslRcam5Wu6RTOpX1j/EnppYgHOjL+r2OYSQXesC0jJB2dD4Tc+b2pZPDkgkhlibLFI0sex4y1zSMEEeRBVMvAOFibvqW12V9PFWPmkqaoltPS0sLp55yOvIxoJIHc7AdykFWcau3o2Wyqu76i0akmt9C93N8mlpxMYx5NdzDI8sj4ldc0bpG0aI02yy2hr3M5zLLPKQZJ5CAC52NugAAGwAUotWWytusdqlgr7XXzNLoqe5Urqd0wG55CctfgbkA5A7LOk+1U5N7MuUpPZlQPc2RrskAHOy0XSN3tViscOlbxW09tu1sL43MqpBEKlnO5zZ4y4gPa4OySDkHIOCt1c44wrKppKKrjEdbRwVUYOQyeJsgB9zgUkJeBrdNcabVGv6OutUgqaCzUtRDNXRbxSyylgELHdH8oYXOIyAeUdVtjzyMJHrEDYeapM5I42xxNbGxow1jQA1o8gBsEr356oZVFF9cWk88D2+3GUnyyF/9Jg+0KOf7VQe5h+kAfeEikkVHzN+q4H3FWVTURwwSTTStjijaXOc44AA6lB0bHO9VuD7Cta1Xpe6axp4NJ2u5y001c4moNOwPMUPm452zvt1x5ZCTko7s1hG/YcA1PqCPWmr6i/1zi7T1odyUsJ6VEnYfxPs9659frxJX1ktVK7MkhyfZ7Au1cSuCGstI2KL5rhgvVnoGEv+Qc3jM7ukfGdz7S0uwvN885lfkLshKLXks4s+pVeT1Ee50smBvlZ2lZDZ6FtxqGh879qeI/WP559gVG1UkTGOraxpEEfbu93ZoWPuNXLXXCSaQ/otaOjWjoAqMof8EO+fnPl6PT9CjJLJUTvmmeXyPPM5x6kp2NUjhcd8Y96u4ocoMseOUnbEjZlXUcRyNlXgpXPcA1pJJwPauj6c4b1tdyVF2ebdTHcNc3Mrx7G9ve7HxUuVHt6bRSm9kaZarNW3OrjpKGlkqaiQ4ZHG0uc4+wBdv0jwrobfyVWqC2rqRuKCF/qN/wCUeOv6rfiey2WxWu22GkNLaKUUzXjEkhPNLL+s/wAvYMD2LYKdhdnkH0RknoGjzJ6Ae1Yyk2fR4dNHCrMlE7DI4wGsiibyRxxtDWRt8mtGwHuVaoraO3UElyudZDQUEX06md2GA+Q7ud5NAJK5lqfi5p6wMfS2csvtxGRljiKWI+143k9zdv0lw/Uesr7qquFVe7g+pczIijHqxwjyYwbNHu3PfKhQbObLqoLaJ1fW/GmatiltWkPFt9C4Fkta/wBWoqB3Ax/NMPkDzHuey41PXOeN3LHOnKoOkJW8YJHDLV0qiV5JySd1bOkJKUuyqZK0SPNnkbGLkuUuVMpmDY+UEuUeZMVhyiEqZpIQFhUQRzjogoIRS5RzugaY3dEIZz1UBQUh8FEIF2QAUEFWVOyKQE4wiCgqxxnCYJWuIBA7qILH67BHola8tOQjklA0zHYQVQHlIOAUp3JKk8wUoEJkXu5yNgECEQRRJBYG4QAiiKIOAR5oFRTURwmG26BCEIJj1Q7oExUMJ3HJylQIXoomJyAlQIiiOdkECAgUUECAoioUCAgos5pmxvvl0EbwRSw4fM4eXZo9p/vQaYsU801jgrbKlmsrJaY3a5NLaFh9RnQzu8h7FWq6qWpmL34aAOVrG7Bg7ALM6lrGvrxQwBrKekHhta3Yc2N/s6fBa68pn0E8UNPHuYdOb8X9PAoyFUHKs8hWs0rIhl27j0A7oPPySSVsV3fOwVs6TmOGb+1I5z5nZdsPIKo1m3RB5spub8nkJynOTuVMKuI9uiBjKQu7ZRwuj8EbH8+cYLMHsD4aBzq+QHyjGW/vlq50RhekPRksvKzUGpJG9fDoYnf/AMj/AOwom6QRjckj0qHefVHmVsHFHnK5TuouOf2otc4HIJ81zziJrKs01PYaC319ut89wmkdLUXJjnwxQxsySQ31t3Fo2WwaWud7ulo+WXb5nkbIQaeotE75YZmY+llw232xunW1jo2VgjYwsjiZG0kuIY0NGT1O3dVGyFnrMOCFbBxI3VOaphp4XzTysiiYC573uDWtA6kk7AJCo16lo9R6eqKmC0UtJdrRLM+eGllqfk0tI57i5zGuLXNfHzEkA4LckbjCuaG33ir1FHf7+aaCWmhfBR0NK8yMpw/HiPdIQOeRwaG7AAAHGcko0WrtM3OubR27UFBVVD/oxxzAuf8Aq/nfDKzYd5plFyME+sVqVG+np+LF6FScVlTb6X5BzdX07efxms88SEFwHm0nZbMHHOysLpabXeqdkF1oY6pkbueMvyHRu/Oa4EOafaCEIEYfiDMGacpqdjP/ACnUV9N82N+uagStPM3vhrA8uPZuc9Vt0kjHPcYzhpJx7lr9v03YbXWGto6H/PC3k+UzyyTyhv5ofI5xA9gwsuHAICjDamuVypDbrZZvBFzukroopJ2l0dOxjOeSVzRjm5RjDcjJcO2VYvtWqqel8W3atqq+tbv4FxhhNPOfzcRsa6PPQEE48irnUltr6w2+52mWIXK2SulhjncWxzse3kkicRkt5m4w7BwWg9MrH1WtaeyWyW4ahoJ7HHFjDaiWJ7pHduTkc7I9pAz2B7P1G2OEp7QVsztkuTL5Y6G500MjflcfP4JGXxuyQ5px3DgRn2K+qGx0kJluFfSUEY6uqJgMfAZXme8caro20NsGj4BZLVEC1rvpzSZJJc4nO5JJ3z17Ll9bcq641Dp7hWz1kh35p5C8/erUDrWk/wApe49jz6s0HA8xza5tbXeTXZ/iqbNRaVq38lv1dbKlx6N8QAn7yvGniYwgXguHMAfeE+A0Wnxrq/h9D20GPawzOkiMQHMZGvBa0dyT2HtWoUvBPT+tbhdNXm63ayuqXOdSVtNUGN75Nsy4OwYMYA27nKteEOlBd9N2aje2VlBPTivr8vJ8ZxkeI2bnAaGtGwx3JycYXibxYtOqbDJo7h3WvfSmR1Jca6OJ0bIYWjdkZIHNz7jmG2AfNefOcnJ8PJHFn4VLucfN/BfX9jRKLjLf7JW1mltSahOo7O2YwUGoxHyOeWnA5+7mE/W67ZyQufaz0u6pkk1O+lbRvEwbWNa0Bjw76MwA23OxxscgjqVkq2jssNpuElZGRb6ODkbGOskp2Y37dz7AVq9x1VVT6KtunDUyPpaJv5R52dUEE8gP6LBsAff2C1wwbnxw9p0SxY8cODJvW69f0+/AwNbLTSPjc/nZBEMRxN295PmSsW50ZeTDC2Jp+J+JQxLPKeVpeT5dllqK0eKQaiTl/RZ1+1eked5WWV0Y6KFz3hoBc49ABklbhaNGVtU5klW4UcR/OGXn3N7fHCylpo6akA+TwtY7u/q4/FbJ8spKCn8avqoqVmOsrsZ9w6n4BS2e1p9JCK4pmVsVitVpDX0dMDOP6eX1n/Ds34LbaZpdl/Zoy5xOA0eZJ2HxXJKziVR0jXR2ehdWSdBLUZjjHuaPWPxIWjXnVF+vx5LncJJIQctp2epE33MG3xOSp4Wzqya/FiVQ39XI7hfeKGmbEHQ0chvVY3bkpnYiaf0pO/7IPvXJdScQtSaoY6nrazwKAnIoqbLIviOrz7XErT0cqlBI8jNrcubznt4FfxDjGUOdUsoc26qjl42VS9IXJMqJkOQxJS5KmVOqZLZFEOiOUE2RRRHO2EDIEyCgKBoKigRGxygZAmS53yiCgaGwiAgXZOSplBQcIhQuJA9imUFWMOiIO6XmJbjsiEFIqAIlAPLQQOhUBygsIBz5phso1xYchTOSgpFlhKU4dyuBwg45JOMKTzhcIJkHnmOcYQIVDCZEnLA3A2QAmEExUBwCMdUCFQRUBwc4QIUoJih3QJilBM45OcJUCIgmJ7JSgQFFFExAQRQSEBRRBBIV2DTFuFo09C0sxNI3x5T+kRkD4DAXJaOITV1PCekkrGn3FwC70GtbkEer0x7E0fVfh7CnOeV81SXt/wBHH5JHTPdK4kueS458ycqg5XdfTmkuFRSuGDE8t947H7MKyc7lBc47DcoOXJabTLaqnELNt3noFjPWe8veckoySGeZ0h79B5BMAkfP5cjyy9AzQruBnM4AhW7BusjRtHOMhB04IXJI6vprgzNqPg9eeIcV6hp47WZQ6jdA5zpPDa07OBwM83l2XJamLw3luOi9f8NG49DnWoZtl1X/ALkS8nV0ZMzsjukj0ZY7jP0Ovgn+5hXN3XtPg5ZxZOEVkiczlmq2OrZNtyZDkfuhq8fW+2S3S8UdspxmWsmZA0e1zg3+K97U0MNJSQ0lOMQwRtiYB2a0Bo+4LLI+hxQxtSsuufCZr8HKt+ZDnWBtRr2oY9a/PsVw03Pbayj8Dwn2645jax+f51kjWl242LTt/C30farvoy12fTj6AXKOrlqaqvr6d4jhopHHmDGsO5aTsMYW18ygdv1TsVdC7EmVrF9poblrLTdpuTWyW2VtTVOgkGWVE8QYY2OHRwAc9/KepaD2WfEmFYXe3Ul6o20ta1+I3iWKWJ5jkhkHR7HDdrh5+0jcFCCi9vdBarxZ57feIo3UfIXcxwDBgZEjHfULcZBGMYWP0pcK25aLstwr3F1TUUcckjyMF5I+kR+kMO+KxU+lp6+MUt61NdLpbz9Kjk8KJkw/NkMbGuePMEgHvlbRGQyMNaAABgAbABDHVEr7jSWu11VyuE4gpaSJ00sh35WtGSfb7l59rfSPuXzm75v0xS/IA71RUTP8VzfMluzT7MHHtXaNYWZ+ptFXewxTCGSsp3Rxvd0D8hzc+zIAK8Z3HTl+tVzdba+zVsNU13L4Zhceb9UgYcPaFrBJ8yoRT5nsvRusLZrXTcd5t3PEQ8xT08hBdBIACWkjqMEEHuD8FsXNlcp4LaSuWl9I1c93jdTVVynbMKZ/0omNbhvMOzjknHYYyumyVAiidI/ZjGlxPsCza32Ct6RhNW6po9MWeatqpQ3kYXZ68o6DbuSdgPNeStUasuWqrw+urpXeGCfBhLsiMH8Se5/gtm4uaqmu2oBamynw6fEkwHQyEbN9zWkfElc0BW0I1uerKsC7mPNc/S/ov5LjxPapzq3JOUwKsz4itzlQ5LTy/SAyEg3W48M9NjVPEyx2mQf5qagVFU49GwRflJCfZhuPik3QpSqLb6HrmjNXoDhVbqCgDReqmkip6cFuREWRND5XDu1mS72uLW/WXEK2G1Wa3zxwUlNb6dp5pZXcsYc/GOeR5+k4438znAWf4o8X6Cy3ysbAz5xvsg8KKhB/J0UQOWtkI+sSedzRuSQNg0FebdQ1+otQVrbjfJ5JnPJMbccscfsY0bN/HzyvLhhll9EfmcunfAnkceKfyRuVbqTSdwdBpmQCopZ288le0OaG1BcQ3l5gDgDA5vMkdFz+9Wmss97lt1wjLXx7sOMB7D0cPf8AccjskhpGg5mbkeRW63yVupeG8VxG9zsbhFK/vJCcbn7j8Hea9KEVBJI65RlqcLc0uKO6rqlzXs5r2mmQBjG5LmsA7k4V4280VMOj53DszYfaf7lreHOdkkk+1OGLU8mOeS81Gbm1NcX+rSObSN84xl39Y/wwscHzTzGWeR8sjurnkkn4lUmxlXlOw8w2QbRc8jXEzsFFwitVX6ONdxP+c6ptfTTGIUgY3wnYmbH169HZXGpY+VxHTC9ZWVoPoI3kDtVv/wD9mNeU6oeuUkWk3CTfSTXwRYnZLlM7qqZKo42xiUMoKIFYVM7IKZTFYe6KVFAgoKKZ2QAQilRB2wgdhyiAUo3TB3L0QMg2TZykzlM3bcJjTCopnfdQHfZIpB6IgqOcXHKAKBj7oqFxcAD2SoKHHTKIKgceTl7KZQWh8FEINkcAQOhQHVBSKnuUCLHFp5ghndBSLUhKQqgODnGUHHmcTjCg4Sn0UTYUJyemExCoYym9iJd6objp3QAhCCYoA4GECFQTFQHBQIQoJylQIUpUztzlBAmBREnZBBIpURQKBAQRQQSBRFAoENHK6GVkrPpMcHD3g5XfYJY6qkhrITzRVDBKw+xwz/4fBef10PQeqYY42aduczYoy4mknecNY4neNx7NJ3B7Ensdg+g7E1sNPmePI6UvmjNan08+5RCsoWZq4xhzB/St8veO3n0XNqsFlNM0ghwGCD1Hmu8vhfE90cjCx7TgtIwQsFedJW+9h8js0tU4Y8djc836w7+/qg+h7Q7NeZOeHzn0++pwxrVUAWxXrRV/sTHT1NGZ6Qf+1U+ZI/j3b+0AteHs3CD4GWGeKXBkVP0lSPqsnRjL2rGM2V/TScjgUHXp2lJNnsLhqzHof60A7uqv9yNeWK+EmZ3q916B4BcStMUGnrrw/wBayMgtVzc58c8uRGC9oa9jyPoggAh3Yjtstvm4G8I553zxcT4WROOWtNXSu5R5Zzv71J68cmODyRy2lJ2nTaeyXTqqOAcHNPvuXFChqizMNuY+sd7wOVn7zh9i9WgYCXRPCfQWnJaytseuGV3ylrYXPEsDg3lOcZafaPuW6/yTsAGXamZ/Xj/vWMk2zjnm08W0m/c/oaWXY6pOfdXl7p6WhuklLSVQqoWhpEoIOcjJ6bLG8+FkW4ppNdSvzoh/tVoZURKEzFouy9AP3VDxRhAPygVF14mBuoJVh62+2e3NPy66UtPjs+UZ+zqtYruKOlaLIinqK53lBCQPtdgJ8LfI0jhyS82LOg+JlTxsANDyB5ZXF7jxnmaxxttlijb2kq5s/c3A+9aHd+LGp68ObHejTg/VoYxGP63X71fds3/KzXnbHp2pqaeggM9XURU0Q355nhg+0rV6jXOnLp8otNoukdbVFhc8Qgua1gI5jzYx37FeV57pXXCYy1tRLUPP1ppDI77St14ab326Bu8nzc8t9/M1Pgo7NLp495GTd7o5tc6x9xvNbcJD61TO+X7XEj7sK3BVAOJA9yqMO+4ytjg4rdsrhudyqgYfJey+CvBPS9s0hBqPULKLUNfeKXLGbS09PC8btb2c8jZzu24GNyeO8X+DFboGvdd7U2Sq0zUyYikd6z6Rx6RyHy/Nd36HfrHEuQYdRjyZO7XP5nGgzK3DQLtZt1I626GD/nW6QOozyMBLYyQXO5j9ADAJd2wrfS+kb3q2/U9msNEaqrlOT2bG0dXvd9Vo7n+Oy9v8O+Gtj4fWEU1G0VFznANZXubh0x/Nb+awHo34ndTJqqZvqssNPGpbyfJfucX0n6LlVGBWatvMUUr3c0jKT8tI49/Xd6o9+HFUeMk/C7Q+jJtA2KxQV1/mLJJKh7y+SiI3D3ydecjOGDAwckdAdz4zccoNGwz6X0xNHPqJ45ZpxhzaAH7jL5D6vU74C8ZVlZNVVMlRPM+aaVxe+SRxc57ickknqT5oim92cmCWXIlkyukuSW337SnJJkrZdDPbPc6+1Tbw19HJG5vtHT8StRc/K2TQT8azpjjIEchPu5VqelpJ3qYLxde/Y1FsJzy43GxVzHRvd0aUWPDq+ZwwGmRxH2leraC9eioKSBs1jqfHEbQ8mGp3dgZ+v55Ts86EYpJuLfqV/ujy22gf+aVcw0jw4eqvU3z36Kuf/QtV/wBlU/41UF89FXAPzHUfGGp/xpWdcZQTtYp/+V9S3tURh9Be8BwLeeqcRnv/AJ0wbfYvJtX/ADhXoji/xqseoNKQaH0RbHW+wQFpe57BH4gbu1jWAnlaDvvuTj4+caiXmcU0YO445cSpyk3XgnXP07Fq7qqZRcclKUzzJMiiCmUyLCogplAWFElDKh3QAcqIZRzkYQBO6KCPMQMdkDIigiHEdEDCiCeiTKZpwchA7GUCHNk790QcHKCg9OqijnFxyVAgofGygUc9zgAeyAQUh+yKHMeXl7IgoKQwBRRa9zWlo6FDKC0O3J2CKDHlhyEc5OUFJlugqg2OeqUnJJwoOOhcJSE/ZRx5u2EAU1CmwFD0xhMQiGE+EM4BQIRBMp03QIVKUxQQIUoJjuUqCQYQKcnZIgQEEyCBClRFAoJAlKKBQSyJSmQKCGbzpriLWWuGK33uB9zoIwGxvD8TwN8muOzm/ou+BC6vY7lZ9RBosNxjrZCMmmP5Oob74zufe3mC82lAFzHNe1xa5py0g4IPsSaPY0fbWp0q4fOj4P8AZnrOGKWCXw/XilGxG7XD2EKyrNA6Tvji+52SJszutRRn5NJ7zy+q74tK4ZaOKmuLOxkIvBuNOzpBcWCpaB5Au9YfBwW9Wvj9HHyi86PikPeSgrHRfuvDx96zakexLtzRamPDqMdey/jzMzW8ArbUAvsuqZqU9o7jS84/rxH+wsBLwC1/G4/IDabo0dPk9e1jj+zLyFb3beOmgJyPlUF6oP1qeOdv2teD9y2uj4w8MJwGjVIgz2qKGdn4NKz4procUo9nzd4ptffpX7nEH8JOKVvHM7RdzfjvTtbMP3HFW7dJcQInckuir83326X/AAr0lT8S+Grhlmt7Q39d0jD97Fef5UOH7G4Zru1D9Wpd/cl3kvAqGVY9oZV9+0xHDnTl2tugbayW01kVTMHzyxvpntc1znHYgjY4AW4Ggupbvbake+Ij8VqlTxT0GzLv5cULz+hJK78GrA1vFvh8AebUvyg/6qlnf+LQo3fQ64zjLeWVfftOiOpK1gzNE2Ef6yRjfxKsZ6iCI4kr6Rvul5v93K5JXcY9FsyKdtxqj+hStZ97nD8FrlZxmt5BFHp+pk8jNUtZ9zWn8Vagy1DSPeeW/Uv9nbp73bacHNU6U+UcR/E4WFqtZsjJFPRucexkeB9wXB63ite6kkUtuoaZp8w6Qj7SB9ywFXrHUtZnxLrJED9WBrYx+6MrVQ8Sll7Phyi5ffs+R3m4a1vDWOcJoaNnngDHxctEu2uqeUuFbqB9QfzI3uf9zdlyaaSapfz1M0k7vOR5cfvSBg8lokkS+0FH+zjS+/RRt1Xq+mcSKOhllP50hDB92SsLNerpUOOJGU7T2jbk/aVj2hVWpnNLUZsnnS92weV0jueaR8r/ADe7KrsbvlI0Kq3ZIIRKrdlvHCupZBxLo4Zj+TrYZab3kt5mj7W4+K0hqrwVlTb7hSXGifyVFLK2WN3k5pBH4KWrR1bpWuhY6htj7Nqe5Wp4INLUPjHtbn1T9hCx7XcpXYeLVigu9qtPEuzR5oLpE2OpaNzDKNgD7iCw+1o81x0+xEXaPMyQ4ZOuR2jgrxqquHlyFpvTpavTFS/MkQ9Z9G89ZYx5fnN79Rv19tZtGqNPAn5PdLPcoM9nxVETh94P3ewhfLwEhdo4K8aqvh9Xts18klqdLVL8vjHrOonnrLGO4/Ob36jfrMo3ujztRh4nxw5/fxPYOjdB6b0Bb56PTtK6MVMhkmmldzyyb+q0u/NaDgD47kkrkvG/jvFpds+lNHVTJb6QWVVYwhzaDza3sZfuZ7+mJ40ekNS0NC/TPD25RVVXURj5Rdqd3M2nY4fQiPd5B3d9XoPW6eR3yOc4uc4kk5JJySVMYXuyMeNzl3mXf9y4nqpJpXyyvc+R5LnPcSS4nckk9SrZ0mVSc7KUlbndLI2VObqts0c4UFNedQS7R0dK5jCe73dB9w+1ajDHLPMyCGMySyODWMb1cT0C2PVk7LHYaLScEjXT5FTXOb+ed2t/j7gEG+nyd0pamXKHL/7Pkv39SNWjlIxurtlSR9ZYlryFVEhTPLx6hoy4rHY+kgax35xWL8Qo85RR0fmpeJePqS7qVbvdlUuYoc2UGM8rlzISgplTKDGyKIKJkhUQQQFjZyilCJOUBYUeyXKOSRjsgdhRSo82G4QOw5UwhlEOI6IGEIhKma7ByEFIhRyoTk5PVQHG6Bh6JggXFzslRBQcFEKF5cAD2Q3QUmVB0zjZRTnPIG9lAgsYEnOxRyi17mtLR0KGcoKQ4BI2GVEWPcw5b1Q6kkoLEUITDY+aB3KzOYRAp1HHJ6YTEJhLhP07InpjCAEQwmIU6A7IExCECmKA2KBCEIJih3TJEI3QwnO5SFAiFIU6UhBIqBTpSglg7JUVEEgQwiogkVBEhRAhShhMh3QQ0IQgQnKGEENCDLTkFVGz42c34hKQgQglOUeRctla7o/4ZVUOd5lY8tRDnt+i8j3FBrHO1zRkw4jujnKxoqJh3B94VRtY8dYwfcUzojqYdS/B804KsRXM7xuHuKqCuh7tePgg3jqMfiXoRyrQV1P5u/qoivpvN39VI2WfH/ki8GUwKsvnCmHdx/ZU+cqfsyQ/BBf5jEv1IyAVRuxWKN0YPowuPvOEDdpfqQNHvJKB/nMK6/MzbSqzcla2blWu2Dms9zVTM9XJs+okI8uZIr+oQXmxbNpfNFCMySsYP0nYVF92oQwta50jv0Rt9pWthm+SqrQ0IoP6hkfmpL4nW+GevqGhkqdK6sZ4mlrr6swdl3yaQjHiYH1TsHY32Dhu3ehxB4ZXLRlV8rp819hqCHU1fGQ9vK7docRtnHR3Rw3HcDmkRxhdR0NxZumm7adO3elbe9NyZDqKYjMQP0vDcQQAepaQWk9gd1m007RviycfnHOXNwqZBXcXcN9Da6zWcO9U09HVyesbRcD4b2nyaCc/1S8e5aNfOGOtLDO+GssFRJy/Xpx4oP2b/aEKaNHhcuRopCUrJyWe7seWOtVa0+Rp3j+Cr0uldR1z+WmsddJ7fAc0faQAtLRz91JuoowRCaKGWonZBBG6WV55WMYMlx8gFubNAVVGwVGpbnR2OnG58aQOkPuaDj71b1OrrBp2F9LoyiM9U4cr7nVty79lp/8AAewovwLlp1i8rUy4F/8Ap+pc/fS9JcNipNA0Ar7gI6jUE7D8npc5EAP1nf3/AAHcrnU9RPWVUtVUyulmmcXve7q4nqVKioqa2qkqquZ888p5nySHJcUA1M8rVap6hqEFwwjyX7vxb+HJEATjooBhFM50qCioog0IooomMiiiCBBUUypkIAGVFM7qIEFRBEnKACFEESTjCBkR3ShNk4x2QMiOEAiHEHZBQVN0EzXFpyEFETBAuycqA7oGHoUUC4udko52QUg4wmCDnlwGeygKC0PjbKgU53FnL2QBQUOMojqi15a0gd0M5QWhxucDdEe1Bjix3M1HOTlBSBhDCqDZA7knCzMRCgmwid+yBUU8KYTKE7YQIVKm6qdkwEI2SlVCEvRBLEKVOUnRMkBSpzukOUCIlJRKCCQIFEqAZ9qCRMboEKryEdlOR3kUrFRSwgqhafJIUyWhSoiUEEgwphFEIFQvKhyqvyHHQoch8ilY+EoEIYVfkJ7JC3B32TIcSlhDlVTCmEE8JT5UOVVMFTCCeEp8qnIqmEcIDgKXIjyKphHCClBFPwwiIx5KphEDJQWoITkCYMCfCOEFqKFDMJgE/LlO1nMcAjPllBqolPCCzdNpfUlbTvqKLT9yqYY2l7pIqSRzWtAySXAYAABOVhu2UDFHVOJJG9HkfFLhRA02uRVFZUsO0nT2LZLZxI11aGhlv1NWxxt2Eb3+KwfsvyFqqGEmk+ZXe5Fyk/eb+eM/EbBAvkeT3+SRf4Vhq7iPry4hwqNS1Yaeoh5Yv90Ba0Go8h8klFLoU82eW3G/eynM6oqZzPUzSTynq+Rxc4/EpPCVzyexTkVGHdLmUAz2JuXCqhnsU5T5Jj7spgKYT8pUxvhA+EUBTCYjHUge9Vqejq6t/JS0s1Q49oo3PP3BAcPQtlFkbhZbvaooZbnbKqiZPnwzURFnPjGcZ64yFjUClFxdMKCiiZJEEUECYVFAogRFFFCcoAg6onohlNkkAHsgYEUEQ44wgYEwQRDiDsgpBUHsQTNODkIKROyIUzk5UBIOQgYT7UQoXEuyVEFIbBCiJeXAA9kAgoI6ZwmR5z4fJ2ShBY4HsRCLHuawtHQqBBaGG/ZFRjyw8zUM5OUFlUpU/dA7lZmdCIJ0HbnphBIuECijnbCAEwonwMJTsECFISFOeiXomSKQlwnS90CoXCUhVCkKZImECE+Ep6IJEKzWmLzQ2K8/Lbjpu3ahgMZjNJcDIGbkHmBY5pDhjA6jc7LClQIIavZntjhHYOBnFaw1FVTcNrfb7lQOa2sonySP5ObPK9juYczDgjoCCMHsT0l/AzhBy4GgLZ9sn+NcE9Duiq36g1dcwS2mjpIKdxPQudI5/wBwYftXrO1XShvVmo7vbpxPR1kTZ4ZB9ZjhkFcsm06RxyVSdHP5+AXCWeingi0RboJZY3Rslb4mY3EEBwy7qCcr513CiqLbc6q3VbOSopJnwSt8nMcWn7wV9YeoXzw9IrT40/x3v4jj5ILi5lxiAGP51uXfvh6vHLoVDZ0cjKmESphbmwMLeuFnDuu4la9o9P0wfFRj8tXVTRkU8APrH9Y/RaO5PsK06ko6qvrYKKhp5KipqJGxRQxt5nSPccBoHck7L6E8J9G2Xg9om02S4PjOo7/UsjqHMw501QWl3ht82RMDiT02ce4Wc5UZzlwoyH+QbhA2NrW6DtxDRjLnSkn3nn3KqN4FcHuXlOgLb9sn+NdGB3Vnc6+C0Witu1U4CnooJKmUn81jS4/cFzpuzE8rcYKjgFwyuhsNBwxt97v/ACB8kAnljipQRlviO5iS4jflA6YJIyF5j1LeKK+XYVtBp23afgDAwUtv8Tw9iTzEyOcS4533xsNlQvt7rdSahuN+uMhkq7hUPqZXE59Z7ice4Zx7gsaumKo2hGtxMKYTYUwVZpQuEMKphDCBULhDCfCACB0QDZTCbCmEDoGEQFEQEDSDhMAh0UzugpHpLgfcuEeptVW/SV54WUEdxniIhrn1MtU2eRjOZ3OyQ4aXBrjttnbC9e2/S+l7UG/NGnLXQBvT5PRxxn7Q3K8VeirYjc+NAub25itFBNUZ8nvAib/vu+xe69m9Fy5Nmc2RLipHMfSA1HLpzgRqGRkpbLXRtt0Q5u8ruV37gevnWTk7L136YmoCy0aW0xG/eaaa4St9jQI2fe5/2LyECtcfI0w7JgOyiJCmFqbi4VzQ1EVLXQ1E9JFWRxuDnQTFwZIPI8pBx7iFbqYQC2O4aAh4caxNRRz6Mp6G407BI5jJ5XMkZnGWkuyMEjIPn1W9O4Y6Fc7LdPQgeXiyf4lzTgVReJfrvcHN9WGmbCD7Xuz+DF3puw2WMnT2PuOzMOPNplPJBN79EadV8PeHNvttRW1unoWQ08TpZHiSTZrRk/W9i5x898DCf/V6tx/yUn/eLfeLl1Nt4aV8bXcr61zKVvuccu/daV5cByVUVaPK7V1ENNmWLFCPK3sjtLLxwLkeGmyVUQ83RS4+55WyWm08GL5K2mtcVFLUO6QvlljkPua4jPwXnPCIOHB2+Qcj2KuE8/H2k4vysUWvVR6sHDHQPKQdPR58/Gk/xLhGraS06T4lVtLQW+GvoaV7cUtW5zmElgJaSCCQCdt/fldT4P61rdQ0tRp+6zGaqooxLFUSHLnxZ5SHHuWnG/kfYuG6kuPzpq27XIv5m1NVI9p/R5iB9wCUbvc7u0c2nlp8eTBFJt+C6fyehuHP8m9Q6ZbeKfSdtt0zJXQSMZA145m4OWlwzggjqugRtbF/NtEbfJg5R9y0zhlbHWrhxamObyyVLTVPHtecj93lW5+IxjHSSkNjYC5xPYDc/csm9z6bRx4dPCUkrpXtR5y423gXDXzbex+Y7bTtixn67vXd+LR8FzFX19ub7zqO43Z5OauofMM9gTsPswrBdC5H55qM3fZpZPF/6Iooomc5EEcKJgBRRBBIVMKZ2UygCIoI57IGFHsgpk4wgoKnwQymBI6d0FIgRCCIODkIGQbpsIbk5TDZBSJ0O6KhJcclQIKDhRFzy4AHsoCgoIzjOEQiHks5c7IILGHuTBRj3NaQOhQHVBaG36DdMN0GPcx3M3qjvnKCkV8JTsVUxhIeqzJBjZDCZQnKBCYQ6J0pGyBC5UwiogQhQwmISoBgKQjZOgUyCmUpVQhLhMkVIU5SoJYhQCYhANcfojLuwHcoIZ684Uy/yB9DvVGryPDqrkKmaF3Qk4FND+9zFb16L1/+eeB9LQSyc09kqZKE5O/JnxI/ueR+ytF48FuifRi0ZoNg5Jqg08Uo8xDH4kn/API9q1z0QtQfJNZag0zJLhlxo21cTSdvEidg4/YkP9VYNXFs4qtOZ7MXkr0xNPevpbVcTOolt0zseX5SP8ZF60ByuT+kTp7+UPAi/cjOae2eHcotunhu9f8Acc9ZQdMOTs+d6OM9EDscLr3AbhU7iXrUSXKJ7dOWwtlrnjbxj9WBp83Y3x0aD3IXU3Ru2ktzqno18OqDT1nn4wa05KSnghfJbjUDDYYgDz1J94y1nsyR1Cy3C7WFXxj9Jmu1ZKx8Fl07bpm2ymd/RCRwjDnfpuBe4+4D6q1L0nOKlPcq5vDLTErI7VbXNbcH0+zJZWbNgbjbkjwMjpzbfVW7eiBYfkmhdQahez1rhXNpo3ebIWZP70h+xZPlbOdq1xPqemMLk/pFX42HgJqAsfyzXAR26Pfr4rwHfuB66uCV5Y9Me+mOw6V00x/+kVE1fI3PZjQxmfi932LKCtifgePe+QiASg3GF6C9HHg7Ra7udXqrUsHyixWuVsUdIfo1c+ObD/0GggkdyQOmV0t0rOi6Vs5rovhXrzXzufTenp56Tm5TWzEQ07T/AMo7APuGSuv03oj6gp4Y5dRa4sVqL/qND5D8C7kB+C9nxQww08VPTwRwwwtDY4o2hjWNHQADYD3L5qcXKG42ni/qa1XS71V4kpa17G1NXIZHuYcObknuGuA2wNlEZOXIhSk3V0d4/wCBxJLTCWn4iQuLhlpNtPKfiJCtH1V6LHEexU76qzuodSQsGTHROLJ8eyN4HN7gSVlPRS1lfafiQ/RhrJZbNX0s0wp3uJbDLGA4PYPq5GQcbHI8l7bBDfapcpRdCc5J8z5OT009NUSU9TC+CaJxZJHI0tcxwOCCDuCD2VE7L1b6XWjKKmqLNruigZDUVsrqGuLRjxXBvNG8/pcoc0nuA3yXlQbLaLtWbxlxI6JZuB/Fa+UUFbQaKrzS1EbZYppiyFj2OGQ4F7hsQcrcLd6KvFeuI+URWi3Dv8org4j4RhyX0aNS6kh40Wiw01yqX2uvZMyqpHyOdGWtic4ODScAgtGCPd3XvUDk2BWUpyizKU5LY8VVfom3mzWC4Xq/a3ttNBQU0lTKKalkl9VjC47uLfJcO0ho7Ueur5HZtMWuWurHDneG4ayJvdz3nZrfafhlfQbjDS3m88M6vS1hjD7lqCaK2Rl2zY2PdzSvcezWxseT/wCIWvaAuPB/hxXUfCqxagppdRTyctQ5rC59TU43EkjRytd1DWZ9Xp16im6slZGjkNt9Dq7S0IfeNcUdHVluTFTUb5mNPkXlzc/ALiHE7hnfuF2o47TeXRVMNSwy0lZT58OdoODsd2uBxlp6ZHUEFfS7Du68j+mHfLY+p0np+NzHV8AnrJQOscb+Vjc+8tcf2UQm26HHI73ZlfQ9sL4tM6m1NI0j5XVRUUZI+rG0vdj4yN+xeoxy91y/gHYzYOBOmoHt5ZayF1fIPbM4uH7vIunPLWMMj3BsbBzOJ7Abk/YspO5EN82eAfSgv77xx5uFGx/NDaKeGhb5Bwb4j/3pCPgtP0Hw4rtfSOp7ZqKwUNb4oijo7jXeBNOcA5Y3lPMN8bb57LAasvj9S62vd/kcXG4V01SCfJzyWj7MLbOEvDLUHEfWdLT2uOSC30c0c1bX7htMwOB2PeQ49UDfvsASunkjSNxhdm+f8E/idnHyuwY8/lj/APu0x9EzibyOf8t0+GtGXONa8ADzP5Neh+KPHzSfDYy2trfnrUIG1vgkAEB7GZ+/J+qMuPkOq8aa74u654hVL/nu8yR0BOWW2kJipmD9UH1j7XElTFyY4znLkyz1loKfRTY21mp9OXWodJ4bqa1XD5TJFtnLwGgAduuc9lp2UBt0UO426+S1N1dbnozgxbvkehH1zhh9fUveD+i31B94cumjKwel7aLNpK1WwjBp6ZjXfrEZd95KzJkAGy53zP0/R4e608IeC+PU4nx8ugL7JY2HdofVyD3+o38HLiLW+xbxxRrJ7pxJub2h74qYtpWENOPUG/7xctUpbdcKyUQ0dvqaiQnAbFC5xP2BbR2R+e6+Tzaucl417ti02WYv2nq/TlXTUtzMbZ6imZU+GxxJja7OGu2GHbdF0zQnCiuZcKe86mgbBHC4SRUTiC57h0L8bAD83qe+FovEO7G88QbxVc/Mxk3gMP6LBy/iD9qadsvLo54NOsuVU26S+bMbYNQ1mm66orbe1pmnppKXLiRyh4xzDHcYyFYWu3yXK60dujyX1MzIW/tED+KtsLeeE1tNw4jUkzm5joWPqneWQOVv3uH2IZy4IPPkhh6N/Pmem4I46aCOmhGIomiNgHYAYH4LWOJN2Nn4cXaqjdyzSx/Jo8deaQ8v4En4LZBIBsuN8dbsRb7RZmO/nZH1UgHk0crfvc77FjFWz9C7Tydxo5yXhXv2OHBVAEjBkgAbld44f8KoKWGG9amgbNVOAfFRSDLYh2Lx3d7Og75PTZuj4DQ6PLq58GP2vojmen9A6o1JG2egtrmUrulTUHw4z7id3fAFbyOCIpKE1d61fR0TG/SLYvVB8uZ7mrtlbcqW122aurniKlpYzI92NmtA7fwC8o6x1fXaxvkldVF0dK1xFNTZ9WFnbb849z/BSm2e3q9JpOz4JZFxzfS6XwOjw8EqOuoxU23WMVQx30XinD2OPva8rT9R8LtWafhkqzSsuFFGMunpCXcg83NI5h78ELJ8FrpU0mtX2pshNLXQvLo87c7BzB3vxkfFejmT8nfBCTk0zo0vZ+l7Q0/eQjwS5c7+Z4nAW82LQVBqWB77TqqB8kQHiwvpHtezPsJ3HtCy/GDSMFouMeoLVTthoq15ZNEwYbHL1yB2DhnbzB81gOFlUYOIVLFz8ramKWI+31eYfe1Xdqzxsenjg1q0upjabS6rnyao2SPgtWOO+oqcf9Hd/esZfuG9NpuhFZddUQRxudyMa2le50jsZwBn/wD4u68zR0XIONT3ufY/WJZibb2+p/BJNn0PaPZmj0umnmhDdV1fVpeJyyFlO6qjZUTmCFzsOlDC/lHnyg7ro1r4SvvNuiuNu1RST0swyx4p3jPmCCcgg9lzAe1d64PvnZo2o5/5o1jvDz+q3P3qmeD2PgxanP3WWNprxar3MwrOCVW7Z2o6ZpP/AMO/+9c3vluoLZcXUlBeI7oIyWvljhdG0OBxgZPre/ovUtTITQVODh3hPwfbyleRGnAHuSi2zs7b0en0fBHFGuK97fSvSXtviop6xsVwrjQwHOZvBMvL+yN10+HgvUVVJFVUepqSeGVoex7Kd+HNIyCN1yVo5zgDJ7Ad16Iu13l0BwuoIfEHzj8lZTQtPaUt3PubufgESb6HP2XhwZY5JaiPkxV3b93Pr0OGXu3RWe+VVrjrGVhpn+G6VjS1pcPpAZ8jt8FjcIueXuLnEucTkk9SfNQHByqPKk05NpUgooHrlEFMSDjzRChcXHJUGyCg7oBMXFwAPZABMoIzjKYIhx5OTshjdItDgEjZTCLZHNYWjGHIBBYzQTsEwUY8sdkJh1ygpFwUuFU6JSsh0IQgmQKCaF6KI4Q7JiFwgUxSoEKUCmKXugkXChTY2SlMQpSlPhKQgkplDCYhRMkQhbjwusP8peLOmLK5nNFPXxulGM/k2HxH/utK08hehvRM08648TblfnszHaqEsY49pZncg/dD1MnsZZHUWw+ltqL5y4mWuxMP5O1UAe4eUkzi4/utYuV8I9RDSvGDTN6dJ4cDKxsM5zt4Un5N+fg7PwS8V9QDU/F7VF5a7milr5I4j/q4z4bPuYFpW+fVOD2PkkltRlGPkUfWLBaS09QcFW9wpaa5WurtlWwOpq2F9PKD3a9pafuK1vh7qI6q4a6d1AXcz62hifKf9YByvH9ZrltHqubgrj5PYwq+Z8x7ToO+XziINCWynMl1+Vvo3B2zY+RxD3uPZrQ0knyXq3iTfrV6PfBug0NpCcC/10ThFOABI3O0tW/9InZnkcdmLeK6y6L4S1utuK9e/wDzm5PErtgHjLW4gi/SkkBcT7uzV4Q1nq68651fX6lvk3PVVb8hjT6kLBs2Nvk1o2HxPUroXllO5M1/mc55fI4uJOS4nJPmV9HeBFnFi4EaVpXR8ktRTGtkz1LpnGT/AHS1fO61W+a7XiitVOCZq2eOnYPNz3Bo/FfVCio4Ldb6a3UzQ2GkiZTxgdmsaGj7gjK9qCS5Iu+oXg30q7z85cbn25snMy00EFNyg9HuBld/vt+xe8B6xDc9ThfMXiRejqTinqe+c3M2ruMzmH9AOLW/utCnFzJStmqBeoPRr4y6W0fp2v0hq2uFrZJVmspax7CYnczWtcx5aCWn1QQSMHJ3GN/MHwXSuHvBTXfEVrKu129tDanHHzjXOMcLvPkGC6T9kEe1bSSrc1kk1uz1tq70k+GenrTNLZ7yzUVy5T4NJQhxa53bnkIDWt88ZPkF4Q1Be7hqLUdxv94mElbcKh9RM7oC5xzsOwHQDyAXsOx+iXoiy0hr9Xahrbt4LDJNyPbR07ABkknd2B5lwWsXXjBwQ4dzPoOG/D23Xuti9X5e+MCIEeUsgdI/3jA8is40tkZxfhuzHeiRpWsk1vdtU1VFPDS0tv8AAglkic1sj5XjPKSMOw1hzjzC9lbLnHBjWGoNf8Ov5V6hgpKZ1VWSx0kFIxzWMhZhv1iSSXB2/sXRc46rKbbe4nu7PLvpi3lkentKafafyk9VNWuHk1jAxv3vP2Lx4F3L0ptQfO/G2a2sfzRWajhpAOwe4eK/73gfBcOC6YbI0x8j0d6I1lNZxLu98czMdstxjafJ8zw0futevbIx3XnH0SLIaHhnd749mH3S4ljD5shYGj95716K5lz5H5RD3bZxn0j+JNRoDh7HR2ao8C+3tz6enlb9KniAHiyt8jgtaD5uz2Xgy03Wvs17o71b6l0FfRTtqYZRuWyNdzA79d/Pqu1+lXfzduNHzUyTmhs1DFTcvYSPzK//AHmj4LhAC3gqQQje7PTUvpi6rdaPBg0jaY7kWYNUZpHR835wi/hzYXA66uv/ABA1t8rulZJcLzd6lkRlf1c95DGgAbADIAA2ACwQC6n6P1kdfOPGm4yzmiopXV8nsETS4fvcqKUVaL4Ek2fQugoIbVbKS2wfzVJCynYB5MaGj8FqHFzUX8muDWq7ox3JM2gkhiPk+T8m373/AHLdB7StM4hyaDloLTZtd1lOyluVxhZTUk7jy1czTljXAdWBxaTnDemfI8ye9mTW1M8ecH/R+vXEd8N5uj5LPpdp/wBIIxLWAdWwg9uxedh2yV1bjbrW7cFNPWvh3w5sg0/bqymdKLqw8z3b8r2sPXxehdI7LvWGMdV6dijjgiZFE1sbGAMaxoDQ0DYAAdAPJaBxi4fR8SuHNXZmMZ86U/8AnNuldtyzNH0c+Txlp94PZWp29xtW7fI+cEkr55Xyyvc+R5LnOcclxPUknqfah0KqzwS01TLT1ET4ZonFj43jDmOBwQR2IIwqa6UdSRFmtJ28XXWNpt5GWy1LOcfog8zvuBWE7LonCGh8bV89wcMto6c4P6Tzyj7uZD5HbocXfamGPxa93X4HonxeYk9MpKirho6SarndyxQxukcfY0En8FZtmWp8SbqaHh3dC1+H1DW0zf2zg/u8yxq2fpupmsOGeTwTfuNFdx2unPzN07RYPnM/+5XdDxwzO35x0/yRE+s6mnJI/ZcN/tXFwE+Frwo/N8fa+ui77z4L6HrF+pqKTSU2o6SdstGymfUMf0zyg7EdjkYI815QkkdLI6SQ8z3kucfMncrcKO/tpuElwsvytvyiprQ1sPN6wiIa5xx5Etx8VpndNKjp7W135run/wBbfrfP5Byu1cFaIRW+63Zw9aWRtOw+xo5nfe4fYuKE+fRejNCUnzXoa2QEcr5I/Hf73nm/DCGafh/D3mr43yim/wBv3N5Mwx1Xm7indHXHiFWR82Y6JjKZvvAy795x+xd6lrGwQvnkOGRtL3HyAGT+C8r11Y+vuVVXzbvqJXzO/aJP8VMVR634mzcOGGJdXfu/2dI4RaWgud0lv9fGH09C4NgY4bPmxnP7IwfeR5LvjJMbArSND0bLXoq10zRyvdCJpPa5/rH8QPgtnbMR3Slue12Vo46bSxjW73frf05HPONWo301io9PQuw+uf402P8Ai2HYfF3+6uDLcOJl2ddeINf62Y6TlpWfsjf94uWnK0qR+fdq6jv9ZN9E6Xs2/k37hHG5/Eile07RQTPP9XH8V6Q8Urg/BigcbldbqW+rFEynafa48x+5o+1dsbLtuolzPtfw9icdEpP9Tb/b9jU+KzI5eGlyc8DmjdFI32ESAfgSuBaTrPketLPPnAbVMBPsJ5T+K7NxguscGhhQ835StqGMA/Rb65P3N+1ef4JHQVMU7TvG9rx8CCqjyPm/xBmWPtCMo84pfNv6HrASEbE9FzHjE0G0Wibu2okb9rAf4LoLJw9rZAch4Dh8d1o/FVrZdHQyYyYqth92WuCZ9b2xHi0OWvC/c0zjMEU1TURU1NGZZpXBjGN6ucTgBeltN2r5isNLaQ4F1OweIQerzu4/Ek/Bct0Ja6WyWmfXN59SGFpFIw/SeTtzD2n6LfiVn+HF9rr5W3+qrX5mknjm5QdmtLS0NHsAaAhnz3YUY6bJDvPPyJ16IpXfta29R0/ILeV3R2x+K8nzs8GqmhI/m3uZ9hIXqhsoaQXdl5zq7PU3PiBXWagjzM+tlaM9GN5iS4+wDdCOr8SY5TWHhW9te+voZ3hppxl1vhvFcGstts/Kuc/ZrpBuAfYPpH3DzWL1xqqTVOo31DHO+QwZipWn83O7j7XHf7B2Wwa3utLp2xw6EsUnqsaDXSjq4nflPtPU+zAXNmprxPndXkWnxrRY3y3m/GXh6l8yoCmG6UBMNjlUebEZQKZJRHXKDRBRULuY5KiCg4x2URLy4AHsoEFII6Io855OTsgCgtDAFHCLJC1paOhUQWEA5wAnCEbyx3M3qmzndBaLpTGyKiyGUyEE5SoE0KVESECgkU7pUxQTEApcJiFAECYuEpCcpSUCoQ9UhG6qEJSmS0IQhhPhADJwEEC8q9ncBLbJof0dr3q+eIx1NwiqLk3IwfCiic2L7SHO/aXA+EvB+9cSL3FUSwy0mmoHg1deW4DwOsUR+s89MjZvU9gfcl6sdPXcP7npWhijpYKm2yUEDGjDYgYixg9w2+xY5JK6OfK72PmI4ueed5Jc7dxPcnqlxhX9zttwtF1qbVdKOSkrqR5imgkbhzHDrkfx7qyPtWxdKtj2p6KOpDX8Mbhp+V/NJaK4lgz0imHOP3g/7V6E5m4Jc4NA3JJwAvD/AKLOoxa+LU1kkdiG9UT4g3PWWP8AKM+4PHxXVPSX4pnTlg/kJZKnF2usWaySN29NTH6vsdJuPY3P5wXLKDc6OdqtkcU9IHioeIGsPmqz1Jdpu0vcynLTtVS9HznzHZv6O/1iuMjpupuVANwCcLpSpUioqjq3o+WP58466ea6PnhoHvuEnsETSW/vli+hGcBedPRk4aXDS1krdY36jfS113jbDSQyt5Xx0wPMXEHcc7sYB7NB7r0OXZXLkdsl7sxOrbsbJoa/3lrsOobfUVDT+k2NxH34Xy8PNnLiS49T5lfTHiHaau/cLtT2WgBfWVttmigYPrvLchvxIx8V80ntmjnkjmjfHJG4tex4w5hHUEdiPJaYuQ4pWdv9HThbQ691RVXnUNN49isxZzU7h6tVO7dsbv0QBzOHfYdCV7qaIoomRwRNjjY0NYxjQ1rQOgAGwA8l5+9FKopHcIa6KAAVDbtL4/nvHHy5+H8V34OI3WeSTboTW9nkj0q+JFykvVNw5t9Q+CghgZVXAMOPlEj942O82taA7HQlw8gvLha45IGT5ea9f8d+BGp9b64/ldpJ1JO+ogjhqqWomETmuYOUPaTsQW4yMggjvlYbRPBOw8Oa63ao4tXqifO6rjht1qpnGRs1Q5wDOYkDnwSDygcoxlxxsdYzSWwlSTs9F8NLE7SvC3TWn5GcktJQRiUdPyjhzv8A3nFbdzsALpHYYN3HyHf7lSdzh5Djk53KxOooqyr0vd6O3ODayoop4YHOOAJHRua3ftuQue99xcO2x819ZXt+pte37UD3F3zhXTVDc9ml55R/VwsJgDc9Buur2vgdqK3Wuvv/ABGk/kfYaCI8885ZLPUSYIZHDGHesXOwMkgYytG0lp2fVWtLNp6lY58lwq44CG9ml3rH3BvMfguxNVsaQrh2PoJwesZ03wY0ra3t5JhRNqJR+nLmV3+/j4Lew4EgOOATuVbhscLWxQt5YmANYPJo2A+xYfVVwlt2ir9XQAmant1TLHj85sTiPvC47tkVsfOXX98OpeJOo78Xcza24TSMP6HOQz90NWtYUaDyt77DdMAu5GkI0gYXp70QrJ4mpdTajez1aWljoo3fpSP53fdGPtXmPGSvdvo16bm09wbpqypiMc96qH15Dhg+HgMj+1reb9pZ5HURzW1Hbi5eL/S2voq+IVjsMcjgLZQGd2D0klfn7eVjftXsrnABOei+eXHq5vunHrVcjwQIKltKwHs2ONrR+BPxWOJeUZVukex+COvma/4YUVdUzh93oMUdwGdzI0erJ+23DvfzeS6Xzr57cCNfv0FxKpnVlQY7LdeWjrgT6rAT6kv7Dj/VLl9Ay4A4JBPsKnJHhY+Hozxz6UPDj5n1JHr61U/LQXZ/h1zWDaKqx9P2CQDP6zT5rzgV9PNU6ft2rdKXHTl2i8Sjr4jE8gbsPVr2+1rgHD2hfN/Vel7ro/Vdw07eIeSropSwuA9WRvVr2/ouGCPet8U7VGsPAwS7PwopPkumqqucMOq6jAP6LBj8S5caAJcGMaXOccBoG5PYL0Np+3m06dobeRh0MQD/ANc7u+8las+n/D+Dj1Ly9Ir4vb5WbI2f2rlvGG5E0NrtjXfzkj6h49jRyj73FdED8dFxnim6R+rYGuPqNpGcnxc7P3pJH0PbuRx0UkutL4mhgJlAFFZ+bUBRRRAi4oKN9wudLQR/SqJWxD4nC9LRFsUbYmbMYA1o8gNguEcP4WTa5oi/pE2SUD2hpx+K7iCcpH3P4axJYZ5erde5fyYfXVy+Q6GuUjXYfMwU7Pe84P3ZXns7tO3YrtXES2XS6WGlhtlO+pLKgPkjj645SAcd9yua3WwNsdmjkuVSI7rO8GOiZhxbH3c89t8YA9vwDzPxBjy5dQ5V5MYrfp/vpXM75aJWvstDJGfVdTxke7kCyTZiHDJ7hc64bX9tysDLZLIBV0DeXlJ3dFn1XD3Zwfh5reg8ZGTtndKj7bRaiGowQyw5Nf7R5luU5qrxW1Lt3TTyPPxcSrf7lc3GmfR3WrpZW8r4ZnscPc4rN6N04/UN8Yx7D8hgIfUO7Edme8/hlM/JseHJmzd1FeU2dg4d2x9o0TStkaWzVZNVID19b6I/qgfatxbJtusc2VsbMkhrWj3AD+AXK9ecRGVEEtjsE3NG8FlRVsOzh3Yw+Xm74DzSo/TM2pwdl6WKk+SpLq398zXeI+po9RanLaSTnoKIGGFw6POfXf8AE7D2ALSz0x5qAIpn5ZqM89Tllmyc2ejtO1PyzTFrqSc+JSxk+8NAP4J75Z6O+Wo0Fa4iAyMkfg4yGnJGe2RtlYXh5U+NoWgaTnwTJF9jzj7ita4j6ua0Sadtc2SdquRp6f6sfx+zzTP03LrcOPs6ObPupRW3i2uRrWt9TsvNfHb7a4MtNF6sLWjAkIGOfHljYez3rMcJap0WobhTE7TUocPe14/xLnIC2zh3U/J9dUbc4EzJIvtaSPvCD4XRaueXtLHnyPdyXx2r1I7/AJDxglaFqOttehxcrpSNbLfLxIXRcwz4bdhn9UHf2nHYLZL1fKOwWmS41r9m7MjB9aR/Zo//ALsN1wC73Wsvl2muVc/mllOwHRjR0aPYEj7DtztCGnioQ3ydP+vS/X0RZvkknmfNM90kj3FznuOS4ncklMAlAVRuyo/P4rqwhMAgmacHZBsiIqdURsUFkwphEuLnZKmUDDhFEuLgAeyAQWggJsKc7uXl2wogtDAHqii1zgC0dCoEFIABzsqmVGOLHcw6qdd0FovcIJ0pWJdCHql3VTCUpioXZTCPRRBIhSpyl+CBUKUCCnIQTFQhGyVVUhG6CWhUhTkJSglin2LoOndWcPLBFTzz8Mfn24RtaXyXS7PdC5+NyIWRhuM9A7m+K5/hAoaszlFPmej2+lvf4KaOloNDWWlgibyRxtml5WDyAbgAe5Wsvpa61dszTFhaP9uf7a87lKVPBHwM+6ijsupOPc+rY2HUnDfSVzljHKyaaGbxGjyDxIHY9mVxmZ4knkkbE2Jr3FwjZnlYCegzvgdFEpVpJcgUUuRk9PX6v0vqW3ahtTmNrrfO2eLxG5aSOzhkZBGQRnoVSvt7uepNQV19vFSamvrpTNNIe5PYDsAMADsAArAoYRXUVLmIRldQ01xbpNJx0j7Vwx0ka6mY1orqiCaaZzgMc+XSEBxO/qgexcxQKGk+ZLgnzPRH/C418QQdP2E+9k3/AHiX/ha69H/5fsH/AGc3/eLzwop7uPgTwI9Cn0tNeO62Cwf9nN/3i0vV/GF2taeq+d+H+lhcKiMsFyhp5WVMZPRwcH+sR+kCuXKIUIrdIOFHROFPFW78LdQTVtJTtr7bWBrayhe7lEoH0XNdvyvGTg4IwSCF6co/So4a1VOJamC80MuPWidSNkwfY5r8H7l4fUSljUuY3FXZ651R6XNrhpnwaM0xUVFSQQ2pujhHG32+Gwku+LgvMup9aal1jqIX/UF2nq65pBidnlbAAchsbRswA77fHK1/CmE1BLkSoI9haN9KzTtRaKen1rQ11Fc42BstTSRCaGcj6/LkOYT1IwRnoVf6g9K7Q9HSvFhs9zvFVj1PGYKaLPtJJd9jV4uwiFPdRux8Ju2t+I+oeI9+hrNT1rmUEUn5KipByxU7CfW5Gk7ux9ZxJPnhdJ4ecTuDXDOskuNo0tqavukjDH8urZKcvY09QxrSAzPc7k9M4XAcKbE4BGVTgmqG4I9ls9LfRRGX6YvuffB/jSSelhoadjmP0vfHNcCC13gEEHqD6y8jU1mu9Xj5Jaqyoz/xVO934BZul4da5qwDBpS5kHu+AsH72Fn3cDSOGT5Jszmrq/g9cYa2r0pZtS2ivk9aGmlkgfSNcSMjqXtbjOACe3Zc6IBOy6BTcHOIlT/7g8Eec1TE3+0sxT8A9dygGU2yAfp1ef8AdaVacV1N46XLy4X7jEaJreEtqjpq3Wdo1Fea6N5c+lp5IY6Rwz6oO4e4YxkZA+C9Cs9LPRMcbIYtKXqOJjQ1rW+AA0AYAADtgB2XI4fR21PJjxr7aoh7BK/+yFkYvRwrhjx9WUo/5Oke78XBRLgfNlfkMzfmnTXellonl/8AVm+/bB/iXJeIeu+DOv7nPfZNN6ntd6ljw+emkp+Sdwbhpka4nfYAkYOB3Wbh9G6n2M+rpT+pRD+L1es9HGw7CTU1wcf0aeMfxKlcCexX9PzeHyPNG5G+y9R6A9J21WHQ9ts2qrRdLjcaGPwPlVM6MiWNuzCeZwPMG4B88Z7qiPR00yD61+urh7BEP7KuGejrowfTul4d/tIx/YVSnCXMp9n5X0+Js3/C00UXZGmb6B74P8S59xN4v8J+JluAuOkb9T3anicylr4XwMe3qQx+55mc3YjbJxjK2Jvo86IH/tt4P+3YP7Cf/g86Ex/pN3z/APMs/wAChOC5B/Tsv2zgenrvo6x+DWzWy41lwY0Hne5nIx2Nyxv4E5K2U8U7STtbK0D3s/vXVHejxodx/wBMu7f+kM/wKm70edEDZtwvH/bR/wCBad7E9fDl12CPBhpL1I5q3ipZA31rbXZ/Y/vWCv8Aq7SeomxtrrPcOeLPhyxuY17Qeozncewrr7/R20i76N4u7f2oj/YVB3o6aa35NQXRvvZEf4BPvIl5dR2hli4TSafoR5wr/m01X/kv5SKflH+k8vPnv9HbCsyF6Pk9HO0knwtVVjf1qVh/tBWMvo5D+h1f/Xov7np97E8eWg1Dd8Py+p59wgV3Sb0dLsM+Bqihf+vTyN/AlYuo9H/VsY/I3O0zf7SRv4sVccfExeh1H+DOVWq6T2a7U9ypgHSQuzyno4EYIPvC6pS8SdPSQB9R8qp343YYuf7wd1jJ+BuvIQXNp6Cb9SraP94BYap4TcQICc6dkkA7xTRv/ByOJeJ16TP2hok44oOn0abM3d+KkHgOhslA8ynbx6oABvtDB1+JXMauqqa6skrKuZ888py97zklZ+bQes6fPjaXuYA68tO534ZWMnsl4pciptNbDj/jKd7fxCdo4tbqdXqneoul0qkW1FX1ltrI6ygqH09RGctew7j+8exdKs3FWERCO+W9/iAfz1Lgh3vaTt8CuYOjew4ewtP6QwkPKfrD7UzPS67UaN/8MqT6dDp90vPDa+V3y+ujqxOQOYxxPYX4/Oxsferj/KRpiz0Ao7BZZixn0W4ETM+ZOSSfb1XKMDzQIHsQdf8AWdRGTnjjGMnzajv8bNiv+tb5qFroJ5hTUh/9mg9Vp/WPV3x29i1vCZo5jhu58huVkG2a5/J/lMlFLBT/APHTjwmfa7GfhlM8rJPNqZuc25P3mOUVRzQHFocHgdx0KXCDGjarLrOaxaQq7TRxvFbLMXxzHHLE0gAkfpbbdt1qWXOcXOJcSckk5JKbCICZrlz5csYQm9oqkKshZK5trv8AQXF7XOZTzNkcG9S0HcD4ZVlhTCCYNwkpR5rczmqNR1OpLsah4MdLFltPCT9Bvmf0j3Pw7LCtCganA2QbZJzzZHkyO2yAJgFAmBx0QNICYIdkzTg5CZaIigTl2URsgomEQiXFxyVB7kigjPkiEznFwAPZIgsYe5FESHk5OyiCkMAcZURa9wYWjGCoEFoYbnGMohMyQxnmalzk5KC0ZDCBCfCmFga0UyNkuFVISYTFRTwomwVCMJk0UyEpVQpMIJYEMJsIoEUzskKqlIfJMloRLhPjdTCZIh6JCqhCGECKRCUjdVSEpCCWimQhhVCEpCZLQhCVVClIQTQhCiYoYQKhcIFPhBAqFUTBrnENaCSdgAslS2unc4OuN3paFndoDppP6rAR9pCAUWzFKY3wVtMFRoe3nJtt0vkg7zzNpIj+yzmd+8FkoeI89tHLp/S9htHlIyl8aUftyElKzVY4fql+/wDHxNdtuldSXcj5ssVdVA/WZA7l/rHb71ttBwY1xVAPqaWlt0Z6uqZxkfBuViKziVrmuyJtS1bGn6sBEQ/dAWuVV1udcSay41VST3lmc/8AEpeUap6aPRv3L6nV4eDdno8Ov+vrfTY+kyLlB+17h+CvotJ8D7YM12rX3B46gVRIPwib/FcOAHXA+xHJS4X1ZS1OKPm4l7W2d9ivfAO1j/N7VHVuHd1HLMT8ZCr2LjFw4tfq2zTdQ3HTwaKGL+K86oZOUuBdSv6hkj5sYr1I9FS+kRaWf6PpuveP06ljPwBWPm9ItxP5HSTf9pWn+DFwTKGUd3El9o6h/q+CO5P9Im7D+Z0xQt/Xne78AFbv9IrVBOI7FaWe/wAV39pcVyon3cfAzeuzv9Z2N/pD60Iwy32hn+xef7aon0gddncRWlvupSfxeuRKZRwR8CfzeZ85M6w7j9xAd0ktrfdRj+9IePnEHtUW8f8AQ2/3rlOVMo4I+BH5rL/kzqx4+8QiP9Jt/wD9G3+9MOP/ABBHWa2n30Y/vXJsqZRwR8Bfmsv+TOvN9IXiA0bttTvfSH+DlVb6RWux9Kls7v8Aozx/bXHMqZRwR8AWqyr9TO1N9I/WQHr2mzv/ANnIP7arx+kfqX+l09an/qulb/aK4blTKO7j4DWszL9R3tvpJXUfzmlaF36tS8fwKuGeklIf53SDf2K0/wAWLz5lTKXdx8Clr9Qv1fI9GM9I+3ux42lKlv6lW0/i0K7i9IjTTtprDdI/1XRO/iF5oyhko7uJou09Qv1fBHqaHj9oeTaSC6w/rU7T+D1dx8bOHsn0rnVRZ/Po3/wyvJ2VMpd1E1XbGoXh7j10zixw+nOG6lhb/wApFI38Wqu3iFoaf6Gqrb+1Ly/iF4+yoSfNHdo2j27nXOK+P1PY41fpOQfktS2t3uq2f3qHUdhf0v8AQEf/ADjP8S8bdeyOB5D7Ed2bL8QZF+he89e1V/025pE14tbh+nURO/ErXqy8cPN/lNZYH+eRE/8AAFeYsDyH2I+5UoBLt+bX9tHeqzUXCaJrsw2yZ3lBQcxP7uFr1Tr7QdKT83aPjqXDoX00UQ/An7lybdTBVUcc+2M0vNjFepfWzeLhxMu0wLLTbbfZ2djTwNc8ftEY+5ahW19dcqj5RcayarmP15nl5Huz0VvhHGFVHnZdTnz/AN2Tfy93ICmE2FMJmFC4RwjhMAgaQuEcIgIoKSAE2FEegwgtImEQgmBITKRFB5Kb5TDY57oKJ2UChOURtugpERChJcclFIpB3URLi4AHsoEFoIB64R7I8ziwM7KIKSCMlFFr3NaWjoUB1QWhwM7YRUY9zHZb1Q6nfugpGVIQTlAhYHRRROVMJiN0EEi4SuCqJSExNFPCGE+ECEyKEIUITYQwgVFMoYTkJcJki4QwqnLlQtQTRRIQVXlQ5UxUUiEhBVYtKUsQKiiQhhVSFTITIYhCCfC6TZNIWG3cJpOJOqaatudNLcvmuit1HOIA+QN5nSSy8ri1vYNaMk90m6M5NRVs5kQgtu1MdEVtqtVZpK33K3XGZ8rK631FT8qjjxy+G6N/K1x5su2OccqwkVgv08lTHDZLhI+ljE07W0shMLCMhzhj1W43ydkWJPxMZhAhX4tN0daDd222qNuD/D+V+A7web83nxy59mVTobbcLpWNo7ZQVNfVOBLYaaJ0ryB1PK0Eph6SzUV3U2240RjFZbqqmMjnMYJYHM5nNOHAZG5B2I7FVJLNdovlHi2mtj+TNY6bnpnjwg/6Bdt6oPbPXsgm14mPwgtx1Bw61LpnSdm1DdqKaCK6iR7IXQSB0EbXBrXSkjDC8k8rTvgZ7havSU0lXWQ0sLC+WaRsbGj6ziQAPtKVgne6LVTC7VxEsXCnh5ryr0nJpq/3d9EyL5RUR3pkQEjmBzmhvgHpkd1yivo/GfWXS1Wyshs3jubC6UGQRtJ9Vj5AA0uwRnpk9kJ2ZxlxbmMQVaSlqoaaGqmpZo4J8+FK+NzWSY68pIwcd8LIjTOojR09WLBcjT1IJgl+RyckwAyS08uHYAJ27BMdpmHUVzHRVk1LNVQ0c8tPBgyysic5keSAOZwGBuQN/NXkmnb/AA19Nb5rHcIqyqaHwU76WQSTN82tIy4e4IFaMVhDCu5rfXU1xdbqihqYqxr+R1O+JzZGu8uUjOfZhbHq21WaXWZtmhbLf207IImupbhCXVRm5R4hLGjIGSMD+BCCXJJmo4UV8bRdRa/nU2yrFv5/C+VGB/hc/Tl58cufZlU6G3XC61jaO2UNTXVLgSIaaF0ryB1PK0EoHsWiivZLTdIpooJLZVxyzPdHGx8Dw57gcFrQRkkHYgbgrYdXcPtRaJhtDr5RTRSXKlZU8ngPAgLyeSJziMGTlHMWjcZwd8pWTxI1HCC2jV1PpqkFkprDb7zRVbbfG65i6tDOeoO5dG3qI8dM9Rj2rF1lgvtut8Nxr7LX0lFPjwqiemfHHJ+q4gA/BFiTTMXhTCu4qCtmopa2KjnkpYiGyTticY2EnABdjAJJA+Ka42m62iaOG62yroJZGCRjKmB0Rc09HAOAyPamPYscKJw0Hr07rtHEXhVYtK8FdLatt76r54qpIqe7QyTc8cEklOJmADlBacFpIyfpYSuiZPho4phDC7Jwa4VWrWcF2v8ArCeqpLDQ0s8kIpniOSqkiaHycpIOGMaW8xx1e0ea5TS0VTdriKW0UFRUzTOJipoGOmkI64AAycDvhFpiUk2WWFFkKuz3Wg/062VdIfEMP5eB8frjqzcD1h3HVO6wXuMTGSzVzBTxiaUupngRRno923qtODgnZMoxeFF03WOmLTZuGHDn5HZiNS36CeuqpI3yPfLEZOSBoYSQMjJ9UbrQ6ayXmsub7XS2iunr2Z5qWOme6VuOuWAZH2JJ2QpJmOQV1V0VXQVclJXUs1LURnD4p4zG9p9oIBCpxQTVE8cMET5ZZHBjGMGXOcTgADuSdkyqKSmF2LiPwoteiOGemL3TV8lXdp6uot93w8OhhqWDJiZgfUIcwnJyWlcn+Q1honVzaSc0jXBrpxE7wwT0BdjGfZlCdkppqy1wor1lsuEhpOWgqT8sOKfELj4++PU29ffbbK2DWGgNQ6HhtTr7RzQPuFKyqLTC9ogLy7lie4jHicreYtG4zg75RY9kalhHCykmn75BaI7xPZq+G3SEBlXJTPbC/PTDyOU/aqDLbcJKN1ZFQ1ElM14YZmROLA4nAbzAYyTsAmVSqyywiAsp/J+//O7LObFcRcXt520hpZPGc3rkMxzY9uFZTU81NNJBURPhljcWvZI0tcwjYgg9CEAqfIoYRwsxJpjUUVNHUy2C5RwyROnZI+jka10bRlzwS3BaARk9BlZizcOtU3rRt31XS26o+brcIwwtp5Huq3vfy8sQaPWwOZzndAB5kItDbSVs09TC2u10umW8PL3XXi3Xp15fLDFa6qFobRs3JkEjj1dgHAH96xNDYL5dKKeutdkuFdSU+fGnp6V8jIsbnmc0EDbzRY00YzCiuqK3XC4ymK30NRVyNaXFsETpCAOpw0Hb2qpNabnTWyC51Ftq4aGoPLDUyQObFKfJryMH4FFlFkoAjhHB7pl0BTCYBHsgqhQEcZRwmGUDoUI4RwiDjcJjoACKhOTnzUHXKBhwojnJUCRaJhMoXOOAeyCChgDjKKbnd4fJ2ShBSGGUUWuIaQO6gQWiAE7AIhMxxYcjCHU5QUkZjCXCqYylwsDpopOCXHZVSEuMoJoTolIyU5GyVAqFwgQnAQKZImEpVTCBCZJT7oFPypSEyWgAbrJR1dmDcS2WV58xXOH9hY4KFALYzMdw04z+c0zNIP8AnN4/sK6Zd9Gj6ei53n/neQf2FraUpUPjfo9yNtbftDNI5tAykf8APMv+FVxqTh20etw0kcfbepv8K0khKR5o4SXN/aRuFdqHQs9tqYKHh58jqZI3NiqDdJZPCcRs7lIwceS0khOUp6KkjKTb5lJxwCc7LpGiuI954bPr9K6jsUN505Wua+4WO4s82gh7CfoPLeUg9Dt7COckLoDuMGspnU1RcBZ7ncKRrWQXCutFNPVRBv0cSOZk47E5whnNki5bG36q4aWu1ektpfTGl5J4rbeJaKtjge8+LRMe7mcwnqMNYSM7gHqcZXQbJxLqbx6QGudSxVc0GkdPW+uqZ6OKQtZWljRC18n57nEern6IDQMYXnCj15qu362OtILvJJqBxe411Q1sz8uaWk+sCM8pwNtu2Fj7fqW9WqzXq0UNZ4VJe2Mirm+G1zpmtdzAcxGWjm3OCM91PCzGWJvnvsdkp9YXuf0Y9b3S71BFLfLnS2e2W9vq09G2MeK8Qx9GhrQBt5ZOTusff6S56S4X6E0npFs8d41nTfOtwnpCWz1he7lgpw5vrcjRuWg4J3K5t/LfUg0IzQ4rmixMqHVIgEDObndgn18c2MjplZOPixr2DSdHpiC9iOgoWGKneKePx4YycmNs3Lzhh6EA7jbpsjhJ7uSOrcV4LlfuOugOG3y6WqqrRSW+3Tz+KXPM7y180hd15uXlOeu2VrHFviNqDWPFDUenbJc56Wy1lwbRNpIHlrKpzHtjbJJ3e7mY0gnoA0BadNxS1pU8QotfTXOE6ghGIqgUkQaz1S3IZy8ucE7kErU4bhWU91jukE7o6yKYVDJh1EgdzB3vzuhRHHG6VnU/SBvNa7inV6ZgulRNbbFS0tsbGZnFj3RRAuc4ZwXc7nbnfZYbgfYv5RccdL0koBp4Kr5bPnoGQtMhz7MtH2rWtW6xv2t74+86hqIJ6t43MFNHA0nuSGAZJ7k5J81NJax1Boa7S3bTNXFSVssLoHSyU8cx5HY5gA8EDOBlOtqQ+BqFLmbVrHilHqa/6jlfpDTUslxlnayvFI41LQXENkD+cjnDQN+XHuW78ALRLebRf9MakfjSepeWjp4pKgxGouEZ8VjYNj6wa0hzsYblmdyAubXLinq662artNTJa46asj8KY0topaeRzcglofHGHAHAzg79FiqzXOqKy42KvdcGQTafjZHbfk0DIW0wY/nGGsABPNuSQSe+UqdUQ8b4aOqaHkdrnird7zq63Qut2jLVU1sFga0/J4G0/qxUrWfmB27u7iCTnJVzofVOtJOGXFTiXfbvXTR1tC220zpZT4T6iZ/KfDb0HI04HKMAHC5jQcTtZW3XdVrajuUUN7q2uZUSMpYmxztd9Jrog3kIOMnbc79VUr+K2uLjY7rZKm6xG33QsM1OykiYyMMBDWxANAibudmY6nuTk4WKWJs3qxXqo0H6KVVX0r3C46mvwjoySSIGU7AXTNB25g7YHGx5T1aFtOrtQaudVcJ+HVBdayPU1TQUhuF2EzjV4qJA4Q+JnmAAAc7ffDQdgvPtdqe9XKwWWw1tU2W22USCigETWiPxHczySBlxJ7nKykvEbV03ECn15Lc2vv8ATOjdFUGBnK3kZyNHIBy4DdsYRwk9y+Z2qSam1t6cstXFOG0VsuHiyzNdj8nRxes4kebo8fFYrhTqZ03FPiDxauBlkpbbb624vY2Qs8V0z+SKPI8wcDywD2XJ7dxF1fatX1+rKK5Rsu9fDJTzzOpYnNcx4Ac0MLeUDYdB/FY6k1XfqLT96sNPWhlBe3xyV7PCbzTlji5uXYyACScDAKOFlcMnt6KOus1dfKz0Y9ZXG91r3wXu70tqt9FnEFK2MeK8Qx9GAAAbeQJyd1b6lt100lw20Do3R7J4rtrCjF1uM9IS2ete92IYA5u/hsG/KDjO5XM/5bahGhWaJFawWNlS6qEAhZzeI7GTz45sbDbKy7OLuv4tJUOl4L4I6CgYYqd4p4/HijJyYxNy84YcYLQdxscjZHCS8bOn8VY7heuPuh+HLbhNUVVnpbdapahspLzM/lfNIXA55sEEnrssBrOsuPE70rJrNS11Q6jlv0dFTtbK7kiZE5sZe0ZwDysc7I3WhV/EjWFy4hU2vau5t+f6aRssVRHTxsa1zenqABp75yDlSPiPqyHiFFryCtp4b5C8vjljpImxsyCDiMN5d+Z3bJJJzndNJi7t1udmtktp1n6TnEHWVzijuVLpqkrLjSU03rsmNMBFCCD1AI5seeFguHF9uV54f8Xr9rG41Ffbai0tY/5XKXtkr5H5hLQTgPBzjHQY7LlNs1pqWz6wk1Zbrkae7Sl5klbEzkkDxhzXR45CwjYtxhNftb37UFtgtVTJS0drp5DNFb7fSx0tO2Q7GTw4wAXduY5ONhgJcId2zq1Fe6vh/wCinQS0kjhdNS3yaoo3udkU0cDQ0ysadubmGxxsSHdWjFjx2uVdHZ+HOmLxWS112ttgZU1lRUPMkpkqHc/K5x3OA0dVy256pvd4tFmtNxqxLRWSF0FDE2NrBExzuZ3QesSdyTkq41hrbUeu7tFc9S1zKqpijbEwsgZEA0ADowDJwBud9k1Hcag00ynorT8mqtfWHTkYJFxroqd5HZhcOc/BvMfgvQdlk/yvaT4uWNlXBSt+fKa70k05xHTU7ZPCc8/oshjB9wwvOunNSXfSd7ZerFPHT18bHxsmfE2TkD2lriA4EA8pIz1GSqVuv14tVtutut1fJTU12gbTVjGY/LRh4eGk9QMgdOo26FDi2OUG3Z363amoZeF3FC92NklLp+12um0tY4n7OMc0pMkjv9ZIfyjv1gOwWqXOOq0RwP0hQ6YiliveujLVVlXT5E8kDHhkNIxw3DSSHOA6nGdlzeHVt9p9Ez6Miqo22Soqm1ssAgZzPmbsHF+ObYDGM4WapOK2uaDRkGkqO8iO203OKc/J4zNTNfnnbFKW87AcnPKR1I6JUyO6dHTuLVDeKvVvC3hZWXCepuVut9JBUvdKXubU1EjebfOcta1oz1wAsbxt4jagv/FTUOktO3Kop7M6dtqfTQSENrXM5Yy6X888zQBnoBt1Oef3DihrS6a6oNb1l0iffLfy/JpxSRBsZa3laeQN5ScdyD28gtdpL1cKHUMV/gnBuMVSKxssjGvHih3PzFpGD62+CMJqI1jfU9VcTWwWW23u/aHnbLqPRMNFp+plkjBfaqXwf56m7B7nvLXSEZbvy46nlnCy92C72e/cPtTXW4WGt1VUwSUt/hLnEytcQ2KY55nRuefPHN1xgFaHRcRtYUGqL1qOnuoNwvjJY7iZYI5I6lshy4OjcCw77jbbsq9r4m6rs9qoLdSSW57LY5z6CWotlPNNROc4vJikcwub6xLu+DuMJcLqg4HVFnr+j1FbNe3S0aqujrndbZIKGSpdIZOdsTQxmHHcjlA67+e62nhhR2/T9JVcR9QXAW2Gje6is0rqY1HPcCzIkEYILhC08+ege6P3Lm1XV1VwrZ66uqJKmpqJHSyzSuLnyPJyXEnqSd8rIXTUt3vFltFmrZojQWeN8dHDFCyMRh5BeTygcznEAlxySradUU4uqR2esgtt09Em8Ulqvkt9Fi1FDWOqJKR1O5njt5SCHOcTkknPtWMulJX2/wBGXQ2l6Nk1TXarvVTc46ZhLi5seIY2hvtcc/eua2jWeoLFpe8aZt9VEy1Xnl+WwSU7JPF5fo+s4Etx1GCMHdZaLirriDRlJpKC8NjtlG1zICKePxomOOXRtl5ecNJ6gHcbHbZRwsnu2dL4gWZ8/GPhvwroKkxyWSht9tkdDIRyTSuEkzgR0OHA5CyVFNR8R/S7vlReJHXCw2eWqrIqCR5dFMKSPkY3lJxgloJ23GfNcZuHEnWNz4hUmvaq6tN/pHskhqGU8bGsLenqBoafbkbq3Ov9Wt1yzWsF1FJe2PL2TUsEcLW5zkCNrQ3B5nZBBzk5zlPhZPA2dX4X6qu1/i4r6r1lXTVVmlsEwrI5nl0Tp5XAU0bWnZpByGAdB0VNl/uWh/RT09SW2Z7Lxqa71NbTzcxLqWKICLnj/NcTsHDccxI3wRyy+a4v1/tTLTUyUtHbGzGo+Q26kjpIHSn+kcyMAOd7TnHbCtqzVt+uMNjgrKtssNhhbBQR+EwNhYH8+MAetl25JyT3RwspY31PSuornqOfjfw44cUN0qYLpR0luhvFzjlPympwPGfG+TqWNbzEjOHF2TnAWrWers+oOLHFjitUUMNdT6bjnr6CmkaHxyTl5ihkeOjg3k5/fg9lyam4k6xpuIkmv2XRrtRSue59U+BjgeZnIfUI5fo7Yxsl0/xF1Zpe/XK9Wi4xsqrpG6KtZNTxyxVDCc4dG5vLjyAG3TpslwtchvHLodTtN11bRejXr/V9+vFfUv1XWU9tpH1U7neN6zjPI0E9CMt22w0jssRqC7XHTnoyaHs7LhUwT3641d1cGTOaWwsAijaMHZpyTjotGunE7XF50zV6cud6+U22rqhVyROp4wQ8NDQ1hDcsYA0AMbgADpjKtLlrrUt40ba9I3GtimtVraWUzPk0YkazOQ0yAc5aD2zjp1wE+FgoO+R0q/0EreF/B/h3LVPhF7qX3ao5nk+E2omEURAPTDC4+8lbVVVd2Z6YVj0lpqaa2WXTlfDRUtFA8sihpomB073NGx5hzlzj1zuVw7Ueu9SapprPBeK1krLPTspaTwoGRFjGDDcuaAXEADcn+Kv7txU1teqeqZWXKBtRWwCmrK6Ckiiq6yIAAMlma0PeMAAjO+N8pcLH3TR1vR98s1hvPGziJa6VkthhZJQ0NM1xbDO6onIY3A+rgZ/VccYysFf9RXyf0VoJdQXSe41Wo9ROfTMmdlsEFOwAiJvRjebADWgADYLkMOo7zBpCo0nFVhlnqaplbNAI25fKxvK0l2ObAHbOFe1utNRXDRls0fVVzX2a1ue6mgELGlpc4uOXgcx3JOCcJ8I1jbds14A91u1s1HoSltFLTXPh8bhWRsDZakXKSPxXfncoGB7lpSKtqzshJx5fU3x2puHBHq8Mnj3XiX+5W0t+0E8fk+H0sf8A1xKf7K0xEeSOE172XgvcvobM+8aPP0NGzN/61kP9lWslx04/+a01LH/1i8/2Fg0QcdE6H30vBf8AmP0MhJVWlx/J2mRnvq3H+yrDqTgYHkhhEHB2QQ5OXP5JfIiiOMnKnQpgTBCIRJLjkqBIpEwiEznFwAPZAIKSDg46IgI8x5OXsoEFJBAPVTCdr3NBaOh6qBBaRAPJEIsc5juZqiCzMpSFV5cJcLnOmikRslwqpal5UxNFMhAhOQlKCRcIEbJkpTJoQKJsKYTJoTCUhOQggTQmNkCmKUhMkUoe9OlIQSxUruiYhKQmSIlIVTlSnCCWimQkIVXCBamQ0USEvKqxaUMIJopcqBCq8qhagVFHlQwqpahhAqKeECFW5UpagVFPCGFVxsl5UxUJhAhVOVTlQKingqYT4RxlAUUsIYVTCBagVCYUwnwpyoFQmEMJ8KYQKhMIYVTCBCBcIuFMI4UwgKBhDCbCmEBQEMI49iKBUKoiphAUABHCKmEwoCmE2EEDoBG6GE2FMIFQuFMJsKYQFC4RwjhTogdARxuoogdAUTKYQFAwoijhA6AmAUwoEx0HCnRRHthBQMo9lAjnbCAAoAjhEHBygYERuiiNjkIKSAiAj1OSiPNIpIXcHCIGUziXHJUATKSIAimLi7APZDCRSIOnRMAmBPJy9kEFpDAbKYTMe4NIHQqDCC0QA9hlHBTseY3czUM5OSgqjOEJMYVXCBAXOddFIhLhVCEMIE0UnBJhViNkhCZLRTwgQqhCXCCaKaBTEboEJksQjKUhVcIEJktFLG6GFUIQwglopFTCctSkJk0IQlwqhCVBIpGyp75VXCXlTJaEwhhVMIYQKimQhyqoQhhAqKeEMKoQhhMVFMhAhVCEMIJoTCGE+EMIFQhCHKFUwphMVFLCmFU5UMICinhTCfCmECoTCGFUwlIQKhCPJAhPhTCBUU8KYT4QwmFC4QwnwpgICinhTCbCmEE0LhTCbChG6AoVBNhEhAqEwomwh3QKgKIqYQFEQwmUQOhVEcIhAUDCmE2EEwoCmFMJkh0JhHsjhQhAqFRRwphA6BhMFBsogZOqPZRTqmAEVEc7YQAEQFE2dsIGBRRMCQgoARCCIJBBCBhRCmSd1B1QVQcIhFx5jkqBItIKCdxLgM9kMIKIOiYBHmPJydlAgpBA9iITNeWtLexQQWH4I9U0bix3MPvRxk5KC0jPY8kvKquMJSFzHbRTI2SKqRkJMboJaKZCUhVSkKZLRTISkbqrjZKQmS0UiEFUwhhMihMJCqpCUhAqKeNkCMJ8YQKZNFMpSFUISkIIaEISlqq4QITFRTxshhPgd0CEE0IhhPhQhAUU8IFVMJSEyWilhHCfCGNkyaEIQwqmECECEIQ5U6PZAUU8JSFUOEpCBNCIEJ8IEIFQmFMJsKIFQuECE6CYUU1MJ8KY3QKhMIEJygUCEwgU2FMBMQuEE2ECECoVTCbCmEBQuECmUwgVC91MI4UQKgYQATdlEBQpCiZBAAwiiogAKBHsogAEIqKIAHdRFT4IAHZRFBAEURA3UQBAiojnKYxcKYTYRzkYQFCoqIg4GEDIjjyUwi1xb0SKBhEBED2IjIOQmVQEceSPfKI2OQkUkQAjqFAnc4uOShhBSJuFE5eXAA9kMIKIEwCmTy8vZEILRACU2EzXEAtHdDCRaCOmwRBTRuLHZCB3OSmUjYyEpaqiUrlO4pkJSN1UQxtlMRSISkKrhLjJTE0U8JSFWICXCCKKOEMBVXBJjKZLQmEpG6q43SkJk0UiEMYVTCBGUE0UiNkpCqkJThMlopkBKQqiGEElPugqhG6CYqEwhhOgUCEwlKqYQwmTRTwphPhKUCFQIT42SnZMkXCnZPshhAUJjCBCcoYQTQmEMJ1MbIApkJVUPRLhBLBjKBCYI9UCKeFMJyEqAFKVO5DGyYmKUMJsKIEIphNhTCAoQhAhVClPVMQpQTYQIQICGEVECBhRMggAKYRKnZAUDCGEyCBEwphFRAxcKYymUQAMKYTIIAGEMJuiHZMQFEyHtQBEUExdnqkMCiiOcgBMCBHGVAm5iAR5oKBhEBBM1xHRIoig67KYTNPI7IQURRQuySUWkg5QNBCZQuLjkqILSJjHUIpnOLmgHslz7EiggZTgKB55OTsiCmUiAHyRHVMHFrS0d0AkWg48kdkzHlhy3ql3JJKCj//Z",
         "icon.jpg": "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"}
FULL = '<img class="brandfull" src="/brand/full.jpg" alt="MarkFlow - Smart Examination Marks Automation">'
ICON = '<img class="logo" src="/brand/icon.jpg" alt="MarkFlow logo">'
CSS = """<link rel="icon" href="/brand/icon.jpg"><style>.brandfull{display:block;width:100%;border-radius:14px}.logo{object-fit:cover;border-radius:10px}
.top .brandfull{max-width:380px;box-shadow:0 14px 34px #0007}form.login{max-width:360px;margin:6vh auto}</style>"""
LOGIN = LOGIN.replace(MARK + "<h1>MarkFlow</h1>", FULL) + CSS
REGISTER = REGISTER.replace(MARK + "<h1>MarkFlow</h1>", FULL) + CSS
PAGE = PAGE.replace(MARK, ICON) + CSS
a = WELCOME.find('<div class="top">')
b = WELCOME.find("</div>", a) + 6
WELCOME = WELCOME[:a] + '<div class="top">' + FULL + "</div>" + WELCOME[b:] + CSS
_old_form_page = form_page


def form_page(title, fields):
    return _old_form_page(title, fields).replace(MARK + "<h1>MarkFlow</h1>", FULL) + CSS


@app.get("/brand/<name>")
def brand(name):
    if name not in BRAND:
        return "Not found", 404
    return send_file(io.BytesIO(base64.b64decode(BRAND[name])), mimetype="image/jpeg", max_age=86400)


# Admin page: the staff account whose email is ADMIN_EMAIL
def is_admin():
    admin = os.getenv("ADMIN_EMAIL", "").strip().lower()
    if SIMPLE or not admin or not session.get("user"):
        return False
    return bool(query("SELECT 1 FROM staff_accounts WHERE username=? AND email=?", (session["user"], admin)))


app.context_processor(lambda: {"is_admin": is_admin()})
PAGE = PAGE.replace('<a href="/logout" id="bye">', '{% if is_admin %}<a href="/admin">🛡 Admin</a>{% endif %}<a href="/logout" id="bye">', 1)


@app.before_request
def removed_staff():   # a deleted account is logged out at once
    if not SIMPLE and session.get("user") and not query("SELECT 1 FROM staff_accounts WHERE username=?", (session["user"],)):
        session.clear()
        return redirect("/login")


ADMIN = STYLE + """<header><h1>MarkFlow Admin</h1><a class="b" href="/">Back to dashboard</a></header><main>
<h2>Staff accounts ({{ rows|length }})</h2>{% for u, n, e in rows %}<div class="card"><b>{{ n }}</b><span>{{ u }}</span><span style="overflow-wrap:anywhere">{{ e }}</span>
{% if u != session['user'] %}<form method="post" onsubmit="return confirm('Delete this account?')"><input type="hidden" name="user" value="{{ u }}"><button>Delete</button></form>
{% else %}<span>Admin (you)</span>{% endif %}</div>{% endfor %}</main>"""


@app.route("/admin", methods=["GET", "POST"])
def admin():
    if not is_admin():
        return "Admins only.", 403
    if request.method == "POST":
        if request.form["user"] != session["user"]:
            query("DELETE FROM staff_accounts WHERE username=?", (request.form["user"],))
        return redirect("/admin")
    return render_template_string(ADMIN, rows=query("SELECT username, name, email FROM staff_accounts ORDER BY name", many=True))


# Wow features: live scanner, celebration, WhatsApp share
PAGE += """<style>#live{position:fixed;inset:0;z-index:20;background:#12040ae8;display:none;place-content:center;justify-items:center;gap:14px;color:#fff;padding:16px;text-align:center}
#live.on{display:grid}.frame{position:relative;border:3px solid #ff5c8a;border-radius:14px;overflow:hidden;box-shadow:0 0 50px #ff2e6388}
.frame img{display:block;max-height:55vh;max-width:86vw}.frame:after{content:"";position:absolute;left:0;right:0;top:0;height:5px;background:#ff2e63;box-shadow:0 0 30px 14px #ff2e6399;animation:laser 1.6s ease-in-out infinite alternate}
@keyframes laser{to{top:calc(100% - 5px)}}#found{font:700 20px monospace;color:#7dffb0;min-height:84px;white-space:pre-line}
.bit{position:fixed;top:-12px;width:9px;height:15px;z-index:30;pointer-events:none;animation:fall 2.6s ease-in forwards}@keyframes fall{to{transform:translateY(105vh) rotate(720deg)}}</style>
<div id="live"><h2>AI is reading the booklet</h2><div class="frame"><img id="liveimg" alt="Booklet being scanned"></div><div id="liveno"></div><div id="found"></div></div><script>
(()=>{let list=[],timer,made=0;const note=document.getElementById('status'),calm=matchMedia('(prefers-reduced-motion:reduce)').matches;
const party=()=>{if(calm)return;for(let i=0;i<90;i++){const b=document.createElement('i');b.className='bit';b.style.cssText='left:'+Math.random()*100+'vw;background:'+['#ff2e63','#ffd166','#7dffb0','#8ecbff'][i%4]+';animation-delay:'+Math.random()*.6+'s';document.body.append(b);setTimeout(()=>b.remove(),3400)}};
files.addEventListener('change',()=>{list=[...files.files];if(!list.length)return;made=0;found.textContent='';live.classList.add('on')});
new MutationObserver(()=>{const m=note.textContent.match(/^Reading (\\d+) of (\\d+)/);if(m&&list[m[1]-1]){liveimg.src=URL.createObjectURL(list[m[1]-1]);liveno.textContent='Booklet '+m[1]+' of '+m[2]}}).observe(note,{childList:true,characterData:true,subtree:true});
new MutationObserver(ch=>{for(const x of ch)for(const c of x.addedNodes){if(!list.length)return;made++;const v=k=>c.querySelector('[data-k='+k+']').value||'-';
const text='Roll No : '+v('roll_number')+'\\nSubject : '+v('subject_code')+'\\nTotal   : '+v('total_marks');let i=0;clearInterval(timer);timer=setInterval(()=>{found.textContent=text.slice(0,++i);if(i>=text.length)clearInterval(timer)},22)}}).observe(cards,{childList:true});
new MutationObserver(()=>{if(!document.body.classList.contains('busy')&&live.classList.contains('on'))setTimeout(()=>{live.classList.remove('on');list=[];if(made)party()},1500)}).observe(document.body,{attributes:true,attributeFilter:['class']});
const wa=document.createElement('button');wa.type='button';wa.textContent='Share on WhatsApp';copy.after(wa);
wa.onclick=()=>{const t=[...stats.querySelectorAll('.stat')].map(x=>x.firstChild.textContent+': '+x.querySelector('b').textContent).join('\\n');window.open('https://wa.me/?text='+encodeURIComponent('MarkFlow - '+(exam.value||'Test')+'\\n'+t),'_blank')}})();
</script>"""


# Version two: new landing page, camera, question analysis, report card, timer, Tamil voice
WELCOME = r"""<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>MarkFlow</title>
<link rel="icon" href="/brand/icon.jpg"><link href="https://fonts.googleapis.com/css2?family=Fraunces:ital,wght@0,700;1,500&family=DM+Sans:wght@400;700&display=swap" rel="stylesheet">
<style>*{box-sizing:border-box}body{margin:0;font-family:'DM Sans',sans-serif;background:#fffaf7;color:#2b0d1b}nav,section,footer{max-width:1100px;margin:auto;padding:18px 22px}
nav{display:flex;align-items:center;gap:10px;font:700 24px Fraunces,serif}nav img{width:44px;height:44px;border-radius:12px;object-fit:cover}
a.btn{background:#7d1f45;color:#fff;text-decoration:none;padding:13px 24px;border-radius:40px;font:700 15px 'DM Sans';display:inline-block;transition:.2s}a.btn:hover{transform:translateY(-3px);box-shadow:0 12px 24px #7d1f4555}nav a.btn{margin-left:auto}
.hero{display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:40px;align-items:center;padding-top:40px;padding-bottom:50px}
h1{font:700 clamp(40px,6vw,68px)/1.05 Fraunces,serif;margin:0 0 16px}h1 em{color:#c8173f;font-weight:500}#quote{min-height:52px;font:italic 500 19px Fraunces,serif;color:#7d1f45;transition:opacity .4s}
.stage{background:linear-gradient(140deg,#2b0d1b,#7d1f45);border-radius:28px;height:380px;position:relative;overflow:hidden;box-shadow:0 30px 60px #7d1f4540}
.paper,.sheet{position:absolute;background:#fff;border-radius:12px;padding:16px;font:700 14px monospace;width:210px}.paper{left:7%;top:38px;transform:rotate(-6deg)}
.paper b{display:block;color:#c8173f;font:italic 700 24px 'Segoe Print',cursive}.paper:after{content:"";position:absolute;left:0;right:0;top:0;height:4px;background:#ff2e63;box-shadow:0 0 20px 9px #ff2e6370;animation:scan 4s infinite}
.sheet{right:7%;bottom:34px;transform:rotate(4deg)}.sheet div{display:flex;justify-content:space-between;border-bottom:1px solid #eee;padding:7px 0;opacity:0;animation:row 4s infinite}
.sheet div:nth-child(3){animation-delay:.4s}.sheet div:nth-child(4){animation-delay:.8s}@keyframes scan{55%,100%{top:100%}}@keyframes row{0%,25%{opacity:0;transform:translate(-40px,-30px)}45%,92%{opacity:1;transform:none}}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(250px,1fr));gap:16px}.grid div{background:#fff;border:1px solid #f0d5dc;border-radius:18px;padding:20px;transition:.25s}
.grid div:hover{background:#7d1f45;color:#fff;transform:translateY(-6px)}.grid b{display:block;font:700 20px Fraunces,serif;margin-bottom:6px}footer{text-align:center;color:#7d1f45;padding-top:40px}
@media(prefers-reduced-motion:reduce){*,*:after{animation:none!important;opacity:1}}</style>
<nav><img src="/brand/icon.jpg" alt="">MarkFlow<a class="btn" href="/login">Staff login</a></nav>
<section class="hero"><div><h1>Correct once.<br><em>Never type twice.</em></h1><p id="quote">AI reads it. You approve it.</p><a class="btn" href="/login">Start scanning →</a></div>
<div class="stage" aria-label="A booklet turning into a mark sheet"><div class="paper">ANSWER BOOKLET<br>Roll No: 04<br>Subject: CS101<b>41 / 50</b></div><div class="sheet">MARK REPORT<div><span>Roll No</span><span>04</span></div><div><span>Subject</span><span>CS101</span></div><div><span>Total</span><span>41 ✓</span></div></div></div></section>
<section class="grid"><div><b>Point and capture</b>Use your camera or upload a whole bundle of photos.</div><div><b>Check, then trust</b>Totals that do not add up are flagged for you.</div><div><b>See weak questions</b>Find where the class lost the most marks.</div>
<div><b>One-click report card</b>Open any student and print their card.</div><div><b>Hear it in Tamil or English</b>Check marks without looking away from the paper.</div><div><b>Word · PDF · Excel</b>Download with the college logo.</div></section>
<footer>“Your evening is worth more than data entry.”</footer>
<script>const q=['AI reads it. You approve it.','Put the red pen down. The typing is done.','நீங்க திருத்துங்க, டைப் பண்றது எங்க வேலை.','Less typing. More teaching.'];let i=0;
setInterval(()=>{quote.style.opacity=0;setTimeout(()=>{quote.textContent=q[++i%q.length];quote.style.opacity=1},400)},3500)</script>"""

PAGE += r"""<style>.modal{position:fixed;inset:0;z-index:25;background:#12040ad9;display:none;place-content:center;justify-items:center;gap:10px;padding:16px}.modal.on{display:grid}
#cam video{max-width:90vw;max-height:65vh;border-radius:14px;border:3px solid #ff5c8a}#slip{background:#fff;color:#2b0d1b;border-radius:16px;padding:24px;width:min(420px,90vw);border-top:10px solid #922E50;overflow-wrap:anywhere}
#qa .row span{width:90px}#qa .weak i{background:#c8173f}#body tr{cursor:pointer}@media print{body>*:not(.modal.on){display:none!important}.modal.on{position:static;background:none}.modal button{display:none}}</style>
<div class="modal" id="cam"><video autoplay playsinline muted></video><div><button type="button" id="snap">Capture</button><button type="button" id="camx">Close camera</button></div></div>
<div class="modal" id="rc"><div id="slip"></div><div><button type="button" onclick="print()">Print card</button><button type="button" onclick="rc.classList.remove('on')">Close</button></div></div><script>
(()=>{const el=(t,x)=>{const e=document.createElement(t);if(x!=null)e.textContent=x;return e};
[cam,rc].forEach(m=>document.body.append(m));
const open=el('button','📸 Live camera scan');open.type='button';files.parentNode.before(open);
const video=cam.querySelector('video');let stream,n=0;
const stop=()=>{stream&&stream.getTracks().forEach(t=>t.stop());cam.classList.remove('on')};camx.onclick=stop;
open.onclick=async()=>{try{stream=await navigator.mediaDevices.getUserMedia({video:{facingMode:'environment',width:{ideal:1920}}});video.srcObject=stream;cam.classList.add('on')}catch(e){alert('Camera not available. Allow camera access, or upload a photo.')}};
snap.onclick=()=>{if(!video.videoWidth||files.disabled)return;const c=el('canvas');c.width=video.videoWidth;c.height=video.videoHeight;c.getContext('2d').drawImage(video,0,0);
c.toBlob(b=>{const dt=new DataTransfer();dt.items.add(new File([b],'camera-'+Date.now()+'.jpg',{type:'image/jpeg'}));files.files=dt.files;stop();files.dispatchEvent(new Event('change'))},'image/jpeg',.92)};
const timing=el('p');timing.style.fontWeight=700;cards.before(timing);let t0=0,before=0;
files.addEventListener('change',()=>{t0=performance.now();before=cards.children.length});
new MutationObserver(()=>{if(t0&&!document.body.classList.contains('busy')){const k=cards.children.length-before;if(k>0)timing.textContent='⏱ '+k+' sheet(s) read in '+((performance.now()-t0)/1000).toFixed(1)+' seconds';t0=0}}).observe(document.body,{attributes:true,attributeFilter:['class']});
const panel=el('div');panel.className='panel';panel.innerHTML='<h3>📈 Question-wise analysis</h3><small>Average, compared with the best mark seen for that question. Red is the weakest.</small><div id="qa"></div>';dash.append(panel);
function analyse(){const Q={};for(const r of data())for(const p of r.marks.split(',')){const j=p.lastIndexOf(':');if(j<0)continue;const m=Number(p.slice(j+1));if(!isNaN(m))(Q[p.slice(0,j).trim()]??=[]).push(m)}
const list=Object.entries(Q).map(([k,a])=>{const avg=a.reduce((x,y)=>x+y,0)/a.length,top=Math.max(...a);return [k,avg,top?avg/top:0]});const low=Math.min(...list.map(x=>x[2]));
qa.replaceChildren(...list.map(([k,avg,f])=>{const d=el('div');d.className='row'+(f===low&&f<1?' weak':'');d.append(el('span','Q '+k));const bar=el('i');bar.style.width=f*60+'%';d.append(bar,document.createTextNode(avg.toFixed(1)));return d}))}
function voices(){for(const c of cards.children){if(c.dataset.ta)continue;c.dataset.ta=1;const b=el('button','🔊 தமிழ்');b.type='button';
b.onclick=()=>{const v=speechSynthesis.getVoices().find(v=>v.lang.startsWith('ta'));if(!v)return alert('This device has no Tamil voice. Add one in your device speech settings.');
const u=new SpeechSynthesisUtterance('ரோல் நம்பர் '+c.querySelector('[data-k=roll_number]').value+'. மொத்த மதிப்பெண் '+c.querySelector('[data-k=total_marks]').value);u.voice=v;u.lang=v.lang;speechSynthesis.cancel();speechSynthesis.speak(u)};
c.querySelector('button').parentNode.append(b)}}
new MutationObserver(()=>{voices();analyse()}).observe(cards,{childList:true});cards.addEventListener('input',analyse);voices();analyse();
body.addEventListener('click',e=>{const tr=e.target.closest('tr');if(!tr)return;const r=data().find(r=>r.register_number===tr.cells[0].textContent&&r.roll_number===tr.cells[1].textContent);if(!r)return;
slip.replaceChildren(el('h2','Student Report Card'),...[['Test',exam.value],['Name',r.student_name],['Register No',r.register_number],['Roll No',r.roll_number],['Subject',r.subject_code+' '+r.subject_name],['Question marks',r.marks],['Total',r.total_marks+(r.max_marks?' / '+r.max_marks:'')]].map(([k,v])=>el('p',k+': '+(v||'-'))));rc.classList.add('on')})})();
</script>"""


# Landing v3
WELCOME = r"""<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>MarkFlow - Exam marks without retyping</title>
<link rel="icon" href="/brand/icon.jpg"><link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;600;800&display=swap" rel="stylesheet">
<style>*{box-sizing:border-box}body{margin:0;font-family:'Plus Jakarta Sans','Segoe UI',sans-serif;background:#fff;color:#1c1017}.w{max-width:1120px;margin:auto;padding:0 24px}
.top{background:radial-gradient(900px 500px at 50% 0,#8a1f4d,transparent),#16070f;color:#fff;text-align:center;padding-bottom:1px}
nav{display:flex;align-items:center;gap:10px;padding:18px 0;font-weight:800;font-size:20px}nav img{width:38px;height:38px;border-radius:10px;object-fit:cover}nav a{margin-left:auto}
a.b{display:inline-block;background:#fff;color:#16070f;text-decoration:none;font:600 15px 'Plus Jakarta Sans';padding:12px 24px;border-radius:10px;transition:.2s}a.b:hover{transform:translateY(-2px);box-shadow:0 10px 30px #ff5c8a66}
.tag{display:inline-block;margin-top:46px;border:1px solid #ffffff30;border-radius:30px;padding:6px 14px;font-size:13px;color:#ffc2d4}
h1{font-size:clamp(38px,6.4vw,74px);line-height:1.08;letter-spacing:-.03em;margin:20px 0;font-weight:800}h1 span{background:linear-gradient(90deg,#ff5c8a,#ffc27a);-webkit-background-clip:text;color:transparent}
.sub{max-width:580px;margin:0 auto 28px;color:#e4c9d3;font-size:18px;line-height:1.6}
.app{margin:52px auto -90px;max-width:940px;background:#fff;color:#1c1017;border-radius:16px;overflow:hidden;text-align:left;box-shadow:0 40px 90px #0009,0 0 0 8px #ffffff14;position:relative}
.bar{background:#f3eef1;padding:11px 14px;display:flex;gap:7px}.bar i{width:11px;height:11px;border-radius:50%;background:#d8cbd2}
.in{display:grid;grid-template-columns:170px 1fr}.side{background:#42152A;color:#e7a6b8;padding:16px;font-size:13px;line-height:2.6}.side b{color:#fff}.main{padding:18px;min-width:0}
.k{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}.k div{border:1px solid #eee3e8;border-radius:10px;padding:10px;font-size:12px;color:#7a6570}.k b{display:block;font-size:24px;color:#1c1017}
table{width:100%;border-collapse:collapse;font-size:13px;margin-top:12px}td,th{padding:9px;border-bottom:1px solid #f0e8ec;text-align:left}.ok{color:#11794a;font-weight:600}.no{color:#b26a00;font-weight:600}
h2{font-size:32px;letter-spacing:-.02em;text-align:center;margin:0 0 30px}.g{display:grid;grid-template-columns:repeat(3,1fr);gap:18px}.g div{border:1px solid #eee3e8;border-radius:16px;padding:24px;line-height:1.6;color:#6b5560;transition:.2s}
.g div:hover{border-color:#c8174f;box-shadow:0 14px 34px #42152a18;transform:translateY(-4px)}.g b{display:block;color:#1c1017;font-size:17px;margin:10px 0 4px}.g em{font-style:normal;font-size:26px}
.end{margin:80px auto 30px;background:#16070f;color:#fff;border-radius:22px;padding:50px 24px;text-align:center}.end h2{margin-bottom:22px}
@media(max-width:760px){.in{grid-template-columns:1fr}.side{display:none}.g{grid-template-columns:1fr}.main{overflow-x:auto}}</style>
<div class="top"><div class="w"><nav><img src="/brand/icon.jpg" alt="">MarkFlow<a class="b" href="/login">Staff login</a></nav>
<span class="tag">Built for answer booklet mark entry</span><h1>Correct once.<br><span>Never type twice.</span></h1>
<p class="sub">Photograph the booklet front page. AI fills in the marks, you check them, and your report is ready in Word, PDF or Excel.</p><a class="b" href="/login">Start scanning →</a>
<div class="app" aria-label="Sample preview of the dashboard"><div class="bar"><i></i><i></i><i></i></div><div class="in"><div class="side"><b>MarkFlow</b><br>Dashboard<br>Scan booklets<br>Records</div>
<div class="main"><small>Sample preview</small><div class="k"><div>Sheets<b>3</b></div><div>Average<b>36.0</b></div><div>To check<b>1</b></div></div>
<table><tr><th>Roll No<th>Subject<th>Total<th>Status</tr><tr><td>01<td>CS101<td>41<td class="ok">✓ Total matches</tr><tr><td>02<td>CS101<td>38<td class="ok">✓ Total matches</tr><tr><td>03<td>CS101<td>29<td class="no">! Check the paper</tr></table></div></div></div></div></div>
<section class="w" style="padding-top:170px"><h2>Everything after the red pen</h2><div class="g">
<div><em>📸</em><b>Camera or bulk upload</b>Capture one booklet or select a whole bundle.</div><div><em>✅</em><b>Totals checked</b>Marks that do not add up are flagged.</div><div><em>📈</em><b>Weak questions</b>See where the class lost marks.</div>
<div><em>🪪</em><b>Student report card</b>Open a record and print it.</div><div><em>🔊</em><b>Read aloud</b>English, or Tamil where your device has the voice.</div><div><em>📄</em><b>Three formats</b>Word, PDF and Excel with the college logo.</div></div>
<div class="end"><h2>Less typing. More teaching.</h2><a class="b" href="/login">Open MarkFlow</a></div></section>"""


# Three steps hero
_a = WELCOME.index('<div class="app"')
_b = WELCOME.index('</div></div>\n<section', _a)
WELCOME = WELCOME[:_a] + """<div class="steps"><div><b>01</b><h3>Capture</h3><p>Use the camera or choose many photos.</p></div>
<div><b>02</b><h3>Check</h3><p>See the marks AI read and correct them.</p></div>
<div><b>03</b><h3>Download</h3><p>Take the report as Word, PDF or Excel.</p></div></div>""" + WELCOME[_b:]
WELCOME = WELCOME.replace("Correct once.<br><span>Never type twice.</span>", "From red ink<br><span>to ready report.</span>")
WELCOME = WELCOME.replace("padding-top:170px", "padding-top:80px")
WELCOME += """<style>.top{padding-bottom:64px}.steps{display:grid;grid-template-columns:repeat(3,1fr);margin-top:64px;border-top:1px solid #ffffff26;text-align:left}
.steps div{padding:26px 24px 0}.steps div+div{border-left:1px solid #ffffff26}.steps b{font-size:44px;font-weight:800;color:#ff7a93}.steps h3{margin:6px 0;font-size:20px}.steps p{margin:0;color:#d9bcc7;line-height:1.6}
@media(max-width:760px){.steps{grid-template-columns:1fr}.steps div+div{border-left:0}}</style>"""


# Landing quotes
WELCOME = WELCOME.replace('<p class="sub">', '<p class="say">Your red pen has done its job. Leave the typing to us.</p><p class="sub">', 1)
WELCOME = WELCOME.replace("Less typing. More teaching.", "Go grab a tea. We'll handle the typing. ☕", 1)
WELCOME += "<style>.say{font-size:clamp(19px,2.4vw,24px);font-weight:600;color:#fff;margin:0 auto 14px}</style>"


# Elsa landing: one screen with a talking pen character
WELCOME = r"""<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>MarkFlow - meet Elsa</title>
<link rel="icon" href="/brand/icon.jpg"><link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;600;800&display=swap" rel="stylesheet">
<style>*{box-sizing:border-box}body{margin:0;min-height:100vh;display:flex;flex-direction:column;font-family:'Plus Jakarta Sans','Segoe UI',sans-serif;color:#fff;background:radial-gradient(700px 600px at 75% 45%,#a3255a,transparent 70%),#16070f;overflow-x:hidden}
nav{display:flex;align-items:center;gap:10px;padding:16px 6vw;font-weight:800;font-size:20px}nav img{width:38px;height:38px;border-radius:10px;object-fit:cover}nav a{margin-left:auto}
.b{display:inline-block;background:#fff;color:#16070f;text-decoration:none;font-weight:600;padding:12px 24px;border-radius:40px;transition:.2s}.b:hover{transform:translateY(-3px);box-shadow:0 12px 30px #ff5c8a88}
main{flex:1;display:grid;grid-template-columns:1.1fr 1fr;align-items:center;gap:20px;padding:0 6vw}
h1{font-size:clamp(34px,min(5.4vw,9vh),76px);line-height:1.08;letter-spacing:-.03em;margin:0 0 2vh}h1 span{background:linear-gradient(90deg,#ff5c8a,#ffc27a);-webkit-background-clip:text;color:transparent}
.p{font-size:clamp(15px,2.4vh,20px);color:#ecd0da;max-width:520px;margin:0 0 3vh;line-height:1.6}.chips{display:flex;gap:8px;flex-wrap:wrap;margin-top:3vh}.chips i{font-style:normal;font-size:13px;border:1px solid #ffffff30;border-radius:30px;padding:7px 13px}
.stage{position:relative;height:min(72vh,560px);display:flex;flex-direction:column;align-items:center;justify-content:flex-end}
.say{background:#fff;color:#16070f;font-weight:800;padding:14px 20px;border-radius:22px;position:relative;max-width:300px;text-align:center;min-height:52px;animation:pop .4s}
.say:after{content:"";position:absolute;left:50%;bottom:-11px;margin-left:-11px;border:11px solid transparent;border-bottom:0;border-top-color:#fff}
svg{height:78%;max-width:100%;cursor:pointer;overflow:visible}.bob{animation:bob 2.4s ease-in-out infinite alternate}.arm{transform-origin:158px 282px;animation:wave .6s ease-in-out infinite alternate}
.eye{transform-box:fill-box;transform-origin:center;animation:blink 4s infinite}.jump{animation:jump .7s}.sh{animation:sh 2.4s ease-in-out infinite alternate;transform-origin:200px 462px}
.fly{position:absolute;width:52px;height:66px;border-radius:7px;background:#fff repeating-linear-gradient(transparent 0 11px,#e7a6b8 11px 14px);opacity:0;animation:fly 4.5s infinite}
@keyframes bob{to{transform:translateY(-14px)}}@keyframes wave{from{transform:rotate(-14deg)}to{transform:rotate(22deg)}}@keyframes blink{0%,94%,100%{transform:scaleY(1)}97%{transform:scaleY(.08)}}
@keyframes jump{30%{transform:translateY(-60px) rotate(-8deg)}60%{transform:translateY(0) rotate(6deg)}}@keyframes sh{to{transform:scale(.8)}}@keyframes pop{from{transform:scale(.6);opacity:0}}
@keyframes fly{0%{opacity:0;transform:translate(0,0) rotate(-20deg)}25%{opacity:.9}80%{opacity:0;transform:translate(var(--x),var(--y)) rotate(40deg) scale(.3)}100%{opacity:0}}
footer{text-align:center;padding:12px;color:#c9a3b2;font-size:14px}
@media(max-width:800px){main{grid-template-columns:1fr;text-align:center}.chips{justify-content:center}.p{margin-inline:auto}.stage{height:46vh;order:-1}}
@media(prefers-reduced-motion:reduce){*,*:after{animation:none!important}}</style>
<nav><img src="/brand/icon.jpg" alt="">MarkFlow<a class="b" href="/login">Staff login</a></nav>
<main><div><h1>From red ink<br><span>to ready report.</span></h1><p class="p">Your red pen has done its job. Leave the typing to us.</p><a class="b" href="/login">Start scanning →</a>
<div class="chips"><i>📸 Camera and bulk upload</i><i>✅ You check every mark</i><i>📄 Word · PDF · Excel</i></div></div>
<div class="stage"><span class="fly" style="left:0;top:20%;--x:180px;--y:120px"></span><span class="fly" style="right:0;top:12%;--x:-180px;--y:170px;animation-delay:1.5s"></span><span class="fly" style="left:6%;bottom:16%;--x:170px;--y:-90px;animation-delay:3s"></span>
<div class="say" id="say" aria-live="polite">Hi! I'm Elsa 👋</div>
<svg id="elsa" viewBox="0 0 400 480" role="img" aria-label="Elsa, a small girl waving hello and holding a red pen">
<ellipse class="sh" cx="200" cy="462" rx="90" ry="12" fill="#0007"/><g class="bob"><g id="body">
<g fill="#24121a"><circle cx="92" cy="186" r="38"/><circle cx="308" cy="186" r="38"/><circle cx="80" cy="228" r="23"/><circle cx="320" cy="228" r="23"/></g>
<path d="M172 380v62M228 380v62" stroke="#d99a73" stroke-width="20" stroke-linecap="round"/><path d="M172 424v18M228 424v18" stroke="#fff" stroke-width="22"/>
<path d="M174 450h-24M226 450h24" stroke="#ff5c8a" stroke-width="22" stroke-linecap="round"/>
<g class="arm"><path d="M158 282Q105 272 88 212" fill="none" stroke="#d99a73" stroke-width="18" stroke-linecap="round"/><circle cx="87" cy="204" r="16" fill="#d99a73"/></g>
<path d="M156 262h88l46 130q-90 28-180 0z" fill="#b3245c"/><path d="M114 380q86 27 172 0" fill="none" stroke="#ffc27a" stroke-width="8"/>
<path d="M172 260l28 28 28-28z" fill="#fff"/><circle cx="200" cy="306" r="5" fill="#ffc27a"/><circle cx="200" cy="330" r="5" fill="#ffc27a"/>
<path d="M242 282q40 14 46 62" fill="none" stroke="#d99a73" stroke-width="18" stroke-linecap="round"/>
<path d="M276 372l38-70" stroke="#e0204f" stroke-width="16" stroke-linecap="round"/><path d="M314 302l6-11" stroke="#ffc27a" stroke-width="12"/><circle cx="289" cy="348" r="15" fill="#d99a73"/>
<ellipse cx="200" cy="170" rx="98" ry="100" fill="#e8ad85"/>
<path d="M102 178C88 30 312 30 298 178Q280 112 238 98Q200 150 112 140z" fill="#24121a"/>
<g fill="#ff5c8a"><path d="M114 128l-30-20v40zM114 128l30-20v40zM286 128l-30-20v40zM286 128l30-20v40z"/><circle cx="114" cy="128" r="10"/><circle cx="286" cy="128" r="10"/></g>
<g class="eye"><circle cx="164" cy="184" r="23" fill="#fff"/><circle class="dot" cx="164" cy="186" r="13" fill="#2b1420"/></g><g class="eye"><circle cx="236" cy="184" r="23" fill="#fff"/><circle class="dot" cx="236" cy="186" r="13" fill="#2b1420"/></g>
<path d="M174 228q26 30 52 0z" fill="#8a1f3d"/><circle cx="138" cy="220" r="13" fill="#ff8fab" opacity=".7"/><circle cx="262" cy="220" r="13" fill="#ff8fab" opacity=".7"/></g></g></svg></div></main>
<footer>Go grab a tea. We'll handle the typing. ☕</footer>
<script>(()=>{window.speechSynthesis&&speechSynthesis.getVoices();window.speechSynthesis&&speechSynthesis.getVoices();const lines=["Hi! I'm Elsa 👋",'Red pen done? Now relax.','Show me the booklet front page.','I read it. You check it.','Tap me. I love that!'];let i=0,t;
const talk=x=>{say.textContent=x;say.style.animation='none';say.offsetWidth;say.style.animation=''};const loop=()=>t=setInterval(()=>talk(lines[++i%lines.length]),3200);loop();
addEventListener('pointermove',e=>{for(const d of document.querySelectorAll('.dot')){const r=d.getBoundingClientRect(),a=Math.atan2(e.clientY-r.top,e.clientX-r.left);d.style.transform='translate('+Math.cos(a)*9+'px,'+Math.sin(a)*9+'px)'}});
elsa.onclick=()=>{const g=document.getElementById('body');g.classList.remove('jump');g.getBoundingClientRect();g.classList.add('jump');talk('Hello, teacher! 🎉');clearInterval(t);loop();
if(window.speechSynthesis){speechSynthesis.cancel();const u=new SpeechSynthesisUtterance("Hello! I am Elsa. Leave the typing to us.");u.voice=speechSynthesis.getVoices().find(v=>/zira|heera|neerja|female|samantha|jenny|aria/i.test(v.name))||null;u.pitch=1.6;speechSynthesis.speak(u)}}})();</script>"""


if __name__ == "__main__":
    app.run(port=5000)
