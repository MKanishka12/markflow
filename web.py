import re, urllib.request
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
    if SIMPLE and request.path.split("/")[1] in ("register", "forgot", "reset"):
        return redirect("/login")
    if request.path.split("/")[1] not in ("login", "register", "forgot", "reset") and not session.get("user") and request.path != "/welcome":
        return redirect("/welcome" if request.path == "/" else "/login")


# Staff accounts: online database if DATABASE_URL is set, else a local file
DB_URL = os.getenv("DATABASE_URL")
CODE = os.getenv("STAFF_CODE") or PASSWORD
SIMPLE = bool(os.getenv("RENDER")) and not DB_URL   # online without a database: one staff login


def query(sql, args=()):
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
            return cur.fetchone() if sql.startswith("SELECT") else None
    finally:
        con.close()


def sign_in(username, name):
    session.clear()
    session.update(ok=True, user=username, name=name)
    return redirect("/")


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


if __name__ == "__main__":
    app.run(port=5000)
