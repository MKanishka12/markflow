import hashlib, hmac, os
from flask import request, session, redirect, render_template_string
from scan import app   # the scan page: photo -> AI details -> Word / PDF / Excel

USER = os.getenv("APP_USERNAME", "staff")
PASSWORD = os.getenv("APP_PASSWORD")
if not PASSWORD:
    raise RuntimeError("Set APP_PASSWORD first")
app.secret_key = hashlib.sha256((PASSWORD + os.getenv("GEMINI_API_KEY", "")).encode()).hexdigest()
app.config.update(SESSION_COOKIE_SAMESITE="Lax", SESSION_COOKIE_SECURE=bool(os.getenv("RENDER")))

LOGIN = """<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>MarkFlow Login</title><style>
body{margin:0;min-height:100vh;display:grid;place-items:center;background:#42152A;font-family:system-ui}
form{background:#FFF5F7;padding:32px;border-radius:14px;width:280px;text-align:center;animation:up .5s}
h1{color:#922E50;font-family:Georgia,serif;margin-top:0}
input,button{width:100%;box-sizing:border-box;padding:12px;margin:6px 0;border-radius:8px;border:1px solid #E7A6B8;font-size:16px}
button{background:#922E50;color:#fff;border:0;font-weight:700}@keyframes up{from{opacity:0;transform:translateY(20px)}}
</style><form method="post"><h1>MarkFlow</h1><p>Staff login</p><p style="color:#c8173f">{{ error }}</p>
<input name="user" placeholder="Username" required><input name="password" type="password" placeholder="Password" required>
<button>Login</button></form>"""


@app.route("/login", methods=["GET", "POST"])
def login():
    error = ""
    if request.method == "POST":
        ok = request.form["user"].strip() == USER and hmac.compare_digest(
            request.form["password"].encode(), PASSWORD.encode())
        if ok:
            session["ok"] = True
            return redirect("/")
        error = "Wrong username or password."
    return render_template_string(LOGIN, error=error)


@app.before_request
def need_login():
    if request.path != "/login" and not session.get("ok"):
        return redirect("/login")


if __name__ == "__main__":
    app.run(port=5000)
