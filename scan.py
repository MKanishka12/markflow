import io, json, os
from pathlib import Path
from dotenv import load_dotenv
from flask import Flask, request, render_template_string, send_file
from google import genai
from google.genai import types
from openpyxl import Workbook
from docx import Document
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table

load_dotenv(Path(__file__).with_name(".env"))
app = Flask(__name__)
LOGO = str(Path(__file__).with_name("logo.png"))
app.config["MAX_CONTENT_LENGTH"] = 8 * 1024 * 1024
TITLE = "Kings College of Engineering - Answer Sheet Marks"
FIELDS = ["register_number", "roll_number", "student_name", "department", "year", "semester", "section",
          "subject_code", "subject_name", "exam_name", "exam_date", "session",
          "max_marks", "total_marks"]

PROMPT = f"""This is the front page of an exam answer booklet. Return JSON only:
{{ {", ".join(f'"{f}": ""' for f in FIELDS)}, "questions": [{{"q": "", "marks": ""}}] }}
Copy only what is written. If something is missing or unreadable, use "". Never guess.
"questions" = question numbers that have handwritten marks.

Rules for this booklet layout:
- The heading reads "TEST - I / II / III". A handwritten tick shows which one. Look at where the tick is
  and put only that test in exam_name. If unclear, use "".
- Part B & C has two marks columns, (i) and (ii). Both on row 7a means q "7(a)(i)" and "7(a)(ii)", not 7(b).
  If only column (i) is filled, use q like "6(a)".
- Do not list the "Total Marks" column or any total as a question.
- total_marks is the final number in the "Grand Total" box at the bottom right (Part A + Part B & C),
  not the Part B & C column total."""

PAGE = """<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>MarkFlow Scan</title><style>
body{font-family:system-ui;max-width:640px;margin:auto;padding:16px;background:#FFF5F7}h1{color:#922E50}
input{padding:8px;border:1px solid #E7A6B8;border-radius:6px;width:100%;box-sizing:border-box}
button{padding:10px 16px;margin:8px 4px 0 0;background:#922E50;color:#fff;border:0;border-radius:6px}
td{padding:3px}</style><h1>MarkFlow Scan</h1>
<form method="post" action="/" enctype="multipart/form-data" onsubmit="this.lastElementChild.textContent='Reading...'">
<input type="file" name="photo" accept="image/jpeg,image/png" required><button>Scan</button></form>
<p><b>{{ error }}</b></p>
{% if data %}<p>Check every value with the paper before downloading.</p>
<form method="post" action="/download"><table>
{% for f in fields %}<tr><td>{{ f.replace('_',' ')|title }}<td>
{% if f == 'exam_name' %}<select name="exam_name" required><option value="">Choose (see the tick on the paper)</option>
{% for t in ['I','II','III'] %}<option>Continuous Assessment Test - {{ t }}</option>{% endfor %}</select>
{% else %}<input name="{{ f }}" value="{{ data.get(f) or '' }}">{% endif %}{% endfor %}
<tr><th>Question<th>Marks
{% for r in data.get('questions', []) + [{}, {}, {}] %}<tr><td><input name="q" value="{{ r.get('q') or '' }}"><td><input name="marks" value="{{ r.get('marks') or '' }}">{% endfor %}
</table><button name="kind" value="docx">Word</button><button name="kind" value="pdf">PDF</button>
<button name="kind" value="xlsx">Excel</button></form>{% endif %}"""


def show(data=None, error=""):
    if data:  # if "7(a)(ii)" exists, then "7(a)" is really "7(a)(i)"
        labels = {str(r.get("q")) for r in data.get("questions", [])}
        for r in data.get("questions", []):
            if f"{r.get('q')}(ii)" in labels:
                r["q"] = f"{r['q']}(i)"
    if data:  # simple check: do the question marks add up to the grand total?
        try:
            added = sum(float(r["marks"]) for r in data.get("questions", []))
            if added != float(data.get("total_marks")):
                error = f"WARNING: questions add up to {added:g}, but total is {data.get('total_marks')}. Check the paper."
        except (ValueError, TypeError, KeyError):
            error = "Could not check the total. Compare it with the paper."
    return render_template_string(PAGE, data=data, error=error, fields=FIELDS)


@app.route("/", methods=["GET", "POST"])
def scan():
    if request.method == "GET":
        return show()
    photo = request.files["photo"]
    try:
        client = genai.Client(api_key=os.getenv("GEMINI_API_KEY"))
        reply = client.models.generate_content(
            model=os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite"),
            contents=[types.Part.from_bytes(data=photo.read(), mime_type=photo.mimetype), PROMPT],
            config=types.GenerateContentConfig(response_mime_type="application/json"))
        return show(json.loads(reply.text))
    except Exception as e:
        app.logger.exception("Scan failed")
        return show(error=f"Scan failed: {e}")


@app.post("/download")
def download():
    clean = lambda v: v.strip().lstrip("=")  # stops Excel running text as a formula
    details = [[f.replace("_", " ").title(), clean(request.form[f])] for f in FIELDS]
    marks = [["Question", "Marks"]] + [[clean(q), clean(m)] for q, m in
             zip(request.form.getlist("q"), request.form.getlist("marks")) if q.strip() or m.strip()]
    kind, out = request.form["kind"], io.BytesIO()
    if kind == "docx":
        doc = Document()
        from docx.shared import Inches
        doc.add_picture(LOGO, width=Inches(4.5))
        doc.paragraphs[-1].alignment = 1
        for rows in (details, marks):
            table = doc.add_table(rows=0, cols=2, style="Table Grid")
            for row in rows:
                for cell, value in zip(table.add_row().cells, row):
                    cell.text = value
            doc.add_paragraph()
        doc.save(out)
    elif kind == "xlsx":
        wb = Workbook()
        from openpyxl.drawing.image import Image as XLImage
        pic = XLImage(LOGO)
        pic.width, pic.height = 380, pic.height * 380 / pic.width
        wb.active.add_image(pic, "A1")
        wb.active.append([""])
        wb.active.row_dimensions[1].height = pic.height * 0.78
        for row in [[]] + details + [[]] + marks:
            wb.active.append(row)
        wb.active.column_dimensions["A"].width = 22
        wb.active.column_dimensions["B"].width = 36
        wb.save(out)
    else:
        grid = [("GRID", (0, 0), (-1, -1), 0.5, "grey")]
        from reportlab.platypus import Image as Logo
        from reportlab.lib.utils import ImageReader
        w, h = ImageReader(LOGO).getSize()
        SimpleDocTemplate(out).build([
            Logo(LOGO, 300, 300 * h / w),
            Table(details, style=grid), Spacer(1, 16), Table(marks, style=grid)])
        kind = "pdf"
    out.seek(0)
    name = "".join(c for c in request.form["register_number"] if c.isalnum()) or "sheet"
    return send_file(out, as_attachment=True, download_name=f"{name}.{kind}")


if __name__ == "__main__":
    app.run(port=5000)