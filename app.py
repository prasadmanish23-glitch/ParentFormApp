from flask import Flask, request, send_file, Response, session, redirect, url_for, make_response
from datetime import date
from openpyxl import Workbook, load_workbook
import os, html

# ---------------- CONFIG ----------------
SCHOOL_NAME = "ARMY PUBLIC SCHOOL JODHPUR"
ADMIN_PASSWORD = "aps123"
EXCEL_FILE = "submissions.xlsx"
PORT = 5055

app = Flask(__name__, static_folder="static")
app.secret_key = "replace-with-a-secure-random-key"

# ---------------- HELPERS ----------------
def is_10_digit(num: str) -> bool:
    return bool(num) and num.isdigit() and len(num) == 10

def ensure_workbook(path: str):
    if not os.path.exists(path):
        wb = Workbook()
        ws = wb.active
        ws.title = "Responses"
        ws.append([
            "Student Name","Admission No","Class","Section","Student Email",
            "Mother Name","Mother Mobile","Mother Email","Mother Profession","Mother Experience",
            "Father Name","Father Mobile","Father Email","Father Profession","Father Experience",
            "Address","Date","Consent"
        ])
        wb.save(path)

def save_to_excel(data: list):
    ensure_workbook(EXCEL_FILE)
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    ws.append(data)
    wb.save(EXCEL_FILE)

def load_rows():
    if not os.path.exists(EXCEL_FILE):
        return []
    wb = load_workbook(EXCEL_FILE, data_only=True)
    ws = wb.active
    return list(ws.iter_rows(min_row=2, values_only=True))

# ---------------- HTML ----------------
def page_head(title: str):
    logo_html = ""
    logo_path = os.path.join(app.static_folder, "logo.png")
    if os.path.exists(logo_path):
        logo_html = '<img src="/static/logo.png" alt="Logo" style="height:60px;margin-right:10px;border-radius:6px;">'
    return f"""<!doctype html>
<html><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{SCHOOL_NAME} - {title}</title>
<style>
body{{font-family:Segoe UI,Arial;background:#f8fafc;color:#0f172a;margin:0}}
.container{{max-width:1000px;margin:20px auto;background:#fff;padding:20px 24px;border-radius:12px;box-shadow:0 6px 20px rgba(2,8,23,.08)}}
header{{display:flex;align-items:center;justify-content:space-between}}
h1{{margin:0;font-size:1.5rem}}
fieldset{{border:1px solid #e2e8f0;padding:12px;margin:12px 0;border-radius:10px}}
legend{{font-weight:bold;color:#334155}}
label{{display:block;margin-top:8px;font-weight:600}}
input,textarea{{width:100%;padding:8px 10px;margin-top:4px;border:1px solid #cbd5e1;border-radius:8px;box-sizing:border-box}}
textarea{{min-height:70px}}
button,.btn{{background:#2563eb;color:#fff;border:none;padding:10px 16px;border-radius:8px;cursor:pointer;text-decoration:none;display:inline-block}}
button:hover,.btn:hover{{background:#1d4ed8}}
.error{{background:#fee2e2;color:#7f1d1d;padding:8px;border-radius:8px;margin-bottom:8px}}
.ok{{background:#dcfce7;color:#065f46;padding:8px;border-radius:8px;margin-bottom:8px}}
.small{{color:#475569;font-size:.9rem}}
table{{width:100%;border-collapse:collapse;margin-top:10px}}
th,td{{border:1px solid #e2e8f0;padding:6px;text-align:left}}
th{{background:#f1f5f9}}
footer{{text-align:center;margin-top:20px;font-size:0.9rem;color:#475569;padding-top:10px;border-top:1px solid #e2e8f0}}
.checkbox-line{{display:flex;align-items:center;gap:10px;margin-top:12px}}
.checkbox-line input[type=checkbox]{{width:auto;margin:0;transform:scale(1.2)}}
.checkbox-line span{{flex:1;line-height:1.4;font-weight:500}}
</style></head><body>
<div class="container">
<header>
  <div style="display:flex;align-items:center">{logo_html}
    <div><h1>{SCHOOL_NAME}</h1><div class="small">{title}</div></div>
  </div>
  <div class="small"><a href="/">Home</a> • <a href="/admin">Admin</a></div>
</header>
"""

PAGE_TAIL = """
<footer>
  Developed & Powered by <strong>APS Jodhpur Computer Department</strong> — All Rights Reserved.
</footer>
</div></body></html>
"""

# -------------- PUBLIC FORM --------------
@app.route("/", methods=["GET", "POST"])
def public_form():
    if request.method == "GET":
        resp = make_response(render_form())
        resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        resp.headers["Pragma"] = "no-cache"
        return resp

    f = request.form
    if not (is_10_digit(f.get("motherMobile")) and is_10_digit(f.get("fatherMobile"))):
        return render_form("<div class='error'>Mother and Father mobile must be 10 digits.</div>")

    data = [
        f.get("studentName",""), f.get("admissionNo",""), f.get("studentClass",""), f.get("section",""), f.get("studentEmail",""),
        f.get("motherName",""), f.get("motherMobile",""), f.get("motherEmail",""), f.get("motherProfession",""), f.get("motherExp",""),
        f.get("fatherName",""), f.get("fatherMobile",""), f.get("fatherEmail",""), f.get("fatherProfession",""), f.get("fatherExp",""),
        f.get("address",""), f.get("date",""), "Yes" if f.get("consent") else "No"
    ]
    save_to_excel(data)

    return Response(page_head("Thank You") +
                    "<div class='ok'><b>Thank you!</b> Your response has been saved.</div>"
                    "<p><a class='btn' href='/'>Back to form</a></p>" + PAGE_TAIL,
                    mimetype="text/html")


def render_form(message_html: str = ""):
    today = date.today().isoformat()
    return Response(page_head("Parent Profession & Volunteering Form") + f"""
{message_html}
<form method="post">
  <fieldset><legend>Student Details</legend>
    <label>Student Name *<input name="studentName" required></label>
    <label>Admission No *<input name="admissionNo" required></label>
    <label>Class *<input name="studentClass" required></label>
    <label>Section *<input name="section" required></label>
    <label>Student Email<input type="email" name="studentEmail"></label>
  </fieldset>

  <fieldset><legend>Mother's Details</legend>
    <label>Full Name *<input name="motherName" required></label>
    <label>Mobile (10 digits) *<input name="motherMobile" required></label>
    <label>Email *<input type="email" name="motherEmail" required></label>
    <label>Profession *<input name="motherProfession" required></label>
    <label>Experience (Years) *<input name="motherExp" required></label>
  </fieldset>

  <fieldset><legend>Father's Details</legend>
    <label>Full Name *<input name="fatherName" required></label>
    <label>Mobile (10 digits) *<input name="fatherMobile" required></label>
    <label>Email *<input type="email" name="fatherEmail" required></label>
    <label>Profession *<input name="fatherProfession" required></label>
    <label>Experience (Years) *<input name="fatherExp" required></label>
  </fieldset>

  <fieldset><legend>Consent & Declaration</legend>
    <label>Residential Address *<textarea name="address" required></textarea></label>
    <label>Date *<input type="date" name="date" value="{today}" required></label>

    <div class="checkbox-line">
      <input type="checkbox" name="consent" required>
      <span>I confirm that the above information is true and I consent to the school contacting us if needed.</span>
    </div>
  </fieldset>

  <div class="actions"><button type="submit">Submit</button></div>
</form>
""" + PAGE_TAIL, mimetype="text/html")


# -------------- ADMIN --------------
def is_admin():
    return session.get("admin") is True

@app.route("/admin", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        if request.form.get("password") == ADMIN_PASSWORD:
            session["admin"] = True
            return redirect(url_for("admin_panel"))
        return Response(page_head("Admin Login") +
                        "<div class='error'>Incorrect password.</div>" +
                        admin_login_form() + PAGE_TAIL, mimetype="text/html")
    return Response(page_head("Admin Login") + admin_login_form() + PAGE_TAIL, mimetype="text/html")

def admin_login_form():
    return """<form method="post">
  <fieldset><legend>Login</legend>
    <label>Password<input type="password" name="password" required></label>
  </fieldset>
  <button type="submit">Login</button>
</form>"""

@app.route("/admin/panel")
def admin_panel():
    if not is_admin():
        return redirect(url_for("admin_login"))
    return Response(page_head("Admin Panel") +
                    "<div class='ok'>Welcome, Admin.</div>"
                    "<p><a class='btn' href='/admin/view'>View Submissions</a> "
                    "<a class='btn' href='/admin/download'>Download Excel</a> "
                    "<a class='btn' href='/admin/logout'>Logout</a></p>" +
                    PAGE_TAIL, mimetype="text/html")

@app.route("/admin/view")
def admin_view():
    if not is_admin():
        return redirect(url_for("admin_login"))
    rows = load_rows()
    table = "<table><tr><th>Student Name</th><th>Admission No</th><th>Class</th><th>Section</th><th>Mother</th><th>Father</th><th>Mother Mobile</th><th>Father Mobile</th></tr>"
    if not rows:
        table += f"<tr><td colspan='8'><i>No submissions yet.</i></td></tr>"
    else:
        for r in rows:
            table += "<tr>" + "".join([
                f"<td>{html.escape(str(r[i]) if r[i] else '')}</td>"
                for i in [0,1,2,3,5,10,6,11]
            ]) + "</tr>"
    table += "</table>"
    return Response(page_head("View Submissions") + table + PAGE_TAIL, mimetype="text/html")

@app.route("/admin/download")
def admin_download():
    if not is_admin():
        return redirect(url_for("admin_login"))
    if not os.path.exists(EXCEL_FILE):
        return Response(page_head("Admin Panel") + "<div class='error'>No Excel file found.</div>" + PAGE_TAIL,
                        mimetype="text/html", status=404)
    return send_file(EXCEL_FILE, as_attachment=True, download_name="ParentSubmissions.xlsx")

@app.route("/admin/logout")
def admin_logout():
    session.clear()
    return redirect(url_for("admin_login"))

@app.route("/export/excel")
def block_public_download():
    return redirect(url_for("admin_login"))

@app.route("/health")
def health():
    return "OK", 200


# -------------- MAIN --------------
if __name__ == "__main__":
    os.makedirs(app.static_folder, exist_ok=True)
    print(f"Running on http://127.0.0.1:{PORT}/")
    print(f"Admin:   http://127.0.0.1:{PORT}/admin  (password: {ADMIN_PASSWORD})")
    app.run(host="127.0.0.1", port=PORT, debug=False, use_reloader=False)
