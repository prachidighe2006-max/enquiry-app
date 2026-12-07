"""Enquiry Management App - Flask + SQLite.
Features: enquiry form, validation, CRUD grid, search/filter/sort/pagination,
Excel export, email report (SMTP, with offline .eml fallback), CSRF protection.
"""
import io
import math
import os
import re
import secrets
import smtplib
import sqlite3
from datetime import datetime
from email.message import EmailMessage

from flask import (Flask, abort, flash, g, redirect, render_template, request,
                   send_file, session, url_for)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

try:  # optional: load SMTP settings from a .env file
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "enquiry.db")
OUTBOX = os.path.join(BASE_DIR, "outbox")
PER_PAGE = 10
GENDERS = ["Male", "Female", "Other"]
SORTABLE = {"id", "name", "phone", "email", "gender", "location", "created_at"}
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
PHONE_RE = re.compile(r"^\+?[0-9]{10,13}$")

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-only-change-me")


# ---------- database ----------
def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
    return g.db


@app.teardown_appcontext
def close_db(_exc):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    with sqlite3.connect(DB_PATH) as db:
        db.execute(
            """CREATE TABLE IF NOT EXISTS enquiries (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                name       TEXT NOT NULL,
                phone      TEXT NOT NULL,
                email      TEXT NOT NULL,
                gender     TEXT NOT NULL CHECK (gender IN ('Male','Female','Other')),
                location   TEXT NOT NULL,
                address    TEXT NOT NULL,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )"""
        )


# ---------- security: CSRF ----------
def csrf_token():
    if "_csrf" not in session:
        session["_csrf"] = secrets.token_hex(16)
    return session["_csrf"]


app.jinja_env.globals["csrf_token"] = csrf_token


@app.before_request
def check_csrf():
    if request.method == "POST":
        sent = request.form.get("_csrf", "")
        if not sent or not secrets.compare_digest(sent, session.get("_csrf", "")):
            abort(400, "Invalid CSRF token")


# ---------- helpers ----------
def validate(form):
    data = {k: form.get(k, "").strip() for k in
            ("name", "phone", "email", "gender", "location", "address")}
    errors = {}
    if len(data["name"]) < 2:
        errors["name"] = "Name must be at least 2 characters."
    if not PHONE_RE.match(data["phone"].replace(" ", "")):
        errors["phone"] = "Enter a valid phone number (10-13 digits)."
    if not EMAIL_RE.match(data["email"]):
        errors["email"] = "Enter a valid email address."
    if data["gender"] not in GENDERS:
        errors["gender"] = "Select a gender."
    if not data["location"]:
        errors["location"] = "Location is required."
    if len(data["address"]) < 5:
        errors["address"] = "Address must be at least 5 characters."
    data["phone"] = data["phone"].replace(" ", "")
    return data, errors


def build_filter(args):
    where, params = [], []
    q = args.get("q", "").strip()
    if q:
        where.append("(name LIKE ? OR phone LIKE ? OR email LIKE ? "
                     "OR location LIKE ? OR address LIKE ?)")
        params += [f"%{q}%"] * 5
    if args.get("gender") in GENDERS:
        where.append("gender = ?")
        params.append(args["gender"])
    loc = args.get("location", "").strip()
    if loc:
        where.append("location LIKE ?")
        params.append(f"%{loc}%")
    clause = (" WHERE " + " AND ".join(where)) if where else ""
    return clause, params


def build_order(args):
    sort = args.get("sort", "id")
    sort = sort if sort in SORTABLE else "id"
    direction = "ASC" if args.get("dir", "desc") == "asc" else "DESC"
    return f" ORDER BY {sort} {direction}", sort, direction.lower()  # sort is whitelisted


def build_workbook(rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Enquiries"
    headers = ["ID", "Name", "Phone", "Email", "Gender", "Location", "Address", "Created At"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2F5597")
        c.alignment = Alignment(horizontal="center")
    for r in rows:
        ws.append([r["id"], r["name"], r["phone"], r["email"], r["gender"],
                   r["location"], r["address"], r["created_at"]])
    for col in ws.columns:
        width = max(len(str(c.value or "")) for c in col) + 2
        ws.column_dimensions[col[0].column_letter].width = min(width, 45)
    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def fetch_filtered(args):
    clause, params = build_filter(args)
    order, _, _ = build_order(args)
    return get_db().execute(f"SELECT * FROM enquiries{clause}{order}", params).fetchall()


# ---------- routes ----------
@app.route("/")
def index():
    clause, params = build_filter(request.args)
    order, sort, direction = build_order(request.args)
    db = get_db()
    total = db.execute(f"SELECT COUNT(*) FROM enquiries{clause}", params).fetchone()[0]
    pages = max(1, math.ceil(total / PER_PAGE))
    page = min(max(request.args.get("page", 1, type=int), 1), pages)
    rows = db.execute(
        f"SELECT * FROM enquiries{clause}{order} LIMIT ? OFFSET ?",
        params + [PER_PAGE, (page - 1) * PER_PAGE],
    ).fetchall()
    return render_template("index.html", rows=rows, total=total, page=page,
                           pages=pages, sort=sort, direction=direction,
                           args=request.args.to_dict(), genders=GENDERS)


@app.route("/new", methods=["GET", "POST"])
def create():
    data, errors = {}, {}
    if request.method == "POST":
        data, errors = validate(request.form)
        if not errors:
            db = get_db()
            db.execute(
                "INSERT INTO enquiries (name, phone, email, gender, location, address) "
                "VALUES (:name, :phone, :email, :gender, :location, :address)", data)
            db.commit()
            flash("Enquiry submitted successfully.", "success")
            return redirect(url_for("index"))
    return render_template("form.html", data=data, errors=errors,
                           genders=GENDERS, mode="new")


@app.route("/edit/<int:eid>", methods=["GET", "POST"])
def edit(eid):
    db = get_db()
    row = db.execute("SELECT * FROM enquiries WHERE id = ?", (eid,)).fetchone()
    if row is None:
        abort(404)
    data, errors = dict(row), {}
    if request.method == "POST":
        data, errors = validate(request.form)
        if not errors:
            data["id"] = eid
            db.execute(
                "UPDATE enquiries SET name=:name, phone=:phone, email=:email, "
                "gender=:gender, location=:location, address=:address WHERE id=:id", data)
            db.commit()
            flash("Enquiry updated.", "success")
            return redirect(url_for("index"))
    return render_template("form.html", data=data, errors=errors,
                           genders=GENDERS, mode="edit", eid=eid)


@app.route("/delete/<int:eid>", methods=["POST"])
def delete(eid):
    db = get_db()
    db.execute("DELETE FROM enquiries WHERE id = ?", (eid,))
    db.commit()
    flash("Enquiry deleted.", "warning")
    return redirect(request.referrer or url_for("index"))


@app.route("/export")
def export():
    buf = build_workbook(fetch_filtered(request.args))
    name = f"enquiries_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    return send_file(buf, as_attachment=True, download_name=name,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/email", methods=["POST"])
def email_report():
    to = request.form.get("to", "").strip()
    if not EMAIL_RE.match(to):
        flash("Enter a valid recipient email.", "danger")
        return redirect(url_for("index"))
    filters = {k: request.form.get(k, "") for k in ("q", "gender", "location", "sort", "dir")}
    rows = fetch_filtered(filters)
    msg = EmailMessage()
    msg["Subject"] = f"Enquiry report ({len(rows)} records)"
    msg["From"] = os.environ.get("MAIL_FROM", "enquiry-app@localhost")
    msg["To"] = to
    msg.set_content(f"Hello,\n\nAttached is the enquiry report with {len(rows)} record(s).\n\nRegards,\nEnquiry App")
    msg.add_attachment(build_workbook(rows).read(), maintype="application",
                       subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       filename="enquiries.xlsx")
    host = os.environ.get("SMTP_HOST")
    try:
        if host:
            port = int(os.environ.get("SMTP_PORT", 587))
            if port == 465:
                server = smtplib.SMTP_SSL(host, port, timeout=15)
            else:
                server = smtplib.SMTP(host, port, timeout=15)
                server.starttls()
            with server as s:
                if os.environ.get("SMTP_USER"):
                    s.login(os.environ["SMTP_USER"], os.environ.get("SMTP_PASS", ""))
                s.send_message(msg)
            flash(f"Report emailed to {to}.", "success")
        else:  # demo mode: no SMTP configured -> save the message to disk
            os.makedirs(OUTBOX, exist_ok=True)
            path = os.path.join(OUTBOX, f"report_{datetime.now():%Y%m%d_%H%M%S}.eml")
            with open(path, "wb") as f:
                f.write(bytes(msg))
            flash(f"SMTP not configured - email saved to outbox/{os.path.basename(path)}.", "info")
    except Exception as exc:  # network/auth errors shouldn't crash the page
        flash(f"Could not send email: {exc}", "danger")
    return redirect(url_for("index"))


init_db()

if __name__ == "__main__":
    app.run(debug=True)
