"""
HR Agent - Automated HR & Payroll Management System
Built with Flask + SQLite (no external services required).

Features:
 - Multi-company support
 - Employee management
 - ZKTeco punch-machine attendance import (Excel/CSV export from the
   machine's software) with automatic Present/Absent/Late calculation
 - Automatic monthly salary calculation based on attendance
 - Employee loans / advances with automatic monthly installment deduction
 - Payroll sheet generation + Excel export

Run:
    pip install -r requirements.txt
    python app.py
Then open http://localhost:5000  (default login: admin / admin123)
"""

import os
import io
import sqlite3
from datetime import datetime, date, timedelta
import calendar

from flask import (
    Flask, request, redirect, url_for, render_template, session, flash,
    send_file, g
)
from werkzeug.security import generate_password_hash, check_password_hash
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "hr_agent.db")

app = Flask(__name__)
app.secret_key = "hr-agent-secret-key-change-in-production"

WEEKDAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]


# --------------------------------------------------------------------------
# Database helpers
# --------------------------------------------------------------------------
def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys = ON")
    return g.db


@app.teardown_appcontext
def close_db(exception=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    first_run = not os.path.exists(DB_PATH)
    db = sqlite3.connect(DB_PATH)
    db.executescript(
        """
        CREATE TABLE IF NOT EXISTS companies (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            shift_start TEXT DEFAULT '09:00',
            shift_end TEXT DEFAULT '18:00',
            grace_minutes INTEGER DEFAULT 15,
            weekly_off TEXT DEFAULT 'Sunday',
            created_at TEXT DEFAULT (datetime('now'))
        );

        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            company_id INTEGER,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            full_name TEXT,
            role TEXT NOT NULL DEFAULT 'admin',  -- 'superadmin' or 'admin'
            created_at TEXT DEFAULT (datetime('now')),
            FOREIGN KEY (company_id) REFERENCES companies(id)
        );

        CREATE TABLE IF NOT EXISTS employees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            company_id INTEGER NOT NULL,
            emp_code TEXT NOT NULL,       -- must match the Punch Machine User ID
            name TEXT NOT NULL,
            designation TEXT,
            department TEXT,
            phone TEXT,
            basic_salary REAL NOT NULL DEFAULT 0,
            join_date TEXT,
            status TEXT NOT NULL DEFAULT 'active',  -- active / inactive
            created_at TEXT DEFAULT (datetime('now')),
            FOREIGN KEY (company_id) REFERENCES companies(id),
            UNIQUE(company_id, emp_code)
        );

        CREATE TABLE IF NOT EXISTS holidays (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            company_id INTEGER NOT NULL,
            holiday_date TEXT NOT NULL,
            name TEXT,
            FOREIGN KEY (company_id) REFERENCES companies(id)
        );

        CREATE TABLE IF NOT EXISTS punch_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            company_id INTEGER NOT NULL,
            emp_code TEXT NOT NULL,
            punch_time TEXT NOT NULL,   -- 'YYYY-MM-DD HH:MM:SS'
            source_file TEXT,
            imported_at TEXT DEFAULT (datetime('now'))
        );

        CREATE TABLE IF NOT EXISTS attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            company_id INTEGER NOT NULL,
            employee_id INTEGER NOT NULL,
            att_date TEXT NOT NULL,
            check_in TEXT,
            check_out TEXT,
            status TEXT NOT NULL,  -- present / late / absent / half_day / leave / holiday
            remarks TEXT,
            UNIQUE(employee_id, att_date),
            FOREIGN KEY (employee_id) REFERENCES employees(id)
        );

        CREATE TABLE IF NOT EXISTS loans (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            employee_id INTEGER NOT NULL,
            loan_type TEXT NOT NULL DEFAULT 'advance', -- loan / advance
            amount REAL NOT NULL,
            monthly_installment REAL NOT NULL,
            remaining_balance REAL NOT NULL,
            start_date TEXT,
            status TEXT NOT NULL DEFAULT 'active', -- active / closed
            notes TEXT,
            created_at TEXT DEFAULT (datetime('now')),
            FOREIGN KEY (employee_id) REFERENCES employees(id)
        );

        CREATE TABLE IF NOT EXISTS payroll_runs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            company_id INTEGER NOT NULL,
            month INTEGER NOT NULL,
            year INTEGER NOT NULL,
            generated_at TEXT DEFAULT (datetime('now')),
            UNIQUE(company_id, month, year)
        );

        CREATE TABLE IF NOT EXISTS payroll_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            payroll_run_id INTEGER NOT NULL,
            employee_id INTEGER NOT NULL,
            basic_salary REAL,
            working_days INTEGER,
            present_days REAL,
            absent_days REAL,
            leave_days REAL,
            per_day_rate REAL,
            absent_deduction REAL,
            loan_deduction REAL,
            bonus REAL DEFAULT 0,
            other_deduction REAL DEFAULT 0,
            net_salary REAL,
            FOREIGN KEY (payroll_run_id) REFERENCES payroll_runs(id),
            FOREIGN KEY (employee_id) REFERENCES employees(id)
        );
        """
    )
    db.commit()
    if first_run:
        db.execute(
            "INSERT INTO users (company_id, username, password_hash, full_name, role) VALUES (?,?,?,?,?)",
            (None, "admin", generate_password_hash("admin123"), "Super Admin", "superadmin"),
        )
        db.commit()
    db.close()


# --------------------------------------------------------------------------
# Auth helpers
# --------------------------------------------------------------------------
def current_user():
    uid = session.get("user_id")
    if not uid:
        return None
    db = get_db()
    return db.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()


def login_required(view):
    from functools import wraps

    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("user_id"):
            return redirect(url_for("login"))
        return view(*args, **kwargs)

    return wrapped


def superadmin_required(view):
    from functools import wraps

    @wraps(view)
    def wrapped(*args, **kwargs):
        u = current_user()
        if not u or u["role"] != "superadmin":
            flash("Sirf Super Admin ye kaam kar sakta hai.", "error")
            return redirect(url_for("dashboard"))
        return view(*args, **kwargs)

    return wrapped


def active_company():
    """Returns the company row the current user is scoped to (selected via session)."""
    cid = session.get("company_id")
    if not cid:
        return None
    db = get_db()
    return db.execute("SELECT * FROM companies WHERE id=?", (cid,)).fetchone()


@app.context_processor
def inject_globals():
    return {"cur_user": current_user(), "cur_company": active_company()}


# --------------------------------------------------------------------------
# Login / logout / company switch
# --------------------------------------------------------------------------
@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form["username"].strip()
        password = request.form["password"]
        db = get_db()
        user = db.execute("SELECT * FROM users WHERE username=?", (username,)).fetchone()
        if user and check_password_hash(user["password_hash"], password):
            session["user_id"] = user["id"]
            session["role"] = user["role"]
            if user["role"] != "superadmin":
                session["company_id"] = user["company_id"]
            else:
                session.pop("company_id", None)
            flash(f"Khush amdeed, {user['full_name'] or user['username']}!", "success")
            return redirect(url_for("dashboard"))
        flash("Username ya password ghalat hai.", "error")
    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/switch-company/<int:company_id>")
@login_required
def switch_company(company_id):
    u = current_user()
    if u["role"] != "superadmin":
        flash("Ijazat nahi hai.", "error")
        return redirect(url_for("dashboard"))
    session["company_id"] = company_id
    return redirect(url_for("dashboard"))


# --------------------------------------------------------------------------
# Dashboard
# --------------------------------------------------------------------------
@app.route("/")
@login_required
def dashboard():
    db = get_db()
    u = current_user()
    company = active_company()

    if u["role"] == "superadmin" and not company:
        companies = db.execute("SELECT * FROM companies ORDER BY name").fetchall()
        return render_template("dashboard.html", companies=companies, stats=None)

    today = date.today().isoformat()
    emp_count = db.execute(
        "SELECT COUNT(*) c FROM employees WHERE company_id=? AND status='active'", (company["id"],)
    ).fetchone()["c"]
    present_today = db.execute(
        "SELECT COUNT(*) c FROM attendance WHERE company_id=? AND att_date=? AND status IN ('present','late')",
        (company["id"], today),
    ).fetchone()["c"]
    absent_today = db.execute(
        "SELECT COUNT(*) c FROM attendance WHERE company_id=? AND att_date=? AND status='absent'",
        (company["id"], today),
    ).fetchone()["c"]
    active_loans = db.execute(
        "SELECT COUNT(*) c, COALESCE(SUM(remaining_balance),0) s FROM loans l "
        "JOIN employees e ON e.id=l.employee_id WHERE e.company_id=? AND l.status='active'",
        (company["id"],),
    ).fetchone()
    recent_payroll = db.execute(
        "SELECT * FROM payroll_runs WHERE company_id=? ORDER BY year DESC, month DESC LIMIT 1",
        (company["id"],),
    ).fetchone()

    stats = {
        "emp_count": emp_count,
        "present_today": present_today,
        "absent_today": absent_today,
        "loan_count": active_loans["c"],
        "loan_balance": active_loans["s"],
        "recent_payroll": recent_payroll,
    }
    companies = None
    if u["role"] == "superadmin":
        companies = db.execute("SELECT * FROM companies ORDER BY name").fetchall()
    return render_template("dashboard.html", companies=companies, stats=stats)


# --------------------------------------------------------------------------
# Companies (superadmin only)
# --------------------------------------------------------------------------
@app.route("/companies", methods=["GET", "POST"])
@login_required
@superadmin_required
def companies():
    db = get_db()
    if request.method == "POST":
        name = request.form["name"].strip()
        shift_start = request.form.get("shift_start", "09:00")
        shift_end = request.form.get("shift_end", "18:00")
        grace = request.form.get("grace_minutes", 15)
        weekly_off = request.form.get("weekly_off", "Sunday")
        db.execute(
            "INSERT INTO companies (name, shift_start, shift_end, grace_minutes, weekly_off) VALUES (?,?,?,?,?)",
            (name, shift_start, shift_end, grace, weekly_off),
        )
        db.commit()
        flash("Company add ho gayi.", "success")
        return redirect(url_for("companies"))
    rows = db.execute("SELECT * FROM companies ORDER BY name").fetchall()
    return render_template("companies.html", companies=rows, weekdays=WEEKDAYS)


@app.route("/companies/<int:cid>/users", methods=["GET", "POST"])
@login_required
@superadmin_required
def company_users(cid):
    db = get_db()
    company = db.execute("SELECT * FROM companies WHERE id=?", (cid,)).fetchone()
    if request.method == "POST":
        username = request.form["username"].strip()
        password = request.form["password"]
        full_name = request.form.get("full_name", "")
        try:
            db.execute(
                "INSERT INTO users (company_id, username, password_hash, full_name, role) VALUES (?,?,?,?,'admin')",
                (cid, username, generate_password_hash(password), full_name),
            )
            db.commit()
            flash("User add ho gaya.", "success")
        except sqlite3.IntegrityError:
            flash("Ye username pehle se mojood hai.", "error")
        return redirect(url_for("company_users", cid=cid))
    users = db.execute("SELECT * FROM users WHERE company_id=?", (cid,)).fetchall()
    return render_template("company_users.html", company=company, users=users)


# --------------------------------------------------------------------------
# Employees
# --------------------------------------------------------------------------
@app.route("/employees")
@login_required
def employees():
    company = active_company()
    if not company:
        return redirect(url_for("dashboard"))
    db = get_db()
    q = request.args.get("q", "").strip()
    if q:
        rows = db.execute(
            "SELECT * FROM employees WHERE company_id=? AND (name LIKE ? OR emp_code LIKE ?) ORDER BY name",
            (company["id"], f"%{q}%", f"%{q}%"),
        ).fetchall()
    else:
        rows = db.execute(
            "SELECT * FROM employees WHERE company_id=? ORDER BY name", (company["id"],)
        ).fetchall()
    return render_template("employees.html", employees=rows, q=q)


@app.route("/employees/new", methods=["GET", "POST"])
@login_required
def employee_new():
    company = active_company()
    if not company:
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        db = get_db()
        try:
            db.execute(
                "INSERT INTO employees (company_id, emp_code, name, designation, department, phone, basic_salary, join_date, status) "
                "VALUES (?,?,?,?,?,?,?,?,?)",
                (
                    company["id"],
                    request.form["emp_code"].strip(),
                    request.form["name"].strip(),
                    request.form.get("designation", ""),
                    request.form.get("department", ""),
                    request.form.get("phone", ""),
                    float(request.form.get("basic_salary") or 0),
                    request.form.get("join_date") or date.today().isoformat(),
                    "active",
                ),
            )
            db.commit()
            flash("Employee add ho gaya.", "success")
            return redirect(url_for("employees"))
        except sqlite3.IntegrityError:
            flash("Ye Emp Code pehle se mojood hai is company me.", "error")
    return render_template("employee_form.html", employee=None)


@app.route("/employees/<int:eid>/edit", methods=["GET", "POST"])
@login_required
def employee_edit(eid):
    db = get_db()
    company = active_company()
    emp = db.execute("SELECT * FROM employees WHERE id=? AND company_id=?", (eid, company["id"])).fetchone()
    if not emp:
        flash("Employee nahi mila.", "error")
        return redirect(url_for("employees"))
    if request.method == "POST":
        db.execute(
            "UPDATE employees SET emp_code=?, name=?, designation=?, department=?, phone=?, basic_salary=?, join_date=?, status=? WHERE id=?",
            (
                request.form["emp_code"].strip(),
                request.form["name"].strip(),
                request.form.get("designation", ""),
                request.form.get("department", ""),
                request.form.get("phone", ""),
                float(request.form.get("basic_salary") or 0),
                request.form.get("join_date") or emp["join_date"],
                request.form.get("status", "active"),
                eid,
            ),
        )
        db.commit()
        flash("Employee update ho gaya.", "success")
        return redirect(url_for("employees"))
    return render_template("employee_form.html", employee=emp)


@app.route("/employees/import", methods=["POST"])
@login_required
def employees_import():
    company = active_company()
    file = request.files.get("file")
    if not file:
        flash("File select karo.", "error")
        return redirect(url_for("employees"))
    try:
        df = pd.read_excel(file) if file.filename.lower().endswith((".xlsx", ".xls")) else pd.read_csv(file)
    except Exception as e:
        flash(f"File parh nahi saki: {e}", "error")
        return redirect(url_for("employees"))

    df.columns = [str(c).strip().lower() for c in df.columns]
    col_map = {"emp_code": None, "name": None, "designation": None, "department": None, "phone": None, "basic_salary": None, "join_date": None}
    for c in df.columns:
        if c in ("emp_code", "empcode", "emp id", "emp_id", "id", "code", "pin"):
            col_map["emp_code"] = c
        elif c in ("name", "employee name", "full name"):
            col_map["name"] = c
        elif "design" in c:
            col_map["designation"] = c
        elif "depart" in c:
            col_map["department"] = c
        elif "phone" in c or "mobile" in c or "contact" in c:
            col_map["phone"] = c
        elif "salary" in c:
            col_map["basic_salary"] = c
        elif "join" in c:
            col_map["join_date"] = c

    if not col_map["emp_code"] or not col_map["name"]:
        flash("File me 'Emp Code' aur 'Name' columns zaroori hain.", "error")
        return redirect(url_for("employees"))

    added, skipped = 0, 0
    db = get_db()
    for _, row in df.iterrows():
        emp_code = str(row[col_map["emp_code"]]).strip()
        name = str(row[col_map["name"]]).strip()
        if not emp_code or emp_code == "nan":
            continue
        try:
            db.execute(
                "INSERT INTO employees (company_id, emp_code, name, designation, department, phone, basic_salary, join_date, status) "
                "VALUES (?,?,?,?,?,?,?,?, 'active')",
                (
                    company["id"],
                    emp_code,
                    name,
                    str(row[col_map["designation"]]) if col_map["designation"] else "",
                    str(row[col_map["department"]]) if col_map["department"] else "",
                    str(row[col_map["phone"]]) if col_map["phone"] else "",
                    float(row[col_map["basic_salary"]]) if col_map["basic_salary"] and pd.notna(row[col_map["basic_salary"]]) else 0,
                    str(row[col_map["join_date"]])[:10] if col_map["join_date"] else date.today().isoformat(),
                ),
            )
            added += 1
        except sqlite3.IntegrityError:
            skipped += 1
    db.commit()
    flash(f"{added} employees import huay, {skipped} skip huay (pehle se maujood).", "success")
    return redirect(url_for("employees"))


# --------------------------------------------------------------------------
# Attendance - import from punch machine export + auto calculate
# --------------------------------------------------------------------------
def parse_punch_file(df):
    """Flexible parser for common ZKTeco / biometric machine export formats.
    Returns list of (emp_code, datetime_str)."""
    df.columns = [str(c).strip().lower() for c in df.columns]
    id_col = None
    for c in df.columns:
        if c in ("emp code", "emp_code", "user id", "userid", "pin", "id", "emp id", "card number", "badgenumber"):
            id_col = c
            break
    dt_col = None
    date_col = None
    time_col = None
    for c in df.columns:
        if c in ("date/time", "datetime", "time", "punch time", "check time", "attendance time"):
            dt_col = c
            break
    if not dt_col:
        for c in df.columns:
            if c == "date":
                date_col = c
            if c in ("in time", "check in", "checkin"):
                time_col = c

    if not id_col:
        id_col = df.columns[0]
    if not dt_col and not date_col:
        for c in df.columns:
            if c != id_col:
                dt_col = c
                break

    records = []
    for _, row in df.iterrows():
        emp_code = str(row[id_col]).strip()
        if not emp_code or emp_code.lower() == "nan":
            continue
        ts = None
        try:
            if dt_col:
                ts = pd.to_datetime(row[dt_col])
            elif date_col and time_col:
                ts = pd.to_datetime(f"{row[date_col]} {row[time_col]}")
        except Exception:
            ts = None
        if ts is not None and not pd.isna(ts):
            records.append((emp_code, ts.strftime("%Y-%m-%d %H:%M:%S")))
    return records


@app.route("/attendance")
@login_required
def attendance():
    company = active_company()
    if not company:
        return redirect(url_for("dashboard"))
    db = get_db()
    month = int(request.args.get("month", date.today().month))
    year = int(request.args.get("year", date.today().year))
    rows = db.execute(
        "SELECT a.*, e.name, e.emp_code FROM attendance a JOIN employees e ON e.id=a.employee_id "
        "WHERE a.company_id=? AND strftime('%m', a.att_date)=? AND strftime('%Y', a.att_date)=? "
        "ORDER BY a.att_date DESC, e.name",
        (company["id"], f"{month:02d}", str(year)),
    ).fetchall()
    return render_template("attendance.html", rows=rows, month=month, year=year)


@app.route("/attendance/import", methods=["GET", "POST"])
@login_required
def attendance_import():
    company = active_company()
    if not company:
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        file = request.files.get("file")
        if not file or not file.filename:
            flash("Punch machine ki file select karo.", "error")
            return redirect(url_for("attendance_import"))
        try:
            df = pd.read_excel(file) if file.filename.lower().endswith((".xlsx", ".xls")) else pd.read_csv(file)
        except Exception as e:
            flash(f"File parh nahi saki: {e}", "error")
            return redirect(url_for("attendance_import"))

        records = parse_punch_file(df)
        if not records:
            flash("File me koi valid punch record nahi mila. Column headers check karo.", "error")
            return redirect(url_for("attendance_import"))

        db = get_db()
        for emp_code, ts in records:
            db.execute(
                "INSERT INTO punch_logs (company_id, emp_code, punch_time, source_file) VALUES (?,?,?,?)",
                (company["id"], emp_code, ts, file.filename),
            )
        db.commit()
        flash(f"{len(records)} punch records import ho gaye. Ab 'Calculate Attendance' chalao.", "success")
        return redirect(url_for("attendance_import"))

    return render_template("attendance_import.html", now_month=date.today().month, now_year=date.today().year)


@app.route("/attendance/calculate", methods=["POST"])
@login_required
def attendance_calculate():
    company = active_company()
    month = int(request.form["month"])
    year = int(request.form["year"])
    db = get_db()

    shift_start = datetime.strptime(company["shift_start"], "%H:%M").time()
    grace = int(company["grace_minutes"] or 0)
    weekly_off_days = set(d.strip() for d in (company["weekly_off"] or "").split(",") if d.strip())

    holidays = set(
        r["holiday_date"]
        for r in db.execute(
            "SELECT holiday_date FROM holidays WHERE company_id=? AND strftime('%m',holiday_date)=? AND strftime('%Y',holiday_date)=?",
            (company["id"], f"{month:02d}", str(year)),
        ).fetchall()
    )

    employees_rows = db.execute(
        "SELECT * FROM employees WHERE company_id=? AND status='active'", (company["id"],)
    ).fetchall()

    num_days = calendar.monthrange(year, month)[1]
    today = date.today()
    updated = 0

    for emp in employees_rows:
        join_date = None
        if emp["join_date"]:
            try:
                join_date = datetime.strptime(emp["join_date"][:10], "%Y-%m-%d").date()
            except ValueError:
                join_date = None

        for day in range(1, num_days + 1):
            d = date(year, month, day)
            if d > today:
                continue
            if join_date and d < join_date:
                continue
            d_str = d.isoformat()
            weekday_name = WEEKDAYS[d.weekday()]

            if d_str in holidays:
                status, check_in, check_out = "holiday", None, None
            elif weekday_name in weekly_off_days:
                status, check_in, check_out = "holiday", None, None
            else:
                punches = db.execute(
                    "SELECT punch_time FROM punch_logs WHERE company_id=? AND emp_code=? AND date(punch_time)=? ORDER BY punch_time",
                    (company["id"], emp["emp_code"], d_str),
                ).fetchall()
                if punches:
                    times = [p["punch_time"] for p in punches]
                    check_in = times[0]
                    check_out = times[-1] if len(times) > 1 else None
                    in_time = datetime.strptime(check_in, "%Y-%m-%d %H:%M:%S").time()
                    grace_limit = (datetime.combine(d, shift_start) + timedelta(minutes=grace)).time()
                    status = "late" if in_time > grace_limit else "present"
                else:
                    status, check_in, check_out = "absent", None, None

            existing = db.execute(
                "SELECT id, status FROM attendance WHERE employee_id=? AND att_date=?", (emp["id"], d_str)
            ).fetchone()
            if existing:
                if existing["status"] == "leave":
                    continue  # don't overwrite manually marked leave
                db.execute(
                    "UPDATE attendance SET check_in=?, check_out=?, status=? WHERE id=?",
                    (check_in, check_out, status, existing["id"]),
                )
            else:
                db.execute(
                    "INSERT INTO attendance (company_id, employee_id, att_date, check_in, check_out, status) VALUES (?,?,?,?,?,?)",
                    (company["id"], emp["id"], d_str, check_in, check_out, status),
                )
            updated += 1

    db.commit()
    flash(f"Attendance calculate ho gayi ({updated} din/employee records).", "success")
    return redirect(url_for("attendance", month=month, year=year))


@app.route("/attendance/<int:att_id>/mark-leave", methods=["POST"])
@login_required
def mark_leave(att_id):
    db = get_db()
    db.execute("UPDATE attendance SET status='leave', check_in=NULL, check_out=NULL WHERE id=?", (att_id,))
    db.commit()
    flash("Leave mark ho gayi.", "success")
    return redirect(request.referrer or url_for("attendance"))


# --------------------------------------------------------------------------
# Loans / Advances
# --------------------------------------------------------------------------
@app.route("/loans", methods=["GET", "POST"])
@login_required
def loans():
    company = active_company()
    if not company:
        return redirect(url_for("dashboard"))
    db = get_db()
    if request.method == "POST":
        amount = float(request.form["amount"])
        installment = float(request.form["monthly_installment"])
        db.execute(
            "INSERT INTO loans (employee_id, loan_type, amount, monthly_installment, remaining_balance, start_date, status, notes) "
            "VALUES (?,?,?,?,?,?,?,?)",
            (
                request.form["employee_id"],
                request.form["loan_type"],
                amount,
                installment,
                amount,
                request.form.get("start_date") or date.today().isoformat(),
                "active",
                request.form.get("notes", ""),
            ),
        )
        db.commit()
        flash("Loan/Advance add ho gaya.", "success")
        return redirect(url_for("loans"))

    rows = db.execute(
        "SELECT l.*, e.name, e.emp_code FROM loans l JOIN employees e ON e.id=l.employee_id "
        "WHERE e.company_id=? ORDER BY l.status, l.created_at DESC",
        (company["id"],),
    ).fetchall()
    employees_rows = db.execute(
        "SELECT * FROM employees WHERE company_id=? AND status='active' ORDER BY name", (company["id"],)
    ).fetchall()
    return render_template("loans.html", loans=rows, employees=employees_rows)


@app.route("/loans/<int:loan_id>/close", methods=["POST"])
@login_required
def close_loan(loan_id):
    db = get_db()
    db.execute("UPDATE loans SET status='closed', remaining_balance=0 WHERE id=?", (loan_id,))
    db.commit()
    flash("Loan close ho gaya.", "success")
    return redirect(url_for("loans"))


# --------------------------------------------------------------------------
# Payroll
# --------------------------------------------------------------------------
@app.route("/payroll")
@login_required
def payroll():
    company = active_company()
    if not company:
        return redirect(url_for("dashboard"))
    db = get_db()
    runs = db.execute(
        "SELECT * FROM payroll_runs WHERE company_id=? ORDER BY year DESC, month DESC", (company["id"],)
    ).fetchall()
    return render_template("payroll.html", runs=runs, today=date.today())


@app.route("/payroll/generate", methods=["POST"])
@login_required
def payroll_generate():
    company = active_company()
    month = int(request.form["month"])
    year = int(request.form["year"])
    db = get_db()

    run = db.execute(
        "SELECT * FROM payroll_runs WHERE company_id=? AND month=? AND year=?", (company["id"], month, year)
    ).fetchone()
    if run:
        run_id = run["id"]
        db.execute("DELETE FROM payroll_items WHERE payroll_run_id=?", (run_id,))
    else:
        cur = db.execute(
            "INSERT INTO payroll_runs (company_id, month, year) VALUES (?,?,?)", (company["id"], month, year)
        )
        run_id = cur.lastrowid

    att_rows = db.execute(
        "SELECT employee_id, status, COUNT(*) c FROM attendance "
        "WHERE company_id=? AND strftime('%m',att_date)=? AND strftime('%Y',att_date)=? "
        "GROUP BY employee_id, status",
        (company["id"], f"{month:02d}", str(year)),
    ).fetchall()

    att_by_emp = {}
    for r in att_rows:
        att_by_emp.setdefault(r["employee_id"], {})[r["status"]] = r["c"]

    employees_rows = db.execute(
        "SELECT * FROM employees WHERE company_id=? AND status='active'", (company["id"],)
    ).fetchall()

    for emp in employees_rows:
        counts = att_by_emp.get(emp["id"], {})
        present = counts.get("present", 0) + counts.get("late", 0)
        absent = counts.get("absent", 0)
        leave = counts.get("leave", 0)
        holiday = counts.get("holiday", 0)
        working_days = present + absent + leave  # holidays/weekly-offs excluded

        basic = emp["basic_salary"] or 0
        per_day = (basic / working_days) if working_days > 0 else 0
        absent_deduction = round(absent * per_day, 2)

        active_loans = db.execute(
            "SELECT * FROM loans WHERE employee_id=? AND status='active'", (emp["id"],)
        ).fetchall()
        loan_deduction = 0.0
        for loan in active_loans:
            installment = min(loan["monthly_installment"], loan["remaining_balance"])
            loan_deduction += installment
            new_balance = round(loan["remaining_balance"] - installment, 2)
            db.execute(
                "UPDATE loans SET remaining_balance=?, status=? WHERE id=?",
                (new_balance, "closed" if new_balance <= 0 else "active", loan["id"]),
            )
        loan_deduction = round(loan_deduction, 2)

        gross = basic - absent_deduction
        net = round(gross - loan_deduction, 2)

        db.execute(
            "INSERT INTO payroll_items (payroll_run_id, employee_id, basic_salary, working_days, present_days, "
            "absent_days, leave_days, per_day_rate, absent_deduction, loan_deduction, bonus, other_deduction, net_salary) "
            "VALUES (?,?,?,?,?,?,?,?,?,?,0,0,?)",
            (run_id, emp["id"], basic, working_days, present, absent, leave, round(per_day, 2), absent_deduction, loan_deduction, net),
        )

    db.commit()
    flash("Payroll generate ho gayi.", "success")
    return redirect(url_for("payroll_detail", run_id=run_id))


@app.route("/payroll/<int:run_id>")
@login_required
def payroll_detail(run_id):
    db = get_db()
    run = db.execute("SELECT * FROM payroll_runs WHERE id=?", (run_id,)).fetchone()
    items = db.execute(
        "SELECT pi.*, e.name, e.emp_code, e.designation FROM payroll_items pi "
        "JOIN employees e ON e.id=pi.employee_id WHERE pi.payroll_run_id=? ORDER BY e.name",
        (run_id,),
    ).fetchall()
    total_net = sum(i["net_salary"] for i in items)
    return render_template("payroll_detail.html", run=run, items=items, total_net=total_net)


@app.route("/payroll/<int:run_id>/item/<int:item_id>/update", methods=["POST"])
@login_required
def payroll_item_update(run_id, item_id):
    db = get_db()
    item = db.execute("SELECT * FROM payroll_items WHERE id=?", (item_id,)).fetchone()
    bonus = float(request.form.get("bonus") or 0)
    other_deduction = float(request.form.get("other_deduction") or 0)
    net = round(item["basic_salary"] - item["absent_deduction"] - item["loan_deduction"] + bonus - other_deduction, 2)
    db.execute(
        "UPDATE payroll_items SET bonus=?, other_deduction=?, net_salary=? WHERE id=?",
        (bonus, other_deduction, net, item_id),
    )
    db.commit()
    flash("Payslip update ho gaya.", "success")
    return redirect(url_for("payroll_detail", run_id=run_id))


@app.route("/payroll/<int:run_id>/export")
@login_required
def payroll_export(run_id):
    db = get_db()
    run = db.execute("SELECT * FROM payroll_runs WHERE id=?", (run_id,)).fetchone()
    company = db.execute("SELECT * FROM companies WHERE id=?", (run["company_id"],)).fetchone()
    items = db.execute(
        "SELECT pi.*, e.name, e.emp_code, e.designation FROM payroll_items pi "
        "JOIN employees e ON e.id=pi.employee_id WHERE pi.payroll_run_id=? ORDER BY e.name",
        (run_id,),
    ).fetchall()

    data = []
    for i in items:
        data.append(
            {
                "Emp Code": i["emp_code"],
                "Name": i["name"],
                "Designation": i["designation"],
                "Basic Salary": i["basic_salary"],
                "Working Days": i["working_days"],
                "Present": i["present_days"],
                "Absent": i["absent_days"],
                "Leave": i["leave_days"],
                "Per Day Rate": i["per_day_rate"],
                "Absent Deduction": i["absent_deduction"],
                "Loan/Advance Deduction": i["loan_deduction"],
                "Bonus": i["bonus"],
                "Other Deduction": i["other_deduction"],
                "Net Salary": i["net_salary"],
            }
        )
    df = pd.DataFrame(data)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Payroll")
    buf.seek(0)
    fname = f"{company['name']}_Payroll_{run['month']:02d}-{run['year']}.xlsx".replace(" ", "_")
    return send_file(buf, as_attachment=True, download_name=fname,
                      mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# --------------------------------------------------------------------------
# Holidays (simple management)
# --------------------------------------------------------------------------
@app.route("/holidays", methods=["GET", "POST"])
@login_required
def holidays():
    company = active_company()
    if not company:
        return redirect(url_for("dashboard"))
    db = get_db()
    if request.method == "POST":
        db.execute(
            "INSERT INTO holidays (company_id, holiday_date, name) VALUES (?,?,?)",
            (company["id"], request.form["holiday_date"], request.form.get("name", "")),
        )
        db.commit()
        flash("Holiday add ho gayi.", "success")
        return redirect(url_for("holidays"))
    rows = db.execute(
        "SELECT * FROM holidays WHERE company_id=? ORDER BY holiday_date DESC", (company["id"],)
    ).fetchall()
    return render_template("holidays.html", holidays=rows)


# --------------------------------------------------------------------------
if __name__ == "__main__":
    init_db()
    app.run(host="0.0.0.0", port=5000, debug=False)
