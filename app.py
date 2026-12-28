import os, sqlite3, calendar, io
from copy import copy
from datetime import datetime, date, timedelta
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, session, flash, send_file, abort
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.environ.get("OT_DATABASE", os.path.join(APP_DIR, "ot_portal.db"))
MASTER_PATH = os.environ.get("MASTER_FILE", os.path.join(APP_DIR, "master_data.xlsx"))
TEMPLATE_PATH = os.environ.get("OT_TEMPLATE", os.path.join(APP_DIR, "ot_template.xlsx"))
SECRET_KEY = os.environ.get("SECRET_KEY", "change-this-before-public-hosting")
SUPERVISOR_FILE = os.environ.get("SUPERVISOR_FILE", os.path.join(APP_DIR, "supervisor_logins.xlsx"))

def load_supervisor_logins():
    """Read supervisor IDs and passwords from the separate Excel workbook."""
    if not os.path.exists(SUPERVISOR_FILE):
        return {}
    wb = load_workbook(SUPERVISOR_FILE, read_only=True, data_only=True)
    try:
        ws = wb["Supervisor Logins"] if "Supervisor Logins" in wb.sheetnames else wb.active
        headers = [cell_str(c.value).strip().upper() for c in ws[1]]
        id_idx = next((i for i, h in enumerate(headers) if h in ("SUPERVISOR ID", "EMPLOYEE ID", "EMP ID")), None)
        pw_idx = next((i for i, h in enumerate(headers) if h in ("PASSWORD", "SUPERVISOR PASSWORD")), None)
        if id_idx is None or pw_idx is None:
            raise RuntimeError("Supervisor login workbook must contain Supervisor ID and Password columns.")
        logins = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            sid = cell_str(row[id_idx]) if id_idx < len(row) else ""
            password = cell_str(row[pw_idx]) if pw_idx < len(row) else ""
            if sid and password:
                logins[sid] = password
        return logins
    finally:
        wb.close()

app = Flask(__name__)
app.secret_key = SECRET_KEY

SHIFTS = {
    "A": ("06:00", "14:00"),
    "B": ("14:00", "22:00"),
    "C": ("22:00", "06:00"),
    "G1": ("08:00", "16:30"),
    "G2": ("09:00", "17:30"),
}

def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    with db() as con:
        con.execute("""CREATE TABLE IF NOT EXISTS employees (
            emp_id TEXT PRIMARY KEY, emp_name TEXT, designation TEXT, department TEXT,
            dept_division TEXT, location TEXT, contractor TEXT, reason TEXT,
            approver TEXT, station TEXT)""")
        con.execute("""CREATE TABLE IF NOT EXISTS ot_entries (
            id INTEGER PRIMARY KEY AUTOINCREMENT, emp_id TEXT NOT NULL, ot_date TEXT NOT NULL,
            actual_shift TEXT NOT NULL, ot_shift TEXT NOT NULL, from_time TEXT NOT NULL,
            to_time TEXT NOT NULL, total_minutes INTEGER NOT NULL, created_at TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'Pending', approved_by TEXT, approved_at TEXT,
            FOREIGN KEY(emp_id) REFERENCES employees(emp_id))""")
        # Safe migration for databases created by earlier portal versions.
        columns = {row[1] for row in con.execute("PRAGMA table_info(ot_entries)").fetchall()}
        if "status" not in columns:
            con.execute("ALTER TABLE ot_entries ADD COLUMN status TEXT NOT NULL DEFAULT 'Pending'")
        if "approved_by" not in columns:
            con.execute("ALTER TABLE ot_entries ADD COLUMN approved_by TEXT")
        if "approved_at" not in columns:
            con.execute("ALTER TABLE ot_entries ADD COLUMN approved_at TEXT")
        con.execute("CREATE INDEX IF NOT EXISTS idx_ot_date ON ot_entries(ot_date)")
        con.execute("CREATE INDEX IF NOT EXISTS idx_ot_emp ON ot_entries(emp_id)")

def cell_str(v):
    if v is None: return ""
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()

def import_master():
    if not os.path.exists(MASTER_PATH):
        return
    wb = load_workbook(MASTER_PATH, data_only=True)
    ws = wb.active
    headers = [cell_str(c.value).upper() for c in ws[1]]
    aliases = {
        "emp_id": ["EMP ID", "EMPLOYEE ID"],
        "emp_name": ["EMP NAME", "EMPLOYEE NAME"],
        "designation": ["DESIGNATION"],
        "department": ["DEPARTMENT"],
        "dept_division": ["DEPARTMENT DIVISION", "DIVISION"],
        "location": ["LOCATION"],
        "contractor": ["MTAR /THIRD PARTY", "MTAR / THIRD PARTY", "MTAR / 3RD PARTY"],
        "reason": ["REASON FOR OT"],
        "approver": ["OT APROVAL", "OT APPROVAL", "OT'S APPROVER (EMP. CODE)"],
        "station": ["STATION", "WORKING STATION"]
    }
    indexes = {}
    for key, names in aliases.items():
        indexes[key] = next((headers.index(n) for n in names if n in headers), None)
    if indexes["emp_id"] is None:
        raise RuntimeError("Master workbook must contain an EMP ID column.")
    with db() as con:
        for row in ws.iter_rows(min_row=2, values_only=True):
            emp_id = cell_str(row[indexes["emp_id"]]) if indexes["emp_id"] < len(row) else ""
            if not emp_id or emp_id.lower() == "none": continue
            vals = {}
            for key, idx in indexes.items():
                vals[key] = cell_str(row[idx]) if idx is not None and idx < len(row) else ""
            con.execute("""INSERT INTO employees
                (emp_id,emp_name,designation,department,dept_division,location,contractor,reason,approver,station)
                VALUES (?,?,?,?,?,?,?,?,?,?)
                ON CONFLICT(emp_id) DO UPDATE SET
                emp_name=excluded.emp_name, designation=excluded.designation, department=excluded.department,
                dept_division=excluded.dept_division, location=excluded.location, contractor=excluded.contractor,
                reason=excluded.reason, approver=excluded.approver, station=excluded.station""",
                (emp_id, vals["emp_name"], vals["designation"], vals["department"], vals["dept_division"],
                 vals["location"], vals["contractor"], vals["reason"], vals["approver"], vals["station"]))
    wb.close()

def login_required(role=None):
    def deco(fn):
        @wraps(fn)
        def wrapped(*args, **kwargs):
            if not session.get("emp_id"):
                return redirect(url_for("login"))
            if role and session.get("role") != role:
                abort(403)
            return fn(*args, **kwargs)
        return wrapped
    return deco

def calc_minutes(start, end):
    a = datetime.strptime(start, "%H:%M")
    b = datetime.strptime(end, "%H:%M")
    mins = int((b-a).total_seconds()/60)
    if mins <= 0: mins += 24*60
    return mins

@app.route("/", methods=["GET","POST"])
def login():
    if session.get("emp_id"):
        return redirect(url_for("supervisor" if session.get("role")=="supervisor" else "employee"))
    if request.method == "POST":
        emp_id = request.form.get("emp_id","").strip()
        if request.form.get("mode") == "supervisor":
            password = request.form.get("password","")
            if emp_id in load_supervisor_logins() and password == load_supervisor_logins().get(emp_id):
                session.clear(); session["emp_id"]=emp_id; session["role"]="supervisor"
                return redirect(url_for("supervisor"))
            flash("Supervisor ID or password is incorrect.", "error")
        else:
            with db() as con:
                employee = con.execute("SELECT * FROM employees WHERE emp_id=?", (emp_id,)).fetchone()
            if employee:
                session.clear(); session["emp_id"]=emp_id; session["role"]="employee"
                return redirect(url_for("employee"))
            flash("Employee ID was not found in the master data.", "error")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/employee", methods=["GET","POST"])
@login_required("employee")
def employee():
    with db() as con:
        emp = con.execute("SELECT * FROM employees WHERE emp_id=?", (session["emp_id"],)).fetchone()
        if request.method == "POST":
            ot_date = request.form.get("ot_date","")
            week_off = request.form.get("week_off") == "1"
            actual = "Week Off" if week_off else request.form.get("actual_shift","")
            ot_shift = request.form.get("ot_shift","")
            start = request.form.get("from_time","")
            end = request.form.get("to_time","")
            try:
                parsed_date = date.fromisoformat(ot_date)
                if parsed_date > date.today():
                    raise ValueError("Future OT dates are not allowed.")
                if (not week_off and actual not in SHIFTS) or ot_shift not in SHIFTS:
                    raise ValueError("Invalid shift.")
                datetime.strptime(start,"%H:%M"); datetime.strptime(end,"%H:%M")
                # Only half-hour increments are accepted (00 or 30 minutes).
                if start[3:] not in ("00", "30") or end[3:] not in ("00", "30"):
                    raise ValueError("Times must use 00 or 30 minutes.")
                minutes = calc_minutes(start,end)
                if minutes < 120 or minutes > 960:
                    raise ValueError("OT duration must be between 2 and 16 hours.")
                con.execute("""INSERT INTO ot_entries
                    (emp_id,ot_date,actual_shift,ot_shift,from_time,to_time,total_minutes,created_at,status)
                    VALUES (?,?,?,?,?,?,?,?, 'Pending')""",
                    (session["emp_id"],ot_date,actual,ot_shift,start,end,minutes,datetime.now().isoformat(timespec="seconds")))
                flash("Overtime entry submitted and sent to your supervisor for approval.", "success")
                return redirect(url_for("employee", month=ot_date[:7]))
            except Exception as exc:
                message = str(exc) if str(exc) in (
                    "Future OT dates are not allowed.",
                    "Times must use 00 or 30 minutes.",
                    "OT duration must be between 2 and 16 hours.",
                ) else "Please check the date, shifts and time values."
                flash(message, "error")
        entries = con.execute("SELECT * FROM ot_entries WHERE emp_id=? ORDER BY ot_date DESC,id DESC LIMIT 50",
                              (session["emp_id"],)).fetchall()
    month = request.args.get("month", "")
    try:
        first = datetime.strptime(month, "%Y-%m").date()
    except ValueError:
        first = date.today().replace(day=1)
    month = first.strftime("%Y-%m")
    with db() as con:
        # Full month, independent of the 50-row history above.
        rows = con.execute("""SELECT ot_date, status, total_minutes FROM ot_entries
            WHERE emp_id=? AND substr(ot_date,1,7)=?""", (session["emp_id"], month)).fetchall()
    days = [0] * calendar.monthrange(first.year, first.month)[1]
    for r in rows:
        days[int(r["ot_date"][8:10]) - 1] += r["total_minutes"]
    total = sum(days)
    approved = sum(r["total_minutes"] for r in rows if r["status"] == "Approved")
    summary = {"month": month, "label": first.strftime("%B %Y"), "total": total / 60,
               "approved": approved / 60, "pending": (total - approved) / 60,
               "days": [m / 60 for m in days], "peak": max(days) / 60 or 1}
    return render_template("employee.html", emp=emp, entries=entries, shifts=SHIFTS, summary=summary)

@app.route("/supervisor")
@login_required("supervisor")
def supervisor():
    start = request.args.get("start","")
    end = request.args.get("end","")
    emp_id = request.args.get("emp_id","").strip()
    query = """SELECT o.*,e.emp_name,e.designation,e.department,e.dept_division,e.location,
               e.contractor,e.reason,e.approver,e.station FROM ot_entries o
               JOIN employees e ON e.emp_id=o.emp_id WHERE 1=1"""
    params=[]
    if start: query += " AND o.ot_date>=?"; params.append(start)
    if end: query += " AND o.ot_date<=?"; params.append(end)
    if emp_id: query += " AND o.emp_id=?"; params.append(emp_id)
    query += " ORDER BY o.ot_date DESC,o.id DESC"
    with db() as con:
        rows=con.execute(query,params).fetchall()
        count=con.execute("SELECT COUNT(*) n FROM ot_entries").fetchone()["n"]
        pending_count=con.execute("SELECT COUNT(*) n FROM ot_entries WHERE status='Pending'").fetchone()["n"]
        employees=con.execute("SELECT emp_id,emp_name FROM employees ORDER BY emp_name").fetchall()
    return render_template("supervisor.html", rows=rows, count=count, pending_count=pending_count, employees=employees,
                           start=start,end=end,selected_emp=emp_id)

@app.route("/supervisor/ot/<int:entry_id>/approve", methods=["POST"])
@login_required("supervisor")
def approve_ot(entry_id):
    with db() as con:
        entry = con.execute("SELECT id,status FROM ot_entries WHERE id=?", (entry_id,)).fetchone()
        if entry is None:
            abort(404)
        if entry["status"] == "Pending":
            con.execute("UPDATE ot_entries SET status='Approved', approved_by=?, approved_at=? WHERE id=? AND status='Pending'",
                        (session["emp_id"], datetime.now().isoformat(timespec="seconds"), entry_id))
            flash("OT entry approved successfully.", "success")
        else:
            flash("This OT entry has already been processed.", "error")
    return redirect(request.referrer or url_for("supervisor"))

@app.route("/supervisor/export")
@login_required("supervisor")
def export():
    start=request.args.get("start",""); end=request.args.get("end",""); emp_id=request.args.get("emp_id","").strip()
    with db() as con:
        query="""SELECT o.*,e.emp_name,e.designation,e.department,e.dept_division,e.location,
                 e.contractor,e.reason,e.approver,e.station FROM ot_entries o
                 JOIN employees e ON e.emp_id=o.emp_id WHERE 1=1"""
        params=[]
        if start: query+=" AND o.ot_date>=?"; params.append(start)
        if end: query+=" AND o.ot_date<=?"; params.append(end)
        if emp_id: query+=" AND o.emp_id=?"; params.append(emp_id)
        query+=" ORDER BY o.ot_date,o.id"
        rows=con.execute(query,params).fetchall()
    if not os.path.exists(TEMPLATE_PATH): abort(500,"OT template file is missing.")
    wb=load_workbook(TEMPLATE_PATH)
    ws=wb.active
    # The provided template has title rows 1-2 and headers on row 3.
    headers=[cell_str(c.value).strip().upper() for c in ws[3]]
    colmap={h:i+1 for i,h in enumerate(headers) if h}
    if "APPROVAL STATUS" not in colmap:
        approval_col = ws.max_column + 1
        ws.cell(3, approval_col, "APPROVAL STATUS")
        ws.cell(3, approval_col)._style = copy(ws.cell(3, 16)._style)
        ws.cell(3, approval_col).alignment = Alignment(horizontal="center",vertical="center",wrap_text=True)
        ws.column_dimensions[get_column_letter(approval_col)].width = 18
        colmap["APPROVAL STATUS"] = approval_col
    station_col=colmap.get("STATION")
    if not station_col:
        station_col=ws.max_column+1
        ws.cell(3,station_col,"STATION")
        ws.cell(3,station_col)._style=ws.cell(3,16)._style
        ws.cell(3,station_col).alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        ws.column_dimensions[get_column_letter(station_col)].width=18
    # Preserve the formatting from the template's first data row before clearing it.
    style_source = {}
    if ws.max_row >= 4:
        style_source = {cell.column: copy(cell._style) for cell in ws[4]}
        ws.delete_rows(4, ws.max_row - 3)
    for serial,r in enumerate(rows,1):
        rr=ws.max_row+1
        values={
            "SL.NO":serial,"DATE":r["ot_date"],"EMPLOYEE ID":r["emp_id"],"EMPLOYEE NAME":r["emp_name"],
            "DESIGNATION":r["designation"],"DEPARTMENT":r["department"],"DIVISION":r["dept_division"],
            "LOCATION":r["location"],"MTAR / 3RD PARTY":r["contractor"],"ACTUAL SHIFT":r["actual_shift"],
            "OT SHIFT":r["ot_shift"],"OT FROM TIME":r["from_time"],"OT TO TIME":r["to_time"],
            "TOTAL OT HRS":round(r["total_minutes"]/60,2),"REASON FOR OT":r["reason"],
            "OT'S APPROVER (EMP. CODE)":r["approver"],"STATION":r["station"],
            "APPROVAL STATUS":r["status"]
        }
        for h,val in values.items():
            c=colmap.get(h)
            if c:
                cell=ws.cell(rr,c,val)
                if c in style_source and style_source[c] is not None: cell._style=copy(style_source[c])
                if h=="DATE": cell.number_format="dd-mm-yyyy"
                if h in ("OT FROM TIME","OT TO TIME"): cell.number_format="hh:mm"
    out=io.BytesIO(); wb.save(out); out.seek(0)
    fname="OT_Report"+(f"_{start}_to_{end}" if start or end else "_All")+".xlsx"
    return send_file(out,as_attachment=True,download_name=fname,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/health")
def health():
    return {"status":"ok"}

init_db()
import_master()

@app.context_processor
def inject_today():
    return {'today': date.today().isoformat()}

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT",5000)), debug=False)
