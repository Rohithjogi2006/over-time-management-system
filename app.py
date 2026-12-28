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
            FOREIGN KEY(emp_id) REFERENCES employees(emp_id))""")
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
            actual = request.form.get("actual_shift","")
            ot_shift = request.form.get("ot_shift","")
            start = request.form.get("from_time","")
            end = request.form.get("to_time","")
            try:
                date.fromisoformat(ot_date)
                if actual not in SHIFTS or ot_shift not in SHIFTS: raise ValueError()
                datetime.strptime(start,"%H:%M"); datetime.strptime(end,"%H:%M")
                minutes = calc_minutes(start,end)
                if minutes > 24*60: raise ValueError()
                con.execute("""INSERT INTO ot_entries
                    (emp_id,ot_date,actual_shift,ot_shift,from_time,to_time,total_minutes,created_at)
                    VALUES (?,?,?,?,?,?,?,?)""",
                    (session["emp_id"],ot_date,actual,ot_shift,start,end,minutes,datetime.now().isoformat(timespec="seconds")))
                flash("Overtime entry submitted successfully.", "success")
                return redirect(url_for("employee"))
            except Exception:
                flash("Please check the date, shifts and time values.", "error")
        entries = con.execute("SELECT * FROM ot_entries WHERE emp_id=? ORDER BY ot_date DESC,id DESC LIMIT 50",
                              (session["emp_id"],)).fetchall()
    return render_template("employee.html", emp=emp, entries=entries, shifts=SHIFTS)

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
        employees=con.execute("SELECT emp_id,emp_name FROM employees ORDER BY emp_name").fetchall()
    return render_template("supervisor.html", rows=rows, count=count, employees=employees,
                           start=start,end=end,selected_emp=emp_id)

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
            "OT'S APPROVER (EMP. CODE)":r["approver"],"STATION":r["station"]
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
