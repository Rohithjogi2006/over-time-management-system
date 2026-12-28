# OT Management Portal

A Flask + SQLite web application using the supplied Excel files.

## Included
- Employee login using Employee ID (no employee password)
- Employee details imported from `master_data.xlsx`
- A, B, C, G1 and G2 shift options
- OT duration calculation including overnight periods
- Multiple entries per employee per date
- Employee submission history
- Supervisor dashboard, date/employee filters and Excel export
- Export uses `ot_template.xlsx` and adds a STATION column

## Run on Windows 10/11

1. Install Python 3.11 or newer from https://www.python.org/downloads/
   During setup, tick **Add Python to PATH**.
2. Extract this ZIP to a folder, for example `C:\OT-Portal`.
3. Open Command Prompt in that folder.
4. Run:

```bat
py -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
set SECRET_KEY=replace-with-a-long-random-secret
set SUPERVISOR_IDS=1003050,1003163,1003569,1003769,I60399
set SUPERVISOR_PASSWORD=Welcome@123
python app.py
```

5. Open http://127.0.0.1:5000 in your browser.

Default supervisor ID is `310050`; default password is `change-me-now`.
Set your own password before use.

## Let coworkers access it on the same office network

Run `ipconfig` in Command Prompt and find your laptop's IPv4 address (for example `192.168.1.25`). On the laptop, allow Python/port 5000 through Windows Firewall on a **Private network**. Coworkers open:

`http://YOUR-LAPTOP-IP:5000`

Your laptop must remain powered on, connected to the network, and running the app. This is suitable only for a controlled internal test, not public internet hosting.

## Hosting online

For access from anywhere, deploy the app to a hosting provider that supports Python web services (for example Render, Railway, or a company-managed server). Use:
- Start command: `gunicorn app:app`
- Environment variables: `SECRET_KEY`, `SUPERVISOR_IDS` (comma-separated), `SUPERVISOR_PASSWORD`
- Persistent disk/storage mounted for `ot_portal.db` (set `OT_DATABASE` to a path on it)
- Upload `master_data.xlsx` and `ot_template.xlsx` with the app, or configure `MASTER_FILE` and `OT_TEMPLATE`.

Do not deploy with the default supervisor password. Employee-ID-only login is not identity verification: anyone who knows an employee ID can submit as that employee. For real company use, get IT approval and add OTP/PIN/SSO, HTTPS, backups, audit logs and role-based access controls.

## Updating employee master data

Replace `master_data.xlsx` with the updated file and restart the application. On startup, employee rows are imported/updated. Add a `STATION` column to the master workbook and populate each employee's station. The station value is not currently present in the supplied master workbook.

## Important data notes
- The master workbook has `DEPARTMENT` and `DEPARTMENT DIVISION`; the app maps them to the OT template's `DEPARTMENT` and `DIVISION`.
- The provided master has `MTAR /THIRD PARTY`; values such as `MTAR` and `FTE` are preserved as supplied.
- The app adds a `STATION` column to the exported OT workbook because the supplied OT template has no station column.
- The OT template has title rows 1–2 and column headers in row 3.


Supervisor accounts configured by default:
- 1003050
- 1003163
- 1003569
- 1003769
- I60399

Shared supervisor password: `Welcome@123`. Change it before exposing the portal beyond a trusted internal network.


## Supervisor login configuration

Supervisor accounts are stored in `supervisor_logins.xlsx`, on the `Supervisor Logins` sheet.
The workbook must contain `Supervisor ID` and `Password` columns. The application reads this file
when a supervisor attempts to sign in. Keep the file alongside `app.py`, or set the
`SUPERVISOR_FILE` environment variable to its deployed path.

For hosting, upload this workbook as a private server-side file (not to a public/static folder).
If you change the accounts or passwords, update the workbook and redeploy/restart as required by
your hosting platform. The current workbook uses the shared password requested by the user.
A shared/plain-text password is not recommended for production; use individual accounts and
hashed passwords or company SSO before exposing employee data publicly.


## Supervisor OT approval workflow

Every new employee OT submission is saved with **Pending** status. A supervisor must sign in and click **Approve** for each entry. Approval is restricted to supervisor sessions and is recorded with the supervisor ID and approval timestamp. Employees can see the current approval status in their recent submissions. The Excel export includes the approval status.

When deploying, keep the SQLite database on persistent storage and back it up before replacing application files. Existing database records are migrated automatically and are marked Pending if they do not already have an approval status.
