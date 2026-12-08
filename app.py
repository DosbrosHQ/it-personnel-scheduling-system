import streamlit as st
import psycopg
from psycopg.rows import dict_row
import hashlib
import secrets
import os
import base64
import pyotp
import qrcode
from datetime import date, datetime, time, timedelta
from io import BytesIO
from calendar import monthrange
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

APP_TITLE = "IT Personnel Scheduling and OT/ND Management"
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
SECTION_DEFAULT = "IT SOLUTIONS AND DATA CENTER OPERATIONS"
OT_CODE = 801
ND_CODE = 803
INITIAL_TEMP_PASSWORD = "TempP@ss1234"

st.set_page_config(page_title=APP_TITLE, page_icon="🗓️", layout="wide")


# ---------------------------- Database and security ----------------------------
class DBConnection:
    """Small compatibility wrapper around psycopg 3 for this Streamlit app."""
    def __init__(self, connection):
        self.connection = connection

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        try:
            if exc_type is None:
                self.connection.commit()
            else:
                self.connection.rollback()
        finally:
            self.connection.close()

    def execute(self, query, params=None):
        # Existing application queries use SQLite-style positional question marks.
        return self.connection.execute(query.replace("?", "%s"), params or ())

    def executemany(self, query, seq_of_params):
        # psycopg 3 exposes executemany() on cursors, not on connections.
        with self.connection.cursor() as cursor:
            cursor.executemany(query.replace("?", "%s"), seq_of_params)


def db():
    if not DATABASE_URL:
        raise RuntimeError(
            "DATABASE_URL is not configured. Add your Neon PostgreSQL connection string "
            "to the Render environment variables before starting the application."
        )
    return DBConnection(psycopg.connect(DATABASE_URL, row_factory=dict_row, connect_timeout=10))


def init_db():
    with db() as con:
        statements = [
            """CREATE TABLE IF NOT EXISTS users (
                id BIGSERIAL PRIMARY KEY,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL CHECK(role IN ('admin','manager','staff')),
                surname TEXT NOT NULL,
                given_name TEXT NOT NULL,
                personnel_no TEXT,
                employee_type TEXT NOT NULL CHECK(employee_type IN ('Confi','RF','N/A')),
                section TEXT NOT NULL DEFAULT '',
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL,
                must_change_password INTEGER NOT NULL DEFAULT 1,
                totp_secret TEXT,
                totp_enabled INTEGER NOT NULL DEFAULT 0
            )""",
            """CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            )""",
            """CREATE TABLE IF NOT EXISTS schedules (
                id BIGSERIAL PRIMARY KEY,
                user_id BIGINT NOT NULL REFERENCES users(id),
                duty_date TEXT NOT NULL,
                is_free INTEGER NOT NULL DEFAULT 0,
                start_time TEXT,
                end_time TEXT,
                break_type TEXT NOT NULL DEFAULT 'None',
                break_start TEXT,
                break_end TEXT,
                dws TEXT,
                remarks TEXT,
                modality TEXT NOT NULL DEFAULT 'Regular',
                required_hours DOUBLE PRECISION NOT NULL DEFAULT 8,
                is_holiday INTEGER NOT NULL DEFAULT 0,
                UNIQUE(user_id, duty_date)
            )""",
            """CREATE TABLE IF NOT EXISTS user_recovery_codes (
                id BIGSERIAL PRIMARY KEY,
                user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
                code_hash TEXT NOT NULL,
                used_at TEXT
            )""",
            """CREATE TABLE IF NOT EXISTS claims (
                id BIGSERIAL PRIMARY KEY,
                user_id BIGINT NOT NULL REFERENCES users(id),
                claim_type TEXT NOT NULL CHECK(claim_type IN ('OT','ND')),
                start_date TEXT NOT NULL,
                end_date TEXT NOT NULL,
                start_time TEXT NOT NULL,
                end_time TEXT NOT NULL,
                total_hours DOUBLE PRECISION NOT NULL,
                reason TEXT NOT NULL,
                type_code INTEGER NOT NULL,
                status TEXT NOT NULL DEFAULT 'Pending',
                submitted_at TEXT NOT NULL,
                reviewed_by BIGINT REFERENCES users(id),
                review_note TEXT
            )""",
            "ALTER TABLE users ADD COLUMN IF NOT EXISTS must_change_password INTEGER NOT NULL DEFAULT 1",
            "ALTER TABLE users ADD COLUMN IF NOT EXISTS totp_secret TEXT",
            "ALTER TABLE users ADD COLUMN IF NOT EXISTS totp_enabled INTEGER NOT NULL DEFAULT 0",
            "ALTER TABLE schedules ADD COLUMN IF NOT EXISTS is_holiday INTEGER NOT NULL DEFAULT 0",
        ]
        for statement in statements:
            con.execute(statement)
        defaults = {
            "modality": "Regular",
            "required_hours": "8",
            "section": SECTION_DEFAULT,
            "ot_code": str(OT_CODE),
            "nd_code": str(ND_CODE),
        }
        for k, v in defaults.items():
            con.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO NOTHING", (k, v))


def setting(key, default=""):
    with db() as con:
        row = con.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
    return row["value"] if row else default


def set_setting(key, value):
    with db() as con:
        con.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                    (key, str(value)))


def hash_password(password, salt=None):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode(), salt.encode(), 240_000).hex()
    return f"{salt}${digest}"


def verify_password(password, stored):
    try:
        salt, digest = stored.split("$", 1)
        return secrets.compare_digest(hash_password(password, salt).split("$", 1)[1], digest)
    except Exception:
        return False


def authenticator_qr_data_uri(secret, username):
    uri = pyotp.TOTP(secret).provisioning_uri(
        name=username,
        issuer_name="IT Personnel Scheduling"
    )
    image = qrcode.make(uri)
    buffer = BytesIO()
    image.save(buffer, format="PNG")
    encoded = base64.b64encode(buffer.getvalue()).decode("ascii")
    return f"data:image/png;base64,{encoded}"


def create_recovery_codes(user_id, count=10):
    codes = [secrets.token_hex(5).upper() for _ in range(count)]
    with db() as con:
        con.execute("DELETE FROM user_recovery_codes WHERE user_id=?", (user_id,))
        con.executemany(
            "INSERT INTO user_recovery_codes(user_id,code_hash) VALUES(?,?)",
            [(user_id, hash_password(code)) for code in codes]
        )
    return codes


def consume_recovery_code(user_id, submitted_code):
    if not submitted_code:
        return False
    with db() as con:
        rows = con.execute(
            "SELECT id,code_hash FROM user_recovery_codes WHERE user_id=? AND used_at IS NULL",
            (user_id,)
        ).fetchall()
        for row in rows:
            if verify_password(submitted_code.strip().upper(), row["code_hash"]):
                con.execute(
                    "UPDATE user_recovery_codes SET used_at=? WHERE id=?",
                    (datetime.now().isoformat(), row["id"])
                )
                return True
    return False


def employees(active_only=True, employee_type=None):
    q = "SELECT * FROM users"
    clauses, args = [], []
    if active_only:
        clauses.append("active=1")
    if employee_type:
        clauses.append("employee_type=?")
        args.append(employee_type)
    if clauses:
        q += " WHERE " + " AND ".join(clauses)
    q += " ORDER BY surname, given_name"
    with db() as con:
        return con.execute(q, args).fetchall()


def full_name(user):
    return f"{user['surname']}, {user['given_name']}"


def cutoff_dates(year, month, half):
    last = monthrange(year, month)[1]
    if half == "1–15":
        return date(year, month, 1), date(year, month, 15)
    return date(year, month, 16), date(year, month, last)


def hours_between(start_d, start_t, end_d, end_t):
    start = datetime.combine(start_d, start_t)
    end = datetime.combine(end_d, end_t)
    return round((end - start).total_seconds() / 3600, 2)


def time_or_none(value):
    if not value:
        return None
    return time.fromisoformat(value)


def style_sheet(ws, header_row=1):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[header_row]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="D9E2F3")
    for row in ws.iter_rows():
        for cell in row:
            cell.border = Border(bottom=thin)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.freeze_panes = f"A{header_row+1}"
    ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 34)


def schedule_export(start, end):
    with db() as con:
        rows = con.execute("""
            SELECT s.*, u.surname, u.given_name
            FROM schedules s JOIN users u ON u.id=s.user_id
            WHERE s.duty_date BETWEEN ? AND ? AND u.active=1
            ORDER BY u.surname,u.given_name,s.duty_date
        """, (start.isoformat(), end.isoformat())).fetchall()
    wb = Workbook()
    ws = wb.active
    ws.title = "Regular Work Schedule"
    ws.append(["Regular Work Schedule"])
    ws.append(["EMPLOYEE", "WORK SCHEDULE (Dates)", None, "DWS",
               "WORK SCHEDULE (TIME)", None, "1 HR UNPAID BREAK (11-HOUR SHIFT)", None,
               "30 MIN PAID BREAK (10-HOUR SHIFT)", None, "REMARKS", "DECLARED HOLIDAY"])
    ws.merge_cells("B2:C2"); ws.merge_cells("E2:F2"); ws.merge_cells("G2:H2"); ws.merge_cells("I2:J2")
    ws.append([None, "FROM", "TO", None, "START", "END", "START", "END", "START", "END", None, "YES / NO"])
    for r in rows:
        d = date.fromisoformat(r["duty_date"])
        ws.append([
            f"{r['surname']}, {r['given_name']}", d.strftime("%d-%m-%Y"), d.strftime("%d-%m-%Y"),
            r["dws"] or ("FREE" if r["is_free"] else None),
            time_or_none(r["start_time"]), time_or_none(r["end_time"]),
            time_or_none(r["break_start"]) if r["break_type"] == "1 HR UNPAID" else None,
            time_or_none(r["break_end"]) if r["break_type"] == "1 HR UNPAID" else None,
            time_or_none(r["break_start"]) if r["break_type"] == "30 MIN PAID" else None,
            time_or_none(r["break_end"]) if r["break_type"] == "30 MIN PAID" else None,
            r["remarks"], "YES" if r["is_holiday"] else "NO"
        ])
    for row in ws.iter_rows(min_row=4, min_col=5, max_col=10):
        for c in row:
            if isinstance(c.value, time):
                c.number_format = "hh:mm"
    ws["A1"].font = Font(bold=True, size=14)
    for cell in ws[2]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for cell in ws[3]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "A4"
    ws.column_dimensions["A"].width = 28
    for c in "BCDEFGHIJKL":
        ws.column_dimensions[c].width = 16
    ws.auto_filter.ref = f"A3:L{ws.max_row}"
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def _shift_intervals(schedule):
    """Return actual worked intervals after excluding an unpaid break."""
    duty_date = date.fromisoformat(schedule["duty_date"])
    start_t = time_or_none(schedule["start_time"])
    end_t = time_or_none(schedule["end_time"])
    if not start_t or not end_t or schedule["is_free"]:
        return [], None, None

    shift_start = datetime.combine(duty_date, start_t)
    shift_end = datetime.combine(duty_date, end_t)
    if shift_end <= shift_start:
        shift_end += timedelta(days=1)

    intervals = [(shift_start, shift_end)]
    if schedule["break_type"] == "1 HR UNPAID" and schedule["break_start"] and schedule["break_end"]:
        bs = datetime.combine(duty_date, time_or_none(schedule["break_start"]))
        be = datetime.combine(duty_date, time_or_none(schedule["break_end"]))
        if bs < shift_start:
            bs += timedelta(days=1)
        if be <= bs:
            be += timedelta(days=1)
        # Remove only the portion of the unpaid break that intersects the shift.
        revised = []
        for a, b in intervals:
            x, y = max(a, bs), min(b, be)
            if x >= y:
                revised.append((a, b))
            else:
                if a < x:
                    revised.append((a, x))
                if y < b:
                    revised.append((y, b))
        intervals = revised
    return intervals, shift_start, shift_end


def _subtract_intervals(intervals, exclusions):
    result = list(intervals)
    for ex_start, ex_end in exclusions:
        updated = []
        for a, b in result:
            x, y = max(a, ex_start), min(b, ex_end)
            if x >= y:
                updated.append((a, b))
            else:
                if a < x:
                    updated.append((a, x))
                if y < b:
                    updated.append((y, b))
        result = updated
    return result


def _make_claim_row(user, claim_type, a, b, reason, duty_date):
    return {
        "surname": user["surname"],
        "given_name": user["given_name"],
        "claim_type": claim_type,
        "personnel_no": user["personnel_no"],
        "type_code": int(setting("ot_code" if claim_type == "OT" else "nd_code",
                                 str(OT_CODE if claim_type == "OT" else ND_CODE))),
        "start_dt": a,
        "end_dt": b,
        "total_hours": round((b - a).total_seconds() / 3600, 2),
        "reason": reason,
        "section": user["section"],
        "duty_date": duty_date,
    }


def automatic_otnd_rows(start, end):
    """Generate OT/ND from plotted schedules for active RF staff only.

    OT is the portion of actual worked time beyond the daily required hours.
    Declared holidays classify all actual worked time as OT.
    ND is the portion within 20:00–06:00 after removing all OT intervals.
    """
    with db() as con:
        schedules = con.execute("""
            SELECT s.*,u.surname,u.given_name,u.personnel_no,u.section,u.employee_type,u.active
            FROM schedules s JOIN users u ON u.id=s.user_id
            WHERE s.duty_date BETWEEN ? AND ? AND u.active=1 AND u.employee_type='RF'
            ORDER BY u.surname,u.given_name,s.duty_date
        """, (start.isoformat(), end.isoformat())).fetchall()

    generated = []
    for s in schedules:
        if s["is_free"]:
            continue
        work_intervals, shift_start, shift_end = _shift_intervals(s)
        if not work_intervals:
            continue

        duty_date = date.fromisoformat(s["duty_date"])
        required = float(s["required_hours"] or 0)
        is_holiday = bool(s["is_holiday"])
        ot_intervals = []

        if is_holiday:
            ot_intervals = list(work_intervals)
            ot_reason = "OT HOLIDAY"
        else:
            remaining_regular = required
            for a, b in work_intervals:
                duration = (b - a).total_seconds() / 3600
                if remaining_regular >= duration:
                    remaining_regular -= duration
                else:
                    ot_start = a + timedelta(hours=max(0, remaining_regular))
                    if ot_start < b:
                        ot_intervals.append((ot_start, b))
                    remaining_regular = 0
            ot_reason = "OT - EXCESS OF DAILY REQUIRED HOURS"

        for a, b in ot_intervals:
            if b > a:
                generated.append(_make_claim_row(s, "OT", a, b, ot_reason, duty_date))

        # Generate ND windows from 20:00 to 06:00 and remove OT overlaps.
        if shift_start and shift_end:
            day_cursor = shift_start.date()
            last_day = shift_end.date()
            while day_cursor <= last_day:
                nd_start = datetime.combine(day_cursor, time(20, 0))
                nd_end = datetime.combine(day_cursor + timedelta(days=1), time(6, 0))
                for a, b in _subtract_intervals(
                    [(max(x, nd_start), min(y, nd_end)) for x, y in work_intervals
                     if max(x, nd_start) < min(y, nd_end)],
                    ot_intervals
                ):
                    if b > a:
                        generated.append(_make_claim_row(s, "ND", a, b, "ND", duty_date))
                day_cursor += timedelta(days=1)

    return sorted(generated, key=lambda r: (r["surname"], r["given_name"], r["start_dt"], r["claim_type"]))


def otnd_export(start, end):
    rows = automatic_otnd_rows(start, end)
    wb = Workbook()
    ws = wb.active
    ws.title = f"{start.strftime('%b %d')} - {end.strftime('%d')}"
    ws.append(["SURNAME", "EMPLOYEE NAME", "TYPE", "PERSONNEL NUMBER", "TYPE CODE",
               "START TIME", "END TIME", "START DATE", "END DATE", None,
               "TOTAL HOURS", "REASON/REMARKS", "SECTION"])
    for r in rows:
        ws.append([r["surname"], r["given_name"], r["claim_type"], r["personnel_no"],
                   r["type_code"], r["start_dt"].time(), r["end_dt"].time(),
                   r["start_dt"].date(), r["end_dt"].date(), None,
                   r["total_hours"], r["reason"], r["section"]])
    for row in ws.iter_rows(min_row=2, min_col=6, max_col=7):
        for c in row:
            c.number_format = "hh:mm"
    for row in ws.iter_rows(min_row=2, min_col=8, max_col=9):
        for c in row:
            c.number_format = "dd-mm-yyyy"
    style_sheet(ws)
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


try:
    init_db()
except Exception as exc:
    st.error(f"Database initialization failed: {exc}")
    st.stop()


# ---------------------------- First-run administrator ----------------------------
with db() as con:
    user_count = con.execute("SELECT COUNT(*) n FROM users").fetchone()["n"]

if user_count == 0:
    st.title(APP_TITLE)
    st.info("Initial setup: create the first administrator account. Its initial password will be the mandatory temporary password shown below.")
    st.code(INITIAL_TEMP_PASSWORD)
    with st.form("bootstrap_admin"):
        username = st.text_input("Administrator username")
        surname = st.text_input("Surname")
        given = st.text_input("Given name")
        submitted = st.form_submit_button("Create administrator")
    if submitted:
        if not all([username.strip(), surname.strip(), given.strip()]):
            st.error("Complete all fields.")
        else:
            with db() as con:
                con.execute("""INSERT INTO users(username,password_hash,role,surname,given_name,employee_type,section,
                               created_at,must_change_password,totp_enabled)
                               VALUES(?,?,?,?,?,'N/A',?,?,1,0)""",
                            (username.strip(), hash_password(INITIAL_TEMP_PASSWORD), "admin", surname.strip(),
                             given.strip(), setting("section", SECTION_DEFAULT), datetime.now().isoformat()))
            st.success("Administrator created. Sign in using the temporary password. You will be required to change it and enroll Google Authenticator.")
    st.stop()


# ---------------------------- Login and mandatory security enrollment ----------------------------
if "user" not in st.session_state:
    st.session_state.user = None
if "pending_2fa_user" not in st.session_state:
    st.session_state.pending_2fa_user = None
if "enrollment_secret" not in st.session_state:
    st.session_state.enrollment_secret = None

if not st.session_state.user and not st.session_state.pending_2fa_user:
    st.title(APP_TITLE)
    st.caption("Sign in with your individual account credentials.")
    with st.form("login"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        ok = st.form_submit_button("Sign in", use_container_width=True)
    if ok:
        with db() as con:
            u = con.execute("SELECT * FROM users WHERE username=? AND active=1", (username.strip(),)).fetchone()
        if u and verify_password(password, u["password_hash"]):
            user_dict = dict(u)
            if user_dict.get("totp_enabled"):
                st.session_state.pending_2fa_user = user_dict
            else:
                st.session_state.user = user_dict
            st.rerun()
        else:
            st.error("Invalid username or password, or account is inactive.")
    st.stop()

# Existing authenticator-enabled accounts must pass the second factor before a session is granted.
if st.session_state.pending_2fa_user and not st.session_state.user:
    pending = st.session_state.pending_2fa_user
    st.title("Two-factor authentication")
    st.write(f"Enter the six-digit code from Google Authenticator for **{pending['username']}**.")
    with st.form("verify_login_totp"):
        token = st.text_input("Authenticator code or one-time recovery code")
        verify = st.form_submit_button("Verify and sign in", use_container_width=True)
    if verify:
        valid_totp = token.isdigit() and len(token) == 6 and pyotp.TOTP(pending["totp_secret"]).verify(token, valid_window=1)
        valid_recovery = False if valid_totp else consume_recovery_code(pending["id"], token)
        if valid_totp or valid_recovery:
            st.session_state.user = pending
            st.session_state.pending_2fa_user = None
            if valid_recovery:
                st.session_state.recovery_login_notice = True
            st.rerun()
        else:
            st.error("Invalid/expired authenticator code or recovery code. Each recovery code can be used only once.")
    st.stop()

if st.session_state.user:
    me = st.session_state.user

    # Require a password change on first login or after an administrator reset.
    if me.get("must_change_password", 0):
        st.title("Change your temporary password")
        st.warning("You must replace the initial temporary password before continuing.")
        with st.form("mandatory_password_change"):
            new_pw = st.text_input("New password", type="password")
            new_pw2 = st.text_input("Confirm new password", type="password")
            save_pw = st.form_submit_button("Save new password", use_container_width=True)
        if save_pw:
            if len(new_pw) < 12:
                st.error("Use at least 12 characters for your new password.")
            elif new_pw == INITIAL_TEMP_PASSWORD:
                st.error("Choose a password different from the temporary password.")
            elif new_pw != new_pw2:
                st.error("Passwords do not match.")
            else:
                with db() as con:
                    con.execute("UPDATE users SET password_hash=?,must_change_password=0 WHERE id=?",
                                (hash_password(new_pw), me["id"]))
                me["password_hash"] = hash_password(new_pw)
                me["must_change_password"] = 0
                st.session_state.user = me
                st.success("Password changed. Continue to Google Authenticator setup.")
                st.rerun()
        st.stop()

    # Every account must enroll a unique authenticator before entering the application.
    if not me.get("totp_enabled", 0):
        st.title("Set up Google Authenticator")
        st.info("Use Google Authenticator on your phone to scan the QR code. Then enter the six-digit code generated by the app.")
        if not st.session_state.enrollment_secret:
            st.session_state.enrollment_secret = pyotp.random_base32()
        secret = st.session_state.enrollment_secret
        st.image(authenticator_qr_data_uri(secret, me["username"]), width=230)
        st.write("If you cannot scan the QR code, enter this setup key manually in Google Authenticator:")
        st.code(secret)
        with st.form("enable_totp"):
            setup_code = st.text_input("Six-digit verification code", max_chars=6)
            enable = st.form_submit_button("Enable two-factor authentication", use_container_width=True)
        if enable:
            if setup_code.isdigit() and pyotp.TOTP(secret).verify(setup_code, valid_window=1):
                with db() as con:
                    con.execute("UPDATE users SET totp_secret=?,totp_enabled=1 WHERE id=?",
                                (secret, me["id"]))
                me["totp_secret"] = secret
                me["totp_enabled"] = 1
                st.session_state.user = me
                st.session_state.enrollment_secret = None
                st.session_state.new_recovery_codes = create_recovery_codes(me["id"])
                st.session_state.show_recovery_codes = True
                st.success("Google Authenticator is now enabled for this account.")
                st.rerun()
            else:
                st.error("The code did not verify. Check your phone's clock and try the current code.")
        st.stop()

me = st.session_state.user

if st.session_state.get("show_recovery_codes"):
    st.title("Save your account recovery codes")
    st.warning("These codes are displayed only once. Store them somewhere secure and separate from your phone. Each code can be used only one time.")
    for code in st.session_state.get("new_recovery_codes", []):
        st.code(code)
    if st.button("I have securely saved my recovery codes"):
        st.session_state.show_recovery_codes = False
        st.session_state.new_recovery_codes = []
        st.rerun()
    st.stop()

if st.session_state.pop("recovery_login_notice", False):
    st.warning("You signed in using a one-time recovery code. Go to the Admin account management panel and reset your authenticator registration now. Then enroll Google Authenticator again and save the new recovery codes.")

with st.sidebar:
    st.title("IT Scheduler")
    st.write(f"**{full_name(me)}**")
    st.caption(f"{me['role'].title()} · {me['employee_type']}")
    if st.button("Sign out", use_container_width=True):
        st.session_state.user = None
        st.session_state.pending_2fa_user = None
        st.session_state.enrollment_secret = None
        st.rerun()

st.title(APP_TITLE)
st.caption(f"Signed in as {me['role'].title()} | Section: {me['section'] or setting('section', SECTION_DEFAULT)}")

is_admin = me["role"] == "admin"
is_manager = me["role"] == "manager"
is_supervisor = is_admin or is_manager


# ---------------------------- Admin settings and user management ----------------------------
if is_admin:
    with st.expander("Administrator: workforce settings", expanded=False):
        c1, c2, c3 = st.columns(3)
        modality = c1.selectbox("Default workforce modality", ["Regular", "Shifting", "Compressed", "Flexible", "Other"],
                                index=["Regular", "Shifting", "Compressed", "Flexible", "Other"].index(setting("modality", "Regular")))
        required = c2.number_input("Default required duty hours/day", min_value=1.0, max_value=24.0,
                                   value=float(setting("required_hours", "8")), step=0.5)
        section = c3.text_input("Section / unit", value=setting("section", SECTION_DEFAULT))
        otcode = st.number_input("OT type code", min_value=1, value=int(setting("ot_code", str(OT_CODE))))
        ndcode = st.number_input("ND type code", min_value=1, value=int(setting("nd_code", str(ND_CODE))))
        st.caption("Daily required hours are the regular-hours threshold used to automatically calculate OT from each plotted schedule.")
        if st.button("Save workforce settings"):
            for k, v in [("modality",modality),("required_hours",required),("section",section),
                         ("ot_code",otcode),("nd_code",ndcode)]:
                set_setting(k, v)
            st.success("Workforce settings saved.")

    with st.expander("Administrator: create and manage user accounts", expanded=False):
        with st.form("create_user"):
            a,b,c = st.columns(3)
            new_username = a.text_input("Username")
            b.info("Initial password is assigned automatically: TempP@ss1234")
            role = c.selectbox("System role", ["staff", "manager", "admin"])
            d,e,f = st.columns(3)
            new_surname = d.text_input("Surname")
            new_given = e.text_input("Given name")
            personnel = f.text_input("Personnel number")
            g,h,i = st.columns(3)
            emp_type = g.selectbox("Employee classification", ["RF", "Confi", "N/A"])
            new_section = h.text_input("Section", value=setting("section", SECTION_DEFAULT))
            active = i.checkbox("Account active", value=True)
            create = st.form_submit_button("Create user")
        if create:
            if not all([new_username.strip(), new_surname.strip(), new_given.strip()]):
                st.error("Username, surname and given name are required.")
            else:
                # Managers are always confidential; system administrator is not an employee claimant.
                assigned_type = "Confi" if role == "manager" else ("N/A" if role == "admin" else emp_type)
                try:
                    with db() as con:
                        con.execute("""INSERT INTO users(username,password_hash,role,surname,given_name,personnel_no,
                                       employee_type,section,active,created_at) VALUES(?,?,?,?,?,?,?,?,?,?)""",
                                    (new_username.strip(),hash_password(INITIAL_TEMP_PASSWORD),role,new_surname.strip(),
                                     new_given.strip(),personnel.strip(),assigned_type,new_section.strip(),int(active),
                                     datetime.now().isoformat()))
                    st.success(f"Created {role} account. Classification: {assigned_type}. Initial password: {INITIAL_TEMP_PASSWORD}. User must change it and enroll Google Authenticator at first login.")
                except psycopg.IntegrityError:
                    st.error("That username already exists.")
        users = employees(active_only=False)
        if users:
            st.markdown("**Existing accounts**")
            table = pd.DataFrame([{
                "Username": u["username"], "Employee": full_name(u), "Role": u["role"].title(),
                "Classification": u["employee_type"], "Personnel No.": u["personnel_no"],
                "Section": u["section"], "Active": "Yes" if u["active"] else "No"
            } for u in users])
            st.dataframe(table, use_container_width=True, hide_index=True)
            choices = {f"{u['username']} — {full_name(u)}": u for u in users}
            selected_label = st.selectbox("Select account to update", list(choices))
            selected = choices[selected_label]
            x,y,z = st.columns(3)
            updated_role = x.selectbox("Role", ["staff","manager","admin"],
                                       index=["staff","manager","admin"].index(selected["role"]), key="editrole")
            updated_type = y.selectbox("Classification", ["RF","Confi","N/A"],
                                       index=["RF","Confi","N/A"].index("Confi" if selected["role"]=="manager" else selected["employee_type"]),
                                       key="edittype")
            updated_active = z.selectbox("Account status", ["Active","Inactive"],
                                         index=0 if selected["active"] else 1, key="editactive")
            if st.button("Update selected account"):
                final_type = "Confi" if updated_role == "manager" else ("N/A" if updated_role == "admin" else updated_type)
                with db() as con:
                    con.execute("UPDATE users SET role=?,employee_type=?,active=? WHERE id=?",
                                (updated_role,final_type,1 if updated_active=="Active" else 0,selected["id"]))
                st.success("Account updated.")
                st.rerun()

            st.divider()
            st.markdown("**Authenticator recovery / reset**")
            st.caption("Use this only after verifying the account holder's identity. Resetting removes the current authenticator and recovery codes; the user must enroll Google Authenticator again at next login.")
            reset_target_label = st.selectbox("Account requiring authenticator reset", list(choices), key="totp_reset_target")
            reset_target = choices[reset_target_label]
            confirm_reset = st.checkbox("I have verified the identity of this account holder.", key="confirm_totp_reset")
            if st.button("Reset selected account's Google Authenticator", disabled=not confirm_reset):
                with db() as con:
                    con.execute("UPDATE users SET totp_secret=NULL,totp_enabled=0 WHERE id=?", (reset_target["id"],))
                    con.execute("DELETE FROM user_recovery_codes WHERE user_id=?", (reset_target["id"],))
                if reset_target["id"] == me["id"]:
                    me["totp_secret"] = None
                    me["totp_enabled"] = 0
                    st.session_state.user = me
                st.success("Authenticator registration reset. The user must enroll again at next login.")
                st.rerun()


# ---------------------------- Cutoff selection ----------------------------
now = date.today()
col1,col2,col3 = st.columns(3)
year = col1.number_input("Year", min_value=2020, max_value=2100, value=now.year, step=1)
month = col2.selectbox("Month", list(range(1,13)), index=now.month-1,
                       format_func=lambda m: date(int(year),m,1).strftime("%B"))
half = col3.selectbox("Cutoff", ["1–15","16–end"])
cut_start, cut_end = cutoff_dates(int(year), int(month), half)
st.caption(f"Selected cutoff: {cut_start.strftime('%d %B %Y')} to {cut_end.strftime('%d %B %Y')}")

# ---------------------------- Schedule management ----------------------------
tabs = ["Work Schedule", "OT / ND Claims", "Cutoff Exports", "My Account"]
if is_admin:
    tabs.append("Audit / Overview")
tab_objects = st.tabs(tabs)

with tab_objects[0]:
    st.subheader("Work schedule")
    active_staff = employees(active_only=True)
    if is_supervisor:
        eligible = [u for u in active_staff if u["role"] != "admin"]
        if eligible:
            with st.form("schedule_entry"):
                who_map = {f"{u['surname']}, {u['given_name']} ({u['employee_type']})":u for u in eligible}
                who_label = st.selectbox("Employee", list(who_map))
                who = who_map[who_label]
                sched_date = st.date_input("Duty date", value=cut_start, min_value=date(2020,1,1))
                free = st.checkbox("Rest day / FREE")
                c1,c2,c3 = st.columns(3)
                stime = c1.time_input("Duty start", value=time(8,0), disabled=free)
                etime = c2.time_input("Duty end", value=time(16,0), disabled=free)
                dws = c3.text_input("DWS marker (optional)", value="")
                b1,b2,b3 = st.columns(3)
                break_type = b1.selectbox("Break type", ["None","1 HR UNPAID","30 MIN PAID"], disabled=free)
                bstart = b2.time_input("Break start", value=time(12,0), disabled=free or break_type=="None")
                bend = b3.time_input("Break end", value=time(13,0), disabled=free or break_type=="None")
                c4,c5,c6 = st.columns(3)
                day_modality = c4.selectbox("Modality", ["Regular","Shifting","Compressed","Flexible","Other"],
                                            index=["Regular","Shifting","Compressed","Flexible","Other"].index(setting("modality","Regular")))
                req_hours = c5.number_input("Required hours for this day (Admin-controlled)", min_value=0.0, max_value=24.0,
                                             value=float(setting("required_hours","8")), step=0.5, disabled=not is_admin)
                remarks = c6.text_input("Remarks")
                is_holiday = st.checkbox("Declared holiday (all actual hours worked become OT)")
                save_sched = st.form_submit_button("Save / update schedule")
            if save_sched:
                if not free and stime == etime:
                    st.warning("Start and end times are the same. The application will treat this as a 24-hour duty.")
                with db() as con:
                    con.execute("""INSERT INTO schedules(user_id,duty_date,is_free,start_time,end_time,break_type,
                                   break_start,break_end,dws,remarks,modality,required_hours,is_holiday)
                                   VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)
                                   ON CONFLICT(user_id,duty_date) DO UPDATE SET is_free=excluded.is_free,
                                   start_time=excluded.start_time,end_time=excluded.end_time,break_type=excluded.break_type,
                                   break_start=excluded.break_start,break_end=excluded.break_end,dws=excluded.dws,
                                   remarks=excluded.remarks,modality=excluded.modality,required_hours=excluded.required_hours,
                                   is_holiday=excluded.is_holiday""",
                                (who["id"],sched_date.isoformat(),int(free),None if free else stime.isoformat(),
                                 None if free else etime.isoformat(), "None" if free else break_type,
                                 None if free or break_type=="None" else bstart.isoformat(),
                                 None if free or break_type=="None" else bend.isoformat(), dws.strip(),
                                 remarks.strip(),day_modality,float(req_hours),int(is_holiday)))
                st.success("Schedule saved.")
                st.rerun()
        else:
            st.info("No active employees are available.")
    else:
        st.info("You can view your own published schedule. Contact a manager or administrator for schedule changes.")

    with db() as con:
        if is_supervisor:
            sched_rows = con.execute("""SELECT s.*,u.surname,u.given_name,u.employee_type FROM schedules s
                JOIN users u ON u.id=s.user_id WHERE s.duty_date BETWEEN ? AND ? AND u.active=1
                ORDER BY u.surname,u.given_name,s.duty_date""",(cut_start.isoformat(),cut_end.isoformat())).fetchall()
        else:
            sched_rows = con.execute("""SELECT s.*,u.surname,u.given_name,u.employee_type FROM schedules s
                JOIN users u ON u.id=s.user_id WHERE s.user_id=? AND s.duty_date BETWEEN ? AND ?
                ORDER BY s.duty_date""",(me["id"],cut_start.isoformat(),cut_end.isoformat())).fetchall()
    if sched_rows:
        df = pd.DataFrame([{
            "Employee": f"{r['surname']}, {r['given_name']}",
            "Date": date.fromisoformat(r["duty_date"]).strftime("%d-%b-%Y"),
            "Classification": r["employee_type"],
            "DWS": r["dws"] or ("FREE" if r["is_free"] else ""),
            "Start": r["start_time"] or "", "End": r["end_time"] or "",
            "Break": r["break_type"], "Break start": r["break_start"] or "",
            "Break end": r["break_end"] or "", "Modality": r["modality"],
            "Required hours": r["required_hours"], "Holiday": "Yes" if r["is_holiday"] else "No",
            "Remarks": r["remarks"] or ""
        } for r in sched_rows])
        st.dataframe(df, use_container_width=True, hide_index=True)
        if is_supervisor:
            del_map = {f"{r['id']} — {r['surname']}, {r['given_name']} — {r['duty_date']}":r["id"] for r in sched_rows}
            target = st.selectbox("Select schedule entry to delete", list(del_map), key="delschedule")
            if st.button("Delete selected schedule entry"):
                with db() as con: con.execute("DELETE FROM schedules WHERE id=?", (del_map[target],))
                st.success("Schedule entry deleted."); st.rerun()
    else:
        st.info("No schedule entries found for this cutoff.")

with tab_objects[1]:
    st.subheader("Automatically generated OT / ND")
    st.caption("Claims are calculated directly from the plotted schedule. No manual claim entry or approval step is required in this workflow.")
    st.info("Only active Rank & File (RF) employees are included. Confidential (Confi) employees are excluded.")
    auto_rows = automatic_otnd_rows(cut_start, cut_end)
    if auto_rows:
        auto_df = pd.DataFrame([{
            "Employee": f"{r['surname']}, {r['given_name']}",
            "Type": r["claim_type"],
            "Start": r["start_dt"].strftime("%d-%m-%Y %H:%M"),
            "End": r["end_dt"].strftime("%d-%m-%Y %H:%M"),
            "Hours": r["total_hours"],
            "Type Code": r["type_code"],
            "Reason": r["reason"],
            "Duty date": r["duty_date"].strftime("%d-%m-%Y")
        } for r in auto_rows])
        st.dataframe(auto_df, use_container_width=True, hide_index=True)
        ot_total = round(sum(r["total_hours"] for r in auto_rows if r["claim_type"] == "OT"), 2)
        nd_total = round(sum(r["total_hours"] for r in auto_rows if r["claim_type"] == "ND"), 2)
        a,b,c = st.columns(3)
        a.metric("Generated OT hours", ot_total)
        b.metric("Generated ND hours", nd_total)
        c.metric("Generated entries", len(auto_rows))
    else:
        st.info("No OT/ND hours were generated for RF employees in this cutoff. Check that schedules and employee classifications are complete.")
    st.caption("OT takes priority over ND. Any ND time that overlaps an OT interval is excluded. Declared holiday schedules classify all actual worked time as OT.")

with tab_objects[2]:
    st.subheader("Cutoff export files")
    st.write("Generate the two Excel workbooks for the selected 1–15 or 16–end cutoff.")
    with db() as con:
        scount = con.execute("SELECT COUNT(*) n FROM schedules s JOIN users u ON u.id=s.user_id WHERE s.duty_date BETWEEN ? AND ? AND u.active=1",
                             (cut_start.isoformat(),cut_end.isoformat())).fetchone()["n"]
        ccount = len(automatic_otnd_rows(cut_start, cut_end))
    a,b = st.columns(2)
    a.metric("Schedule entries in cutoff",scount)
    b.metric("Automatically generated RF OT/ND entries",ccount)
    st.download_button("Download Work Schedule (.xlsx)",schedule_export(cut_start,cut_end),
                       file_name=f"IT_WORK_SCHEDULE_{cut_start:%Y%m%d}_{cut_end:%Y%m%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       use_container_width=True)
    st.download_button("Download OTND (.xlsx)",otnd_export(cut_start,cut_end),
                       file_name=f"OTND_{cut_start:%Y%m%d}_{cut_end:%Y%m%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       use_container_width=True)
    st.caption("The OTND export is generated from the plotted schedule for active RF employees only. OT takes priority over overlapping ND.")

with tab_objects[3]:
    st.subheader("My account")
    st.write(f"**Name:** {full_name(me)}")
    st.write(f"**System role:** {me['role'].title()}")
    st.write(f"**Employee classification:** {me['employee_type']}")
    st.write(f"**Personnel number:** {me['personnel_no'] or 'Not recorded'}")
    with st.form("change_password"):
        old_pw = st.text_input("Current password",type="password")
        new_pw = st.text_input("New password",type="password")
        new_pw2 = st.text_input("Confirm new password",type="password")
        change = st.form_submit_button("Change password")
    if change:
        with db() as con:
            current = con.execute("SELECT password_hash FROM users WHERE id=?",(me["id"],)).fetchone()
            if not verify_password(old_pw,current["password_hash"]):
                st.error("Current password is incorrect.")
            elif len(new_pw)<12:
                st.error("New password must contain at least 12 characters.")
            elif new_pw == INITIAL_TEMP_PASSWORD:
                st.error("The initial temporary password cannot be reused.")
            elif new_pw != new_pw2:
                st.error("New passwords do not match.")
            else:
                con.execute("UPDATE users SET password_hash=? WHERE id=?",(hash_password(new_pw),me["id"]))
                st.success("Password changed.")

if is_admin:
    with tab_objects[4]:
        st.subheader("Overview")
        with db() as con:
            user_rows = con.execute("SELECT role,employee_type,active,COUNT(*) n FROM users GROUP BY role,employee_type,active").fetchall()
            schedule_total = con.execute("SELECT COUNT(*) n FROM schedules").fetchone()["n"]
            active_total = con.execute("SELECT COUNT(*) n FROM users WHERE active=1").fetchone()["n"]
            rf_total = con.execute("SELECT COUNT(*) n FROM users WHERE active=1 AND employee_type='RF'").fetchone()["n"]
        m1,m2,m3 = st.columns(3)
        m1.metric("Schedule entries (all dates)",schedule_total)
        m2.metric("Active accounts",active_total)
        m3.metric("Active Rank & File employees",rf_total)
        st.markdown("**Account distribution**")
        st.dataframe(pd.DataFrame([dict(r) for r in user_rows]),use_container_width=True,hide_index=True)
        st.caption("For production deployment, use HTTPS, Neon backups, secure credential handling, and institution-approved access controls.")