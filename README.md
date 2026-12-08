# IT Personnel Scheduling and OT/ND Management

A Python + Streamlit application starter built around the two uploaded Excel reference workbooks.

## Included features

- Role-based accounts: **Admin**, **Manager**, and **Staff**
- Admin creates accounts and assigns roles
- Managers are automatically classified as **Confi**
- Staff can be classified as **Confi** or **RF**
- Admin sets the default workforce modality and required duty hours/day
- Daily employee scheduling, including FREE/rest day, shift start/end, break type/times, DWS marker and remarks
- Staff can view their own schedule; managers/admin can manage schedules
- RF employees can submit OT and ND claims
- Managers/admin can review and approve/reject claims
- Two cutoff periods per month: days **1–15** and **16–end**
- Separate Excel exports for Work Schedule and OTND
- OTND export includes approved claims from active RF employees only
- All accounts are assigned the initial temporary password `TempP@ss1234` and must change it at first login
- Mandatory Google Authenticator TOTP enrollment and six-digit verification at every login
- Users can change their own password

## Run locally

Requires Python 3.10 or later.

```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# macOS/Linux:
source .venv/bin/activate

pip install -r requirements.txt
streamlit run app.py
```

On first launch, create the first administrator account. There is no hard-coded default password.

The SQLite database (`it_scheduler.db`) is created in the application folder on first launch. Keep this file backed up; it contains user accounts, schedules and claims.

## Important implementation notes / assumptions

1. **Role permissions:** Admin has full access and user administration. Managers can create/update schedules, record claims on behalf of RF staff, and approve/reject claims. Staff can view their own schedule and submit their own claims if classified RF.
2. **Classification:** A Manager is always set to Confi. An Admin account is set to N/A because it is an application administrator, not a claim-eligible employee. Staff classification is selected by the Admin.
3. **OT/ND approval:** Staff-submitted claims start as Pending. Managers can approve/reject them. Admin-entered claims are automatically Approved. Only Approved claims for active RF employees are included in the OTND export.
4. **Account security:** Every newly created account starts with `TempP@ss1234`; the user is forced to change it at first login. Every account must enroll Google Authenticator using the displayed QR code and verify a six-digit TOTP code. TOTP is required at subsequent logins.
5. **Codes:** Default codes follow the supplied OTND workbook: OT = 801 and ND = 803. Admin can change these in Workforce Settings.
6. **Automatic OT/ND:** Only active RF employees are included. On a regular day, OT is the portion of actual worked time after the schedule's required daily hours have been completed. On a declared holiday, all actual worked intervals are OT. ND is actual worked time within 20:00–06:00 after excluding OT overlaps. Unpaid breaks are excluded from worked intervals; paid breaks remain included. OT takes priority over ND.
7. **Schedule break fields:** The work schedule export follows the supplied columns: 1-hour unpaid break for an 11-hour shift and 30-minute paid break for a 10-hour shift. The 1-hour unpaid break is excluded from actual worked hours; the 30-minute paid break remains counted. Each schedule entry includes a declared-holiday checkbox.
8. **Modality and duty hours:** Admin sets the default modality and daily required hours; each schedule entry can override the modality and required hours for that day.
9. **Cutoff filtering:** Generated entries are assigned to a cutoff based on the schedule duty date. An overnight shift scheduled on the final day of a cutoff remains in that cutoff even when some generated time ends on the following date.
9. **Deployment:** This is a functional starter/prototype. Before official hospital use, validate all payroll rules and output formats with HR, Accounting/Payroll, and IT; add institutional security review, HTTPS, persistent database hosting, scheduled backups, audit trails, and recovery procedures.

## Excel output structure

- **Work Schedule:** Employee; date From/To; DWS; duty start/end; 1-hour unpaid break start/end; 30-minute paid break start/end; remarks.
- **OTND:** Surname; employee name; OT/ND type; personnel number; type code; start/end time; start/end date; total hours; reason/remarks; section.

## Suggested next development phase

- Import existing employee master list and existing schedule workbooks
- Match exact hospital-approved Excel formatting, signatures, print setup and naming conventions
- Add an immutable audit log for account, schedule, claim and approval changes
- Add manager-to-team assignment and prevent managers from accessing other teams
- Add validation for overlapping shifts, insufficient rest intervals, duplicate claims and approved schedule changes
- Add configurable ND window, holiday calendar, OT authorization reference and payroll-specific computation rules
- Add CSV/Excel import and automated monthly/cutoff archive


## Account security deployment notes

- All accounts are provisioned with the same initial temporary password `TempP@ss1234`; users are forced to set a unique password of at least 12 characters on first login.
- Google Authenticator-compatible TOTP is mandatory. Each account gets a unique secret and must verify enrollment before using the system.
- Because a shared initial password is a known credential, distribute it only through an approved secure channel and require users to change it immediately.
- Protect the SQLite database and backups because they contain password hashes and TOTP secrets. Use HTTPS in any hosted deployment.
- This starter does not yet include recovery codes or a self-service lost-authenticator recovery process. Establish an administrator identity-verification procedure before production use.


## Admin account recovery

- During Google Authenticator enrollment, the application generates 10 one-time recovery codes.
- Codes are displayed once and must be saved securely. Only salted password hashes are stored in the database.
- At login, a user can enter either the current six-digit authenticator code or one unused recovery code.
- A recovery code is invalidated after one successful use.
- After an admin signs in using a recovery code, the admin should reset their own authenticator in the Admin account management panel, then enroll Google Authenticator again and save the newly generated recovery codes.
- Admins can also reset another account's authenticator after verifying the employee's identity. The affected user must enroll again at next login.
- If an administrator loses both the phone and every recovery code, an authorized technical operator must perform a controlled database recovery. Keep a secure, tested backup and document that procedure.

## Deploy as a separate Render service

This app can run under the same Render account/workspace as the CSSU monitoring application, but it should be a **separate Render Web Service**, not merged into the CSSU service.

Recommended settings:
- Runtime: Python
- Build command: `pip install -r requirements.txt`
- Start command: `streamlit run app.py --server.address 0.0.0.0 --server.port $PORT`
- Environment variable: `IT_SCHEDULER_DB=/var/data/it_scheduler.db`
- Attach a persistent disk mounted at `/var/data` (paid Render web service required for persistent disks).

The database path environment variable makes the SQLite database live on the attached disk rather than the service's ephemeral filesystem. A disk-backed service is limited to one instance and deploys can cause brief downtime. For a larger multi-user production deployment, migrate the app from SQLite to Render Postgres before enabling multiple instances.

Never point this app at the CSSU monitoring application's database or disk. Keep the two applications' repositories, services, databases, credentials, and environment variables separate.
