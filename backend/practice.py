"""practice.py: firm settings, email, automatic reminders, AGM-based due dates, late-fee estimates,
proof of filing, client status reports, fees and invoices, and website enquiries."""
import os, io, json, uuid, html, ssl, socket, smtplib, threading, time, base64, ipaddress, re, logging
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, ROUND_HALF_UP
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from email.utils import formataddr, make_msgid, formatdate
from pathlib import Path
from flask import request, jsonify, g, send_file
from werkzeug.utils import secure_filename
from database import get_db, row, rows
from auth import login_required, require_role, client_ip, _rate_limit

log = logging.getLogger("practice")
DATA = Path(__file__).parent / "data"
IST = timezone(timedelta(hours=5, minutes=30))
HOME_TENANT = "default-tenant-001"
SITE = os.environ.get("FRONTEND_URL", "https://taxlycms.com").rstrip("/")
PLACEHOLDER_DOMAINS = ("@compli.in",)          # sample accounts: the domain belongs to someone else
EMAIL_RE = re.compile(r"^[^@\s<>,;]+@[^@\s<>,;]+\.[^@\s<>,;]+$")


def today():
    return datetime.now(IST).date()


def pd(v):
    if not v: return None
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    try: return date.fromisoformat(str(v)[:10])
    except ValueError: return None


def dmy(v):
    d = pd(v)
    return d.strftime("%d %b %Y") if d else "-"


def money(v):
    """Indian digit grouping, without a currency sign."""
    n = Decimal(str(v or 0)).quantize(Decimal("0.01"), ROUND_HALF_UP)
    sign, n = ("-" if n < 0 else ""), abs(n)
    whole, frac = str(n).split(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        head = re.sub(r"(?<=\d)(?=(\d\d)+$)", ",", head)
        whole = head + "," + tail
    return sign + whole + ("" if frac == "00" else "." + frac)


# ─── Tables ───────────────────────────────────────────────────────────────────
def ensure_tables():
    conn = get_db(); c = conn.cursor()
    c.execute("SELECT pg_advisory_xact_lock(771201)")
    for q in (
        "CREATE TABLE IF NOT EXISTS firm_settings (tenant_id TEXT PRIMARY KEY, data TEXT DEFAULT '{}', updated_at TIMESTAMPTZ DEFAULT NOW())",
        """CREATE TABLE IF NOT EXISTS mail_settings (tenant_id TEXT PRIMARY KEY, host TEXT, port INTEGER, username TEXT, password_enc TEXT,
           from_email TEXT, from_name TEXT, last_ok TIMESTAMPTZ, last_error TEXT, updated_at TIMESTAMPTZ DEFAULT NOW())""",
        "CREATE TABLE IF NOT EXISTS job_runs (job TEXT, tenant_id TEXT, run_date DATE, at TIMESTAMPTZ DEFAULT NOW(), result TEXT, PRIMARY KEY (job, tenant_id, run_date))",
        """CREATE TABLE IF NOT EXISTS reminder_log (id TEXT PRIMARY KEY, tenant_id TEXT, company_id TEXT, kind TEXT, entity_id TEXT, due_date TEXT,
           stage TEXT, sent_to TEXT, sent_at TIMESTAMPTZ DEFAULT NOW(), UNIQUE (tenant_id, kind, entity_id, due_date, stage))""",
        """CREATE TABLE IF NOT EXISTS enquiries (id TEXT PRIMARY KEY, name TEXT, email TEXT, phone TEXT, company TEXT, subject TEXT, message TEXT,
           status TEXT DEFAULT 'new', notes TEXT, emailed INTEGER DEFAULT 0, created_at TIMESTAMPTZ DEFAULT NOW())""",
        """CREATE TABLE IF NOT EXISTS fee_items (id TEXT PRIMARY KEY, tenant_id TEXT NOT NULL, company_id TEXT NOT NULL, calendar_id TEXT, description TEXT,
           fee NUMERIC(14,2) DEFAULT 0, govt_fee NUMERIC(14,2) DEFAULT 0, work_date DATE, status TEXT DEFAULT 'unbilled', invoice_id TEXT,
           created_by TEXT, created_at TIMESTAMPTZ DEFAULT NOW())""",
        """CREATE TABLE IF NOT EXISTS invoices (id TEXT PRIMARY KEY, tenant_id TEXT NOT NULL, company_id TEXT NOT NULL, number TEXT, invoice_date DATE, due_date DATE,
           tax_type TEXT, tax_rate NUMERIC(5,2) DEFAULT 0, fee_total NUMERIC(14,2), govt_total NUMERIC(14,2), tax_total NUMERIC(14,2), total NUMERIC(14,2),
           received NUMERIC(14,2) DEFAULT 0, tds NUMERIC(14,2) DEFAULT 0, status TEXT DEFAULT 'unpaid', lines TEXT, firm TEXT, client TEXT, notes TEXT,
           emailed_at TIMESTAMPTZ, created_by TEXT, created_at TIMESTAMPTZ DEFAULT NOW(), UNIQUE (tenant_id, number))""",
        """CREATE TABLE IF NOT EXISTS invoice_payments (id TEXT PRIMARY KEY, tenant_id TEXT, invoice_id TEXT, paid_on DATE, amount NUMERIC(14,2), tds NUMERIC(14,2) DEFAULT 0,
           mode TEXT, reference TEXT, created_by TEXT, created_at TIMESTAMPTZ DEFAULT NOW())""",
        "ALTER TABLE compliance_calendar ADD COLUMN IF NOT EXISTS statutory_due DATE",
        "ALTER TABLE compliance_calendar ADD COLUMN IF NOT EXISTS due_basis TEXT",
        "ALTER TABLE compliance_calendar ADD COLUMN IF NOT EXISTS due_locked INTEGER DEFAULT 0",
        "ALTER TABLE compliance_calendar ADD COLUMN IF NOT EXISTS challan_no TEXT",
        "ALTER TABLE compliance_calendar ADD COLUMN IF NOT EXISTS amount_paid NUMERIC(14,2)",
        "CREATE INDEX IF NOT EXISTS idx_fee_items_t ON fee_items (tenant_id, status)",
        "CREATE INDEX IF NOT EXISTS idx_invoices_t ON invoices (tenant_id, status)",
    ):
        c.execute(q)
    conn.commit(); conn.close()


# ─── Settings ─────────────────────────────────────────────────────────────────
DEFAULTS = {
    "firm": {"name": "", "address": "", "phone": "", "email": "", "gstin": "", "pan": "", "bank": "", "sac": "", "prefix": "INV",
             "gst_rate": 18, "pay_days": 15, "logo": ""},
    "fee_rates": {},
    "staff_mail": {"on": False, "hour": 8, "saturday": True},
    "client_mail": {"on": False, "kyc": True, "dsc": True, "sign": True, "days": [30, 15, 7, 1]},
}


def settings(c, tid):
    c.execute("SELECT data FROM firm_settings WHERE tenant_id=%s", (tid,))
    r = row(c.fetchone())
    try: saved = json.loads(r["data"]) if r else {}
    except Exception: saved = {}
    out = {k: ({**v, **(saved.get(k) or {})} if isinstance(v, dict) else saved.get(k, v)) for k, v in DEFAULTS.items()}
    if not out["firm"]["name"]:
        c.execute("SELECT name, address, phone, email FROM tenants WHERE id=%s", (tid,))
        t = row(c.fetchone()) or {}
        for k in ("name", "address", "phone", "email"):
            out["firm"][k] = out["firm"][k] or t.get(k) or ""
    return out


def save_settings(c, tid, data):
    c.execute("""INSERT INTO firm_settings (tenant_id, data) VALUES (%s,%s)
                 ON CONFLICT (tenant_id) DO UPDATE SET data=EXCLUDED.data, updated_at=NOW()""", (tid, json.dumps(data)))


# ─── Email ────────────────────────────────────────────────────────────────────
def _cipher():
    """The key is kept in a file on the server, apart from the database and its backups."""
    from cryptography.fernet import Fernet
    f = DATA / "mail.key"
    if not f.exists():
        DATA.mkdir(parents=True, exist_ok=True)
        try:
            fd = os.open(str(f), os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
            os.write(fd, Fernet.generate_key()); os.close(fd)
        except FileExistsError:
            pass
    return Fernet(f.read_bytes().strip())


def mail_config(c, tid, fallback=False):
    """Mail settings of a firm. fallback: account messages may use the platform owner's mailbox."""
    for t in ([tid] if tid else []) + ([HOME_TENANT] if fallback and tid != HOME_TENANT else []):
        c.execute("SELECT * FROM mail_settings WHERE tenant_id=%s", (t,))
        r = row(c.fetchone())
        if r and r.get("password_enc"):
            return r
    u, p = os.environ.get("MAIL_USERNAME"), os.environ.get("MAIL_PASSWORD")
    if u and p and (fallback or tid == HOME_TENANT):
        return {"host": os.environ.get("MAIL_SERVER", "smtp.gmail.com"), "port": int(os.environ.get("MAIL_PORT", "587")), "username": u,
                "plain": p, "from_email": os.environ.get("MAIL_FROM", u), "from_name": "TaxlyCMS", "tenant_id": None}
    return None


def _check_host(host, port):
    """Only public mail servers: the setting must not reach services inside the server's own network."""
    if int(port) not in (465, 587):
        raise ValueError("Use port 465 or 587")
    try:
        infos = socket.getaddrinfo(host, int(port), type=socket.SOCK_STREAM)
    except OSError:
        raise ValueError("Mail server not found. Check the server name")
    addrs = {i[4][0] for i in infos}
    if not os.environ.get("MAIL_ALLOW_LOCAL") and any(not ipaddress.ip_address(a).is_global for a in addrs):
        raise ValueError("This mail server address is not allowed")


def deliver(cfg, to, subject, body_html, body_text, attachments=(), reply_to=None, sender_name=None):
    """Sends one message. Raises ValueError with a message that can be shown to the user."""
    to = (to or "").strip()
    if not EMAIL_RE.match(to): raise ValueError("The email address is missing or not valid")
    if to.lower().endswith(PLACEHOLDER_DOMAINS): raise ValueError("This is a sample email address. Replace it with a real one")
    pw = cfg.get("plain")
    if not pw:
        try: pw = _cipher().decrypt(cfg["password_enc"].encode()).decode()
        except Exception: raise ValueError("The saved mailbox password cannot be read. Enter it again in Settings")
    clean = lambda s: re.sub(r"[\r\n]+", " ", str(s or ""))
    msg = MIMEMultipart("mixed"); alt = MIMEMultipart("alternative")
    msg["Subject"] = clean(subject); msg["To"] = to
    msg["From"] = formataddr((clean(sender_name or cfg.get("from_name") or "TaxlyCMS"), cfg["from_email"]))
    msg["Date"] = formatdate(); msg["Message-ID"] = make_msgid(domain=cfg["from_email"].split("@")[-1])
    if reply_to and EMAIL_RE.match(reply_to): msg["Reply-To"] = reply_to
    alt.attach(MIMEText(body_text, "plain", "utf-8")); alt.attach(MIMEText(body_html, "html", "utf-8")); msg.attach(alt)
    for name, data in attachments:
        a = MIMEApplication(data, _subtype="pdf"); a.add_header("Content-Disposition", "attachment", filename=name); msg.attach(a)
    _check_host(cfg["host"], cfg["port"])
    local = bool(os.environ.get("MAIL_ALLOW_LOCAL"))
    try:
        if int(cfg["port"]) == 465 and not local:
            s = smtplib.SMTP_SSL(cfg["host"], 465, timeout=20, context=ssl.create_default_context())
        else:
            s = smtplib.SMTP(cfg["host"], int(os.environ.get("MAIL_LOCAL_PORT", cfg["port"])) if local else int(cfg["port"]), timeout=20)
            if not local: s.starttls(context=ssl.create_default_context())
        with s:
            if not local: s.login(cfg["username"], pw)
            s.sendmail(cfg["from_email"], [to], msg.as_string())
    except smtplib.SMTPAuthenticationError:
        raise ValueError("The mail server refused the sign-in. Check the mailbox address and password")
    except smtplib.SMTPRecipientsRefused:
        raise ValueError("The mail server refused this recipient: " + to)
    except smtplib.SMTPSenderRefused:
        raise ValueError("The mail server does not allow sending from " + cfg["from_email"])
    except (smtplib.SMTPException, OSError) as e:
        log.warning("mail failed: %s", e)
        raise ValueError("Could not connect to the mail server. Check the server name and port")


def send_account_mail(to, subject, body_html, body_text="", tenant_id=None):
    """For password resets and similar. Never raises."""
    try:
        conn = get_db(); c = conn.cursor()
        if not tenant_id:
            c.execute("SELECT tenant_id FROM users WHERE LOWER(email)=%s LIMIT 1", ((to or "").lower(),))
            tenant_id = (row(c.fetchone()) or {}).get("tenant_id")
        cfg = mail_config(c, tenant_id, fallback=True); conn.close()
        if not cfg: return False
        deliver(cfg, to, subject, body_html, body_text or re.sub(r"<[^>]+>", " ", body_html))
        return True
    except Exception as e:
        log.warning("account mail to %s failed: %s", to, e)
        return False


def mail_ready(tid):
    conn = get_db(); c = conn.cursor()
    ok = mail_config(c, tid) is not None
    conn.close(); return ok


def layout(title, intro, sections, button=None, sign=""):
    """Plain, well-supported email layout. sections: [(heading, [(left, detail, right, colour)])]"""
    e = html.escape
    body = "".join(
        f"<h2 style='font-size:16px;margin:26px 0 4px;color:#101a30'>{e(h)}</h2><table width='100%' cellpadding='0' cellspacing='0' style='border-collapse:collapse'>"
        + "".join(f"<tr><td style='padding:9px 12px 9px 0;border-top:1px solid #e0e5ed'><b style='color:#101a30'>{e(str(a))}</b><br><span style='color:#66738b;font-size:13px'>{e(str(b))}</span></td>"
                  f"<td align='right' style='padding:9px 0;border-top:1px solid #e0e5ed;white-space:nowrap;color:{k};font-weight:bold;font-size:13px'>{e(str(r))}</td></tr>" for a, b, r, k in items)
        + "</table>" for h, items in sections)
    btn = f"<p style='margin:28px 0 0'><a href='{e(button[1])}' style='background:#1f52d1;color:#fff;text-decoration:none;padding:11px 18px;border-radius:7px;font-weight:bold'>{e(button[0])}</a></p>" if button else ""
    h = (f"<div style='background:#f4f6fa;padding:24px 12px;font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.5;color:#43506a'>"
         f"<div style='max-width:600px;margin:auto;background:#fff;border-top:4px solid #071434;padding:26px 28px'><h1 style='font-size:20px;margin:0 0 10px;color:#101a30'>{e(title)}</h1>"
         + "".join(f"<p style='margin:0 0 10px'>{e(p)}</p>" for p in intro) + body + btn
         + (f"<p style='margin:28px 0 0;white-space:pre-line'>{e(sign)}</p>" if sign else "") + "</div></div>")
    t = title + "\n\n" + "\n\n".join(intro) + "".join("\n\n" + hd + "\n" + "\n".join(f"- {a} ({b}): {r}" for a, b, r, _ in it) for hd, it in sections)
    return h, t + (f"\n\n{button[0]}: {button[1]}" if button else "") + (f"\n\n{sign}" if sign else "")


# ─── Due dates based on the AGM ───────────────────────────────────────────────
AGM_FORMS = {"ADT-1": 14, "AOC-4": 30, "AOC-4 XBRL": 30, "AOC-4 CFS": 30, "MGT-7": 60, "MGT-7A": 60}
# MCA relaxations: filings up to this date carry no additional fee. After it, the fee runs from the normal due date.
RELAX = {
    "2024-25": {f: (date(2026, 1, 31), "08/2025") for f in ("AOC-4", "AOC-4 XBRL", "AOC-4 CFS", "MGT-7", "MGT-7A")},
    "2025-26": {**{f: (date(2026, 12, 31), "05/2026") for f in ("AOC-4", "AOC-4 XBRL", "AOC-4 CFS")},
                **{f: (date(2027, 1, 31), "05/2026") for f in ("MGT-7", "MGT-7A")},
                "CRA-4": (date(2026, 12, 31), "06/2026"), "DPT-3": (date(2026, 7, 31), "02/2026")},
}


def fy_year(fy):
    try: return int(str(fy)[:4])
    except ValueError: return None


def first_fy(inc):
    """First financial year of a company. One formed in January to March closes its first year the next March."""
    d = pd(inc)
    return d.year if d else None


def form_due(form, fy, company, meetings):
    """Returns (due date, normal due date, explanation), or None where the rule does not apply."""
    y = fy_year(fy)
    if y is None: return None
    form = str(form or "").strip().upper(); ctype = (company.get("company_type") or "").lower()
    opc = "one person" in ctype or "opc" in ctype
    inc = pd(company.get("incorporation_date"))
    if form in AGM_FORMS:
        if "llp" in ctype: return None
        if opc and form.startswith("AOC-4"):
            base, why = None, "One Person Company: 180 days from the end of the financial year"
            due = date(y + 1, 9, 27)
        else:
            first = inc is not None and first_fy(inc) == y
            last = date(y + 1, 12, 31) if first else date(y + 1, 9, 30)
            agm = [m for m in meetings if re.search(r"\bagm\b|annual general", (m.get("meeting_type") or "").lower())
                   and "extra" not in (m.get("meeting_type") or "").lower() and "egm" not in (m.get("meeting_type") or "").lower()
                   and (m.get("status") or "") not in ("cancelled", "adjourned") and pd(m.get("meeting_date"))
                   and date(y + 1, 4, 1) <= pd(m["meeting_date"]) <= date(y + 2, 3, 31)]
            done = sorted(pd(m["meeting_date"]) for m in agm if m.get("status") in ("held", "completed"))
            plan = sorted(pd(m["meeting_date"]) for m in agm if m.get("status") not in ("held", "completed"))
            if opc: base, why = last, "One Person Company: counted from the last date for an AGM"
            elif done:
                base = done[0]; why = f"AGM held on {dmy(base)}"
                if base > last: why += ". This is after the last date for the AGM, so check that an extension was granted"
            elif plan and plan[0] <= last: base, why = plan[0], f"AGM planned for {dmy(plan[0])}"
            else: base, why = last, f"No AGM recorded, so {dmy(last)} is assumed"
            due = base + timedelta(days=AGM_FORMS[form])
    elif form == "DPT-3": due, why = date(y + 1, 6, 30), "30 June after the financial year"
    elif form == "CRA-4": return None
    else: return None
    rel = RELAX.get(str(fy), {}).get(form)
    if rel and rel[0] > due:
        return rel[0], due, f"MCA Circular {rel[1]}: no additional fee up to {dmy(rel[0])}. Normal due date {dmy(due)}. {why}"
    return due, due, why


def refresh_due_dates(c, tenant_id=None, company_id=None):
    """Recalculates open filings. Dates that a person typed in are left alone."""
    q = """SELECT cc.id, cc.company_id, cc.form_code, cc.financial_year, cc.due_date, cc.statutory_due, cc.due_basis, cc.due_locked,
                  co.company_type, co.incorporation_date FROM compliance_calendar cc JOIN companies co ON co.id=cc.company_id
           WHERE COALESCE(cc.status,'pending') NOT IN ('filed','na') AND COALESCE(cc.due_locked,0)=0"""
    p = []
    if tenant_id: q += " AND cc.tenant_id=%s"; p.append(tenant_id)
    if company_id: q += " AND cc.company_id=%s"; p.append(company_id)
    c.execute(q, p); items = rows(c.fetchall())
    if not items: return 0
    c.execute("SELECT company_id, meeting_type, meeting_date, status FROM meetings WHERE company_id = ANY(%s)", (list({i["company_id"] for i in items}),))
    by = {}
    for m in rows(c.fetchall()): by.setdefault(m["company_id"], []).append(m)
    n = 0
    for i in items:
        r = form_due(i["form_code"], i["financial_year"], i, by.get(i["company_id"], []))
        if not r: continue
        due, normal, why = r
        if i["statutory_due"] is None:
            # First run: only touch dates that the app itself filled in earlier
            y = fy_year(i["financial_year"]); d = pd(i["due_date"])
            if d and d not in (due, normal, date(y + 1, 10, 14), date(y + 1, 10, 29), date(y + 1, 10, 30), date(y + 1, 11, 28), date(y + 1, 11, 29), date(y + 1, 6, 30)):
                c.execute("UPDATE compliance_calendar SET due_locked=1, due_basis=%s WHERE id=%s", ("Date entered by your team", i["id"])); continue
        if (str(i["due_date"])[:10], str(i["statutory_due"])[:10], i["due_basis"]) != (due.isoformat(), normal.isoformat(), why):
            c.execute("""UPDATE compliance_calendar SET due_date=%s, statutory_due=%s, due_basis=%s,
                         status=CASE WHEN status='overdue' AND %s >= %s THEN 'pending' ELSE status END WHERE id=%s""",
                      (due, normal, why, due, today(), i["id"])); n += 1
    return n


def annual_return_form(company):
    """MGT-7A is for small companies and OPCs. Public and Section 8 companies, and groups, file MGT-7."""
    t = (company.get("company_type") or "").lower()
    if "one person" in t or "opc" in t: return "MGT-7A"
    if "public" in t or "section 8" in t or company.get("parent_company_id") or (company.get("group_role") or "").lower() in ("holding", "parent", "subsidiary"): return "MGT-7"
    return "MGT-7A" if float(company.get("paid_up_capital") or 0) <= 10_00_00_000 else "MGT-7"


# ─── Late-fee estimate (Companies (Registration Offices and Fees) Rules, 2014) ─
PER_DAY = {"AOC-4", "AOC-4 XBRL", "AOC-4 CFS", "MGT-7", "MGT-7A"}
MULTIPLE = {"ADT-1", "DPT-3", "DIR-12", "MGT-14", "PAS-3", "INC-22", "CHG-4", "ADT-3", "CRA-4", "BEN-2", "MGT-6", "CRA-2"}


def normal_fee(company):
    cap = float(company.get("authorized_capital") or 0)
    if cap <= 0: return None
    for limit, fee in ((1_00_000, 200), (5_00_000, 300), (25_00_000, 400), (1_00_00_000, 500)):
        if cap < limit: return fee
    return 600


def late_fee(item, company, on=None):
    """Returns {"amount", "days", "how"} for an overdue filing, or None."""
    on = on or today(); due = pd(item.get("due_date")); start = pd(item.get("statutory_due")) or due
    form = str(item.get("form_code") or "").strip().upper()
    if not due or on <= due or item.get("status") in ("filed", "na"): return None
    if "llp" in (company.get("company_type") or "").lower(): return None
    days = (on - start).days
    if form in PER_DAY:
        return {"amount": days * 100, "days": days, "how": f"Rs. 100 a day for {days} days"}
    if form in MULTIPLE:
        base = normal_fee(company)
        if not base: return {"amount": None, "days": days, "how": "Add the authorised capital to the company record to see an estimate"}
        x = 1 if form == "ADT-1" and days <= 15 else 2 if days <= 30 else 4 if days <= 60 else 6 if days <= 90 else 10 if days <= 180 else 12
        return {"amount": base * x, "days": days, "how": f"{x} times the normal fee of Rs. {base}, {days} days late"}
    return None


def enrich(c, items, tid):
    """Adds the late-fee estimate and the number of proof files to calendar rows."""
    if not items: return items
    c.execute("SELECT id, company_type, authorized_capital FROM companies WHERE id = ANY(%s)", (list({i["company_id"] for i in items}),))
    cos = {r["id"]: r for r in rows(c.fetchall())}
    c.execute("SELECT entity_id, COUNT(*) AS n FROM attachments WHERE entity_type='calendar' AND entity_id = ANY(%s) GROUP BY entity_id", ([i["id"] for i in items],))
    files = {r["entity_id"]: r["n"] for r in rows(c.fetchall())}
    for i in items:
        i["late_fee"] = late_fee(i, cos.get(i["company_id"], {})); i["proof_files"] = files.get(i["id"], 0)
    return items


def filing_block(c, entity, eid, srn):
    """A filing counts as filed only with its SRN and a copy of the challan or acknowledgement."""
    if not (srn or "").strip(): return "Enter the SRN before marking this as filed"
    c.execute("SELECT 1 FROM attachments WHERE entity_type=%s AND entity_id=%s LIMIT 1", (entity, eid))
    if not c.fetchone(): return "Attach the challan or acknowledgement before marking this as filed"
    return None


# ─── What needs to be sent ────────────────────────────────────────────────────
RED, AMBER, BLUE = "#b3261e", "#9a5a00", "#43506a"


def when(d):
    n = (pd(d) - today()).days
    if n < 0: return (f"{-n} day{'s' if n != -1 else ''} overdue", RED)
    if n == 0: return ("Due today", RED)
    return (f"Due in {n} day{'s' if n != 1 else ''}", AMBER if n <= 7 else BLUE)


def staff_messages(c, tid):
    """One message for each person who has overdue or upcoming work."""
    t, soon = today(), today() + timedelta(days=7)
    c.execute("SELECT id, name, email, role FROM users WHERE tenant_id=%s AND is_active=1 AND COALESCE(is_platform_admin,0)=0 ORDER BY name", (tid,))
    people = rows(c.fetchall())
    c.execute("""SELECT t.*, co.name AS company_name FROM tasks t LEFT JOIN companies co ON co.id=t.company_id
                 WHERE t.tenant_id=%s AND t.status NOT IN ('completed','cancelled') AND t.due_date IS NOT NULL AND t.due_date<=%s ORDER BY t.due_date""", (tid, soon))
    tasks = rows(c.fetchall())
    c.execute("""SELECT cc.*, co.name AS company_name FROM compliance_calendar cc JOIN companies co ON co.id=cc.company_id
                 WHERE cc.tenant_id=%s AND COALESCE(cc.status,'pending') NOT IN ('filed','na') AND cc.due_date<=%s ORDER BY cc.due_date""", (tid, soon))
    filings = enrich(c, rows(c.fetchall()), tid)
    out = []
    for u in people:
        mine = [x for x in tasks if u["id"] in (x.get("assigned_to"), x.get("task_manager"), x.get("task_leader"))]
        sec = []
        for head, test in (("Overdue tasks", lambda d: d < t), ("Tasks due in the next 7 days", lambda d: d >= t)):
            part = [x for x in mine if test(pd(x["due_date"]))]
            if part: sec.append((f"{head} ({len(part)})", [(x["title"], x.get("company_name") or "General", *when(x["due_date"])) for x in part[:15]]))
        if u["role"] in ("superadmin", "manager") and filings:
            def detail(f):
                lf = f.get("late_fee")
                return f["company_name"] + (f", estimated late fee Rs. {money(lf['amount'])}" if lf and lf["amount"] else "")
            sec.append((f"Filings overdue or due in 7 days ({len(filings)})", [(f"{f['form_code']}: {f.get('form_name') or ''}", detail(f), *when(f["due_date"])) for f in filings[:20]]))
        if not sec: continue
        ok = bool(EMAIL_RE.match(u.get("email") or "")) and not (u["email"] or "").lower().endswith(PLACEHOLDER_DOMAINS)
        late = sum(1 for x in mine if pd(x["due_date"]) < t)
        subj = f"Your work for {t.strftime('%d %b')}: " + (f"{late} overdue, " if late else "") + f"{len(mine) - late} due soon"
        h, tx = layout(f"Good morning, {u['name'].split()[0] if u.get('name') else ''}".rstrip(", "), ["This is what is overdue or due in the next 7 days."], sec, ("Open TaxlyCMS", SITE))
        out.append({"to": u.get("email"), "name": u["name"], "ok": ok, "subject": subj, "html": h, "text": tx,
                    "items": [s[0] for s in sec], "note": "" if ok else "Sample or missing email address"})
    return out


def _stage(due, days):
    """The reminder step that a due date has reached, or None."""
    n = (pd(due) - today()).days
    if n < 0: return f"late-{(-n - 1) // 14}" if n >= -84 else None     # every 14 days, for up to 12 weeks
    hit = [d for d in sorted(int(x) for x in days) if n <= d]
    return f"d{hit[0]}" if hit else None


def client_messages(c, tid, st=None):
    """One message for each company, holding only reminders that have not been sent yet."""
    st = st or settings(c, tid); cm = st["client_mail"]; firm = st["firm"]; cand = []
    if cm.get("kyc"):
        c.execute("""SELECT d.id, d.name, d.din, d.company_id, k.next_due_date AS due FROM directors d JOIN director_kyc k ON k.director_id=d.id
                     JOIN companies co ON co.id=d.company_id WHERE co.tenant_id=%s AND d.is_active=1 AND k.next_due_date IS NOT NULL""", (tid,))
        seen = set()
        for r in rows(c.fetchall()):
            k = (r["din"] or r["id"], r["company_id"])
            if k in seen or not pd(r["due"]): continue
            seen.add(k); cand.append(("kyc", r["id"], r["company_id"], r["due"], f"Director KYC for {r['name']}", "Needs the director's mobile number, email address and OTP"))
    if cm.get("dsc"):
        c.execute("""SELECT s.id, s.holder_name, s.company_id, s.valid_to AS due FROM dsc_records s JOIN companies co ON co.id=s.company_id
                     WHERE co.tenant_id=%s AND s.is_active=1 AND s.valid_to IS NOT NULL""", (tid,))
        cand += [("dsc", r["id"], r["company_id"], r["due"], f"Digital signature of {r['holder_name']}", "Renewal needs fresh identity verification") for r in rows(c.fetchall()) if pd(r["due"])]
    if cm.get("sign"):
        c.execute("SAVEPOINT es")
        try:
            c.execute("""SELECT e.id, e.doc_title, e.deadline AS due, d.company_id FROM esign_requests e JOIN documents d ON d.id=e.doc_id
                         JOIN companies co ON co.id=d.company_id WHERE co.tenant_id=%s AND e.status='pending'""", (tid,))
            cand += [("sign", r["id"], r["company_id"], r["due"], f"Signature on {r['doc_title']}", "Waiting for your signature") for r in rows(c.fetchall()) if pd(r["due"])]
            c.execute("RELEASE SAVEPOINT es")
        except Exception:
            c.execute("ROLLBACK TO SAVEPOINT es")
    c.execute("SELECT kind, entity_id, due_date, stage FROM reminder_log WHERE tenant_id=%s", (tid,))
    sent = {(r["kind"], r["entity_id"], r["due_date"], r["stage"]) for r in rows(c.fetchall())}
    c.execute("SELECT id, name, email FROM companies WHERE tenant_id=%s AND COALESCE(status,'active')='active'", (tid,))
    cos = {r["id"]: r for r in rows(c.fetchall())}; group = {}
    for kind, eid, cid, due, title, detail in cand:
        stg = _stage(due, cm.get("days") or [30, 15, 7, 1])
        if not stg or cid not in cos or (kind, eid, str(due)[:10], stg) in sent: continue
        group.setdefault(cid, []).append((kind, eid, str(due)[:10], stg, title, detail))
    out = []
    for cid, items in group.items():
        co = cos[cid]; items.sort(key=lambda x: x[2]); em = (co.get("email") or "").strip()
        ok = bool(EMAIL_RE.match(em)) and not em.lower().endswith(PLACEHOLDER_DOMAINS)
        sign = "Regards,\n" + "\n".join(x for x in (firm["name"], firm["phone"], firm["email"]) if x)
        h, tx = layout(f"Action needed for {co['name']}", ["We look after your company's compliance records. The items below need your attention.", "Please reply to this email and we will help you complete them."],
                       [("What is due", [(t, f"{d}. Date: {dmy(due)}", *when(due)) for _, _, due, _, t, d in items])], None, sign)
        out.append({"company_id": cid, "name": co["name"], "to": em, "ok": ok, "subject": f"Reminder for {co['name']}: {items[0][4]}" + (f" and {len(items) - 1} more" if len(items) > 1 else ""),
                    "html": h, "text": tx, "items": [x[4] for x in items], "keys": [x[:4] for x in items], "note": "" if ok else "No email address on the company record"})
    out.sort(key=lambda x: x["name"])
    return out


def send_batch(tid, kind):
    """Sends all staff or client messages that are due now."""
    conn = get_db(); c = conn.cursor()
    st = settings(c, tid); cfg = mail_config(c, tid)
    msgs = staff_messages(c, tid) if kind == "staff" else client_messages(c, tid, st)
    conn.commit(); conn.close()
    if not cfg: return {"sent": 0, "failed": 0, "error": "Set up the mailbox first"}
    sent = failed = 0; err = ""
    for m in msgs:
        if not m["ok"]: continue
        claimed = []
        if kind == "client":     # claim first, so two runs can never send the same reminder twice
            conn = get_db(); c = conn.cursor()
            for k, eid, due, stg in m["keys"]:
                i = str(uuid.uuid4())
                c.execute("""INSERT INTO reminder_log (id,tenant_id,company_id,kind,entity_id,due_date,stage,sent_to) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
                             ON CONFLICT DO NOTHING""", (i, tid, m["company_id"], k, eid, due, stg, m["to"]))
                if c.rowcount: claimed.append(i)
            conn.commit(); conn.close()
            if not claimed: continue
        try:
            deliver(cfg, m["to"], m["subject"], m["html"], m["text"], reply_to=st["firm"]["email"], sender_name=cfg.get("from_name") or st["firm"]["name"]); sent += 1
        except ValueError as e:
            failed += 1; err = str(e)
            if claimed:
                conn = get_db(); c = conn.cursor(); c.execute("DELETE FROM reminder_log WHERE id = ANY(%s)", (claimed,)); conn.commit(); conn.close()
            if "sign-in" in err or "connect" in err or "password" in err: break
    return {"sent": sent, "failed": failed, "error": err}


# ─── Daily jobs ───────────────────────────────────────────────────────────────
def _claim(job, tid, result=None):
    conn = get_db(); c = conn.cursor()
    c.execute("INSERT INTO job_runs (job,tenant_id,run_date,result) VALUES (%s,%s,%s,%s) ON CONFLICT DO NOTHING", (job, tid, today(), result))
    won = c.rowcount == 1; conn.commit(); conn.close(); return won


def _finish(job, tid, result):
    conn = get_db(); c = conn.cursor()
    c.execute("UPDATE job_runs SET result=%s WHERE job=%s AND tenant_id=%s AND run_date=%s", (json.dumps(result)[:800], job, tid, today())); conn.commit(); conn.close()


def tick(now=None):
    now = now or datetime.now(IST)
    if now.hour >= 6 and _claim("checks", "-"):
        from compliance import run_compliance_checks
        conn = get_db(); c = conn.cursor(); n = refresh_due_dates(c); conn.commit(); conn.close()
        _finish("checks", "-", {"dates": n, **(run_compliance_checks() or {})})
    if not 6 <= now.hour < 20 or now.weekday() == 6: return
    conn = get_db(); c = conn.cursor()
    c.execute("SELECT t.id FROM tenants t JOIN mail_settings m ON m.tenant_id=t.id WHERE COALESCE(t.status,'active') IN ('active','trial') AND m.password_enc IS NOT NULL")
    todo = [(r["id"], settings(c, r["id"])) for r in rows(c.fetchall())]; conn.commit(); conn.close()
    for tid, st in todo:
        s = st["staff_mail"]
        if now.hour < int(s.get("hour") or 8): continue
        if s.get("on") and (now.weekday() != 5 or s.get("saturday")) and _claim("staff", tid): _finish("staff", tid, send_batch(tid, "staff"))
        if st["client_mail"].get("on") and _claim("client", tid): _finish("client", tid, send_batch(tid, "client"))


_started = set()


def _loop():
    time.sleep(20)
    while True:
        try: tick()
        except Exception as e: log.warning("daily jobs: %s", e)
        time.sleep(60)


def start_worker():
    """One background thread in each process. The job_runs table makes sure that each job runs once a day."""
    if os.getpid() in _started or os.environ.get("NO_DAILY_JOBS"): return
    _started.add(os.getpid())
    threading.Thread(target=_loop, daemon=True, name="daily-jobs").start()


# ─── PDFs ─────────────────────────────────────────────────────────────────────
def _pdf(firm, title, build, footer):
    """A4 page with the firm's letterhead. build(story, style, width) adds the content."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, HRFlowable, Image
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=34, bottomMargin=40, leftMargin=44, rightMargin=44, title=title, author=firm["name"])
    INK = colors.HexColor("#071434"); W = doc.width - 12          # the page frame has 6 pt of padding on each side

    def S(size=9, bold=False, col="#101a30", align=0, lead=1.35):
        return ParagraphStyle("s", fontName="Helvetica-Bold" if bold else "Helvetica", fontSize=size, leading=size * lead, textColor=colors.HexColor(col), alignment=align)
    P = lambda t, *a, **k: Paragraph(html.escape(str(t if t not in (None, "") else "-")).replace("\n", "<br/>"), S(*a, **k))
    left = []
    if firm.get("logo", "").startswith("data:image/"):
        try:
            img = Image(io.BytesIO(base64.b64decode(firm["logo"].split(",", 1)[1]))); k = min(150 / img.imageWidth, 44 / img.imageHeight)
            img.drawWidth, img.drawHeight, img.hAlign = img.imageWidth * k, img.imageHeight * k, "LEFT"; left.append(img)
        except Exception: pass
    left.append(P(firm["name"], 14, True, "#071434"))
    right = "\n".join(x for x in (firm["address"], "  ".join(y for y in (firm["phone"], firm["email"]) if y), f"GSTIN {firm['gstin']}" if firm.get("gstin") else "") if x)
    head = Table([[left, P(right or " ", 8, False, "#43506a", 2)]], colWidths=[W * .5, W * .5])
    head.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "BOTTOM"), ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0)]))
    story = [head, HRFlowable(width="100%", thickness=1.4, color=INK, spaceBefore=4, spaceAfter=10)]

    def table(data, widths, right_cols=(), header=True, size=8.5):
        body = [[x if not isinstance(x, (str, int, float, type(None))) else P(x, size, header and ri == 0, "#43506a" if header and ri == 0 else "#101a30", 2 if ci in right_cols else 0)
                 for ci, x in enumerate(r)] for ri, r in enumerate(data)]
        t = Table(body, colWidths=[W * w for w in widths], repeatRows=1 if header else 0)
        t.setStyle(TableStyle([("LINEBELOW", (0, 0), (-1, -1), .4, colors.HexColor("#d5dbe6")), ("LINEBELOW", (0, 0), (-1, 0), .9 if header else .4, INK if header else colors.HexColor("#d5dbe6")),
                               ("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 3.2), ("BOTTOMPADDING", (0, 0), (-1, -1), 3.6), ("LEFTPADDING", (0, 0), (0, -1), 0), ("RIGHTPADDING", (-1, 0), (-1, -1), 0)]))
        return t
    build(story, P, table, W)

    def foot(cv, d):
        cv.setFont("Helvetica", 7); cv.setFillColor(colors.HexColor("#66738b")); cv.drawString(50, 24, footer[:150]); cv.drawRightString(A4[0] - 50, 24, f"Page {d.page}")
    doc.build(story, onFirstPage=foot, onLaterPages=foot)
    return buf.getvalue()


def status_report(c, tid, cid):
    c.execute("SELECT * FROM companies WHERE id=%s AND tenant_id=%s", (cid, tid)); co = row(c.fetchone())
    if not co: return None, None
    st = settings(c, tid); t = today(); fy = t.year if t.month >= 4 else t.year - 1; a, b = date(fy, 4, 1), date(fy + 1, 3, 31)
    c.execute("SELECT * FROM compliance_calendar WHERE company_id=%s AND COALESCE(status,'pending')<>'na' ORDER BY due_date", (cid,))
    cal = enrich(c, rows(c.fetchall()), tid)
    filed = [x for x in cal if x["status"] == "filed" and a <= (pd(x.get("filed_date")) or pd(x["due_date"])) <= b]
    late = [x for x in cal if x["status"] != "filed" and pd(x["due_date"]) < t]; nxt = [x for x in cal if x["status"] != "filed" and pd(x["due_date"]) >= t]
    c.execute("SELECT d.name, d.din, d.designation, k.next_due_date FROM directors d LEFT JOIN director_kyc k ON k.director_id=d.id WHERE d.company_id=%s AND d.is_active=1 ORDER BY d.name", (cid,)); dirs = rows(c.fetchall())
    c.execute("SELECT holder_name, valid_to FROM dsc_records WHERE company_id=%s AND is_active=1", (cid,)); dsc = {x["holder_name"]: x["valid_to"] for x in rows(c.fetchall())}
    c.execute("SELECT meeting_type, meeting_date, status FROM meetings WHERE company_id=%s AND status IN ('held','completed') ORDER BY meeting_date DESC LIMIT 1", (cid,)); last = row(c.fetchone())
    c.execute("SELECT meeting_type, meeting_date FROM meetings WHERE company_id=%s AND status='scheduled' AND meeting_date>=%s ORDER BY meeting_date LIMIT 1", (cid, t)); nm = row(c.fetchone())
    total = sum(x["late_fee"]["amount"] for x in late if x.get("late_fee") and x["late_fee"]["amount"])

    def build(s, P, table, w):
        from reportlab.platypus import Spacer
        s += [P(f"Compliance status of {co['name']}", 15, True), P(f"As on {dmy(t)}. CIN {co.get('cin') or '-'}. Financial year {fy}-{str(fy + 1)[-2:]}.", 9, False, "#43506a"), Spacer(1, 8)]
        s.append(table([["Filed this year", "Overdue", "Coming up", "Estimated late fee"], [P(str(len(filed)), 17, True, "#11734b"), P(str(len(late)), 17, True, "#b3261e" if late else "#101a30"), P(str(len(nxt)), 17, True), P("Rs. " + money(total) if total else "Nil", 17, True)]], [.25] * 4))
        def part(head, data, widths, rc=(), cap=8):
            if len(data) < 2: return
            s.extend([Spacer(1, 9), P(head + (f" (first {cap} of {len(data) - 1})" if len(data) - 1 > cap else ""), 10.5, True), Spacer(1, 2), table(data[:cap + 1], widths, rc)])
        fee = lambda x: ("Rs. " + money(x["late_fee"]["amount"])) if x.get("late_fee") and x["late_fee"]["amount"] else "-"
        part("Overdue", [["Form", "Particulars", "Due date", "Days", "Late fee (est.)"]] + [[x["form_code"], x.get("form_name"), dmy(x["due_date"]), (t - pd(x["due_date"])).days, fee(x)] for x in late], [.13, .42, .17, .1, .18], (3, 4))
        part("Due next", [["Form", "Particulars", "Due date", "In"]] + [[x["form_code"], x.get("form_name"), dmy(x["due_date"]), f"{(pd(x['due_date']) - t).days} days"] for x in nxt], [.13, .55, .17, .15], (3,), 7)
        part("Filed this year", [["Form", "Particulars", "Filed on", "SRN"]] + [[x["form_code"], x.get("form_name"), dmy(x.get("filed_date")), x.get("srn")] for x in filed], [.13, .47, .17, .23], (), 8)
        def st_(d):
            d = pd(d); return "Not recorded" if not d else dmy(d) + (" (overdue)" if d < t else "")
        part("Directors", [["Name", "DIN", "Next KYC", "Digital signature valid to"]] + [[x["name"], x.get("din"), st_(x.get("next_due_date")), dmy(dsc[x["name"]]) + (" (expired)" if pd(dsc[x["name"]]) and pd(dsc[x["name"]]) < t else "") if x["name"] in dsc else "Not recorded"] for x in dirs], [.32, .16, .24, .28], (), 7)
        m = []
        if last: m.append(f"Last meeting: {last['meeting_type']} on {dmy(last['meeting_date'])}.")
        if nm: m.append(f"Next meeting: {nm['meeting_type']} on {dmy(nm['meeting_date'])}.")
        if m: s += [Spacer(1, 9), P(" ".join(m), 9)]
    return _pdf(st["firm"], "Compliance status", build, "Late fees are estimates of the MCA additional fee only. MCA calculates the final amount when the form is filed."), co


def invoice_pdf(inv):
    firm = json.loads(inv["firm"]); cl = json.loads(inv["client"]); lines = json.loads(inv["lines"])
    taxed = float(inv["tax_total"] or 0) > 0

    def build(s, P, table, w):
        from reportlab.platypus import Spacer
        s += [P("Tax invoice" if taxed else "Invoice", 15, True), Spacer(1, 6)]
        to = "\n".join(x for x in (cl["name"], cl.get("address"), f"GSTIN {cl['gstin']}" if cl.get("gstin") else "", f"CIN {cl['cin']}" if cl.get("cin") else "") if x)
        s.append(table([["Billed to", "Invoice number", "Invoice date", "Pay by"], [to, inv["number"], dmy(inv["invoice_date"]), dmy(inv["due_date"])]], [.46, .22, .16, .16]))
        s += [Spacer(1, 12), table([["Particulars", "SAC", "Professional fee", "Government fee"]] + [[x["description"], firm.get("sac") or "-", money(x["fee"]), money(x["govt_fee"]) if x["govt_fee"] else "-"] for x in lines], [.52, .12, .19, .17], (2, 3)), Spacer(1, 6)]
        tot = [["Professional fees", money(inv["fee_total"])]]
        r = float(inv["tax_rate"] or 0); tx = Decimal(str(inv["tax_total"] or 0))
        if taxed and inv["tax_type"] == "cgst":
            half = (tx / 2).quantize(Decimal("0.01"), ROUND_HALF_UP); tot += [[f"CGST at {r / 2:g}%", money(half)], [f"SGST at {r / 2:g}%", money(tx - half)]]
        elif taxed: tot.append([f"IGST at {r:g}%", money(tx)])
        if float(inv["govt_total"] or 0): tot.append(["Government fees paid on your behalf", money(inv["govt_total"])])
        tot.append([P("Total (Rs.)", 10.5, True), P(money(inv["total"]), 10.5, True, align=2)])
        got = float(inv["received"] or 0) + float(inv["tds"] or 0)
        if got: tot += [["Received, with TDS", money(got)], [P("Balance (Rs.)", 10.5, True), P(money(float(inv["total"]) - got), 10.5, True, align=2)]]
        t2 = table(tot, [.34, .18], (1,), False, 9); t2.hAlign = "RIGHT"; s.append(t2)
        if inv["status"] == "cancelled": s += [Spacer(1, 8), P("This invoice is cancelled.", 12, True, "#b3261e")]
        if firm.get("bank"): s += [Spacer(1, 14), P("Payment details", 10, True), P(firm["bank"], 9)]
        if inv.get("notes"): s += [Spacer(1, 10), P("Notes", 10, True), P(inv["notes"], 9)]
        s += [Spacer(1, 34), P(f"For {firm['name']}", 9, align=2), Spacer(1, 26), P("Authorised signatory", 9, False, "#43506a", 2)]
    return _pdf(firm, f"Invoice {inv['number']}", build, f"{firm['name']}   Invoice {inv['number']}")


# ─── Routes ───────────────────────────────────────────────────────────────────
def _num(v, name="amount"):
    try: n = Decimal(str(v if v not in (None, "") else 0)).quantize(Decimal("0.01"), ROUND_HALF_UP)
    except Exception: raise ValueError(f"Enter a valid {name}")
    if not n.is_finite() or n < 0 or n > Decimal("999999999"): raise ValueError(f"Enter a valid {name}")
    return n


def register(app, attach_dir, allowed, max_mb):
    office = require_role("superadmin", "manager"); owner = require_role("superadmin")

    @app.errorhandler(ValueError)
    def _bad(e):
        if request.path.startswith("/api/"): 
            log.warning("bad request %s: %s", request.path, e)
            return jsonify({"error": str(e) if str(e).startswith(("Enter", "Choose", "Use ", "Attach", "Add")) else "Please check the values and try again"}), 400
        raise e

    def need_tenant():
        return None if g.tenant_id else (jsonify({"error": "Sign in with a firm account to use this"}), 400)

    # settings
    @app.route("/api/firm/settings", methods=["GET"])
    @office
    def firm_settings():
        if need_tenant(): return need_tenant()
        conn = get_db(); c = conn.cursor(); s = settings(c, g.tenant_id)
        c.execute("SELECT host, port, username, from_email, from_name, last_ok, last_error, password_enc IS NOT NULL AS saved FROM mail_settings WHERE tenant_id=%s", (g.tenant_id,))
        s["mail"] = row(c.fetchone()) or {"saved": False}; s["mail"]["server_default"] = not s["mail"]["saved"] and mail_config(c, g.tenant_id) is not None
        c.execute("SELECT job, run_date, at, result FROM job_runs WHERE tenant_id=%s ORDER BY at DESC LIMIT 4", (g.tenant_id,)); s["runs"] = rows(c.fetchall())
        s["can_edit"] = g.role == "superadmin"; s["home"] = g.tenant_id == HOME_TENANT
        conn.close(); return jsonify(s)

    @app.route("/api/firm/settings", methods=["PUT"])
    @owner
    def firm_settings_save():
        if need_tenant(): return need_tenant()
        d = request.get_json(silent=True) or {}
        conn = get_db(); c = conn.cursor(); s = settings(c, g.tenant_id); now = datetime.now(IST)
        if isinstance(d.get("firm"), dict):
            f = d["firm"]
            for k in ("name", "address", "phone", "email", "gstin", "pan", "bank", "sac", "prefix"):
                if k in f: s["firm"][k] = str(f[k] or "").strip()[:600]
            s["firm"]["gstin"] = s["firm"]["gstin"].upper(); s["firm"]["prefix"] = re.sub(r"[^A-Za-z0-9-]", "", s["firm"]["prefix"])[:6] or "INV"
            if s["firm"]["gstin"] and not re.match(r"^\d{2}[A-Z]{5}\d{4}[A-Z][A-Z0-9]Z[A-Z0-9]$", s["firm"]["gstin"]): raise ValueError("Enter a valid 15-character GSTIN, or leave it empty")
            if s["firm"]["email"] and not EMAIL_RE.match(s["firm"]["email"]): raise ValueError("Enter a valid firm email address")
            if "gst_rate" in f: s["firm"]["gst_rate"] = float(min(_num(f["gst_rate"], "GST rate"), Decimal(28)))
            if "pay_days" in f: s["firm"]["pay_days"] = int(min(_num(f["pay_days"], "number of days"), Decimal(180)))
            if "logo" in f:
                lg = str(f["logo"] or "")
                if lg and (not re.match(r"^data:image/(png|jpeg);base64,[A-Za-z0-9+/=]+$", lg) or len(lg) > 700_000): raise ValueError("Use a PNG or JPG logo smaller than 500 KB")
                s["firm"]["logo"] = lg
        if isinstance(d.get("fee_rates"), dict):
            s["fee_rates"] = {str(k).strip().upper()[:30]: float(_num(v, "fee")) for k, v in list(d["fee_rates"].items())[:60] if str(k).strip()}
        if isinstance(d.get("staff_mail"), dict):
            m = d["staff_mail"]; was = s["staff_mail"]["on"]
            s["staff_mail"] = {"on": bool(m.get("on")), "hour": min(max(int(m.get("hour") or 8), 6), 18), "saturday": bool(m.get("saturday"))}
            if s["staff_mail"]["on"] and not was and now.hour >= s["staff_mail"]["hour"]:     # first one goes out tomorrow
                c.execute("INSERT INTO job_runs (job,tenant_id,run_date,result) VALUES ('staff',%s,%s,'{}') ON CONFLICT DO NOTHING", (g.tenant_id, today()))
        if isinstance(d.get("client_mail"), dict):
            m = d["client_mail"]; was = s["client_mail"]["on"]
            days = sorted({int(x) for x in (m.get("days") or []) if str(x).isdigit() and 0 < int(x) <= 90}, reverse=True) or [30, 15, 7, 1]
            s["client_mail"] = {"on": bool(m.get("on")), "kyc": bool(m.get("kyc")), "dsc": bool(m.get("dsc")), "sign": bool(m.get("sign")), "days": days}
            if s["client_mail"]["on"] and not was and now.hour >= s["staff_mail"]["hour"]:
                c.execute("INSERT INTO job_runs (job,tenant_id,run_date,result) VALUES ('client',%s,%s,'{}') ON CONFLICT DO NOTHING", (g.tenant_id, today()))
        save_settings(c, g.tenant_id, s); conn.commit(); conn.close()
        return jsonify({"success": True})

    @app.route("/api/firm/mail", methods=["PUT"])
    @owner
    def firm_mail_save():
        """Saves the mailbox only after a test message has gone through."""
        if need_tenant(): return need_tenant()
        if not _rate_limit("mailsave:" + g.tenant_id, 10, 600): return jsonify({"error": "Too many attempts. Try again in 10 minutes"}), 429
        d = request.get_json(silent=True) or {}
        host, user = str(d.get("host") or "").strip().lower(), str(d.get("username") or "").strip()
        port, frm = int(d.get("port") or 465), str(d.get("from_email") or user).strip()
        if not host or not EMAIL_RE.match(user): raise ValueError("Enter the mail server and the full mailbox address")
        if not EMAIL_RE.match(frm): raise ValueError("Enter a valid sender address")
        conn = get_db(); c = conn.cursor()
        c.execute("SELECT host, username, password_enc FROM mail_settings WHERE tenant_id=%s", (g.tenant_id,)); old = row(c.fetchone()) or {}
        pw = str(d.get("password") or "")
        if not pw and (old.get("host"), old.get("username")) != (host, user): raise ValueError("Enter the mailbox password")
        try: enc = _cipher().encrypt(pw.encode()).decode() if pw else old["password_enc"]
        except ImportError: return jsonify({"error": "The server is missing a component needed to store the password safely. Contact support"}), 503
        cfg = {"host": host, "port": port, "username": user, "password_enc": enc, "from_email": frm, "from_name": str(d.get("from_name") or "").strip()[:80]}
        to = str(d.get("test_to") or "").strip() or user
        h, t = layout("Email is working", ["This is the test message from TaxlyCMS. Your firm can now send reminders, reports and invoices from this mailbox."], [])
        try: deliver(cfg, to, "TaxlyCMS: email is working", h, t)
        except ValueError as e: conn.close(); return jsonify({"error": str(e)}), 400
        c.execute("""INSERT INTO mail_settings (tenant_id,host,port,username,password_enc,from_email,from_name,last_ok) VALUES (%s,%s,%s,%s,%s,%s,%s,NOW())
                     ON CONFLICT (tenant_id) DO UPDATE SET host=EXCLUDED.host, port=EXCLUDED.port, username=EXCLUDED.username, password_enc=EXCLUDED.password_enc,
                     from_email=EXCLUDED.from_email, from_name=EXCLUDED.from_name, last_ok=NOW(), last_error=NULL, updated_at=NOW()""",
                  (g.tenant_id, host, port, user, enc, frm, cfg["from_name"]))
        conn.commit(); conn.close()
        return jsonify({"success": True, "to": to})

    @app.route("/api/firm/mail", methods=["DELETE"])
    @owner
    def firm_mail_remove():
        conn = get_db(); c = conn.cursor(); c.execute("DELETE FROM mail_settings WHERE tenant_id=%s", (g.tenant_id,)); conn.commit(); conn.close()
        return jsonify({"success": True})

    @app.route("/api/reminders/preview")
    @office
    def reminders_preview():
        if need_tenant(): return need_tenant()
        conn = get_db(); c = conn.cursor()
        strip = lambda ms: [{k: m.get(k) for k in ("to", "name", "ok", "subject", "html", "items", "note")} for m in ms]
        out = {"staff": strip(staff_messages(c, g.tenant_id)), "client": strip(client_messages(c, g.tenant_id)), "mail": mail_config(c, g.tenant_id) is not None}
        conn.commit(); conn.close(); return jsonify(out)

    @app.route("/api/reminders/send", methods=["POST"])
    @owner
    def reminders_send():
        if need_tenant(): return need_tenant()
        kind = (request.get_json(silent=True) or {}).get("kind")
        if kind not in ("staff", "client"): raise ValueError("Choose who to send to")
        if not _rate_limit("remsend:" + g.tenant_id, 4, 600): return jsonify({"error": "Reminders were sent a moment ago. Try again in 10 minutes"}), 429
        r = send_batch(g.tenant_id, kind)
        if r["error"] and not r["sent"]: return jsonify({"error": r["error"]}), 400
        return jsonify(r)

    # proof of filing
    @app.route("/api/compliance-calendar/<eid>/file", methods=["POST"])
    @login_required
    def mark_filed(eid):
        conn = get_db(); c = conn.cursor()
        c.execute("SELECT * FROM compliance_calendar WHERE id=%s AND tenant_id=%s FOR UPDATE", (eid, g.tenant_id)); it = row(c.fetchone())
        if not it: return jsonify({"error": "Filing not found"}), 404
        srn, on = (request.form.get("srn") or "").strip()[:40], pd(request.form.get("filed_date"))
        if not srn: raise ValueError("Enter the SRN")
        if not on or on > today(): raise ValueError("Enter the date of filing. It cannot be in the future")
        paid, fee = _num(request.form.get("amount_paid"), "government fee"), _num(request.form.get("fee"), "professional fee")
        f = request.files.get("file")
        if f and f.filename:
            ext = Path(f.filename).suffix.lower()
            if ext not in allowed: raise ValueError("Attach a PDF, image, Word or Excel file")
            raw = f.read(max_mb * 1024 * 1024 + 1)
            if len(raw) > max_mb * 1024 * 1024: raise ValueError(f"Attach a file smaller than {max_mb} MB")
            if not raw: raise ValueError("Attach a file that is not empty")
            aid = str(uuid.uuid4()); attach_dir.mkdir(parents=True, exist_ok=True); (attach_dir / f"{aid}{ext}").write_bytes(raw)
            c.execute("""INSERT INTO attachments (id,entity_type,entity_id,filename,original_name,file_size,mime_type,uploaded_by,tenant_id) VALUES (%s,'calendar',%s,%s,%s,%s,%s,%s,%s)""",
                      (aid, eid, f"{aid}{ext}", secure_filename(f.filename) or f"challan{ext}", len(raw), f.content_type or "application/octet-stream", g.user_id, g.tenant_id))
        why = filing_block(c, "calendar", eid, srn)
        if why: conn.rollback(); conn.close(); return jsonify({"error": why}), 400
        c.execute("UPDATE compliance_calendar SET status='filed', srn=%s, filed_date=%s, challan_no=%s, amount_paid=%s WHERE id=%s",
                  (srn, on, (request.form.get("challan_no") or "").strip()[:60], paid, eid))
        c.execute("SELECT id, status FROM fee_items WHERE calendar_id=%s AND tenant_id=%s", (eid, g.tenant_id)); ex = row(c.fetchone())
        desc = f"{it['form_code']}: {it.get('form_name') or ''} ({it.get('financial_year') or ''})".replace(" ()", "")
        if g.role == "staff":      # staff do not see fees, so the firm's usual rate is used
            fee = Decimal(str(settings(c, g.tenant_id)["fee_rates"].get(str(it["form_code"]).upper(), 0)))
        if ex and ex["status"] == "unbilled": c.execute("UPDATE fee_items SET fee=%s, govt_fee=%s, work_date=%s WHERE id=%s", (fee, paid, on, ex["id"]))
        elif not ex and (fee or paid):
            c.execute("INSERT INTO fee_items (id,tenant_id,company_id,calendar_id,description,fee,govt_fee,work_date,created_by) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                      (str(uuid.uuid4()), g.tenant_id, it["company_id"], eid, desc, fee, paid, on, g.user_id))
        conn.commit(); conn.close(); return jsonify({"success": True})

    # client status report
    @app.route("/api/companies/<cid>/status-report")
    @login_required
    def company_status_report(cid):
        conn = get_db(); c = conn.cursor(); data, co = status_report(c, g.tenant_id, cid); conn.close()
        if not co: return jsonify({"error": "Company not found"}), 404
        return send_file(io.BytesIO(data), mimetype="application/pdf", as_attachment=True, download_name=f"{secure_filename(co['name'])} status {today()}.pdf")

    @app.route("/api/companies/<cid>/status-report/email", methods=["POST"])
    @office
    def company_status_report_email(cid):
        conn = get_db(); c = conn.cursor(); data, co = status_report(c, g.tenant_id, cid)
        if not co: return jsonify({"error": "Company not found"}), 404
        st, cfg = settings(c, g.tenant_id), mail_config(c, g.tenant_id); conn.close()
        if not cfg: return jsonify({"error": "Set up the mailbox in Settings first"}), 400
        to = str((request.get_json(silent=True) or {}).get("to") or co.get("email") or "")
        h, t = layout(f"Compliance status of {co['name']}", [f"The compliance status report of {co['name']} as on {dmy(today())} is attached.", "Please reply to this email if you have any questions."], [], None,
                      "Regards,\n" + "\n".join(x for x in (st["firm"]["name"], st["firm"]["phone"]) if x))
        try: deliver(cfg, to, f"Compliance status of {co['name']}, {dmy(today())}", h, t, [(f"{secure_filename(co['name'])}_status.pdf", data)], st["firm"]["email"], cfg.get("from_name") or st["firm"]["name"])
        except ValueError as e: return jsonify({"error": str(e)}), 400
        return jsonify({"success": True, "to": to})

    # fees
    @app.route("/api/fees", methods=["GET"])
    @office
    def fees_list():
        conn = get_db(); c = conn.cursor()
        q = """SELECT f.*, co.name AS company_name, i.number AS invoice_number, i.status AS invoice_status FROM fee_items f JOIN companies co ON co.id=f.company_id
               LEFT JOIN invoices i ON i.id=f.invoice_id WHERE f.tenant_id=%s"""
        p = [g.tenant_id]
        if request.args.get("status"): q += " AND f.status=%s"; p.append(request.args["status"])
        if request.args.get("company_id"): q += " AND f.company_id=%s"; p.append(request.args["company_id"])
        c.execute(q + " ORDER BY co.name, f.work_date DESC NULLS LAST", p); r = rows(c.fetchall()); conn.close(); return jsonify(r)

    @app.route("/api/fees", methods=["POST"])
    @office
    def fees_add():
        if need_tenant(): return need_tenant()
        d = request.get_json(silent=True) or {}
        if not d.get("company_id"): raise ValueError("Choose a company")
        desc = str(d.get("description") or "").strip()[:300]
        if not desc: raise ValueError("Enter what the fee is for")
        fee, gov = _num(d.get("fee"), "professional fee"), _num(d.get("govt_fee"), "government fee")
        if not fee and not gov: raise ValueError("Enter an amount")
        i = str(uuid.uuid4()); conn = get_db(); c = conn.cursor()
        c.execute("SELECT 1 FROM companies WHERE id=%s AND tenant_id=%s", (d["company_id"], g.tenant_id))
        if not c.fetchone(): return jsonify({"error": "Company not found"}), 404
        c.execute("INSERT INTO fee_items (id,tenant_id,company_id,description,fee,govt_fee,work_date,created_by) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)",
                  (i, g.tenant_id, d["company_id"], desc, fee, gov, pd(d.get("work_date")) or today(), g.user_id)); conn.commit(); conn.close()
        return jsonify({"id": i}), 201

    @app.route("/api/fees/<fid>", methods=["PUT", "DELETE"])
    @office
    def fees_change(fid):
        conn = get_db(); c = conn.cursor()
        c.execute("SELECT status FROM fee_items WHERE id=%s AND tenant_id=%s FOR UPDATE", (fid, g.tenant_id)); it = row(c.fetchone())
        if not it: return jsonify({"error": "Fee not found"}), 404
        if it["status"] != "unbilled": return jsonify({"error": "This fee is already on an invoice. Cancel the invoice to change it"}), 400
        if request.method == "DELETE": c.execute("DELETE FROM fee_items WHERE id=%s", (fid,))
        else:
            d = request.get_json(silent=True) or {}; desc = str(d.get("description") or "").strip()[:300]
            if not desc: raise ValueError("Enter what the fee is for")
            c.execute("UPDATE fee_items SET description=%s, fee=%s, govt_fee=%s WHERE id=%s", (desc, _num(d.get("fee"), "professional fee"), _num(d.get("govt_fee"), "government fee"), fid))
        conn.commit(); conn.close(); return jsonify({"success": True})

    # invoices
    @app.route("/api/billing/summary")
    @office
    def billing_summary():
        conn = get_db(); c = conn.cursor()
        c.execute("""SELECT (SELECT COALESCE(SUM(fee+govt_fee),0) FROM fee_items WHERE tenant_id=%(t)s AND status='unbilled') AS unbilled,
                            (SELECT COUNT(*) FROM fee_items WHERE tenant_id=%(t)s AND status='unbilled') AS unbilled_n,
                            COALESCE(SUM(total-received-tds) FILTER (WHERE status='unpaid'),0) AS unpaid, COUNT(*) FILTER (WHERE status='unpaid') AS unpaid_n,
                            COALESCE(SUM(total-received-tds) FILTER (WHERE status='unpaid' AND due_date<%(d)s),0) AS overdue, COUNT(*) FILTER (WHERE status='unpaid' AND due_date<%(d)s) AS overdue_n,
                            (SELECT COALESCE(SUM(amount),0) FROM invoice_payments WHERE tenant_id=%(t)s AND paid_on>=%(m)s) AS received
                     FROM invoices WHERE tenant_id=%(t)s""", {"t": g.tenant_id, "d": today(), "m": today().replace(day=1)})
        r = row(c.fetchone()); conn.close(); return jsonify(r)

    @app.route("/api/invoices", methods=["GET"])
    @office
    def invoices_list():
        conn = get_db(); c = conn.cursor()
        q = """SELECT i.id,i.company_id,i.number,i.invoice_date,i.due_date,i.total,i.received,i.tds,i.status,i.emailed_at, co.name AS company_name, co.email AS company_email
               FROM invoices i LEFT JOIN companies co ON co.id=i.company_id WHERE i.tenant_id=%s"""; p = [g.tenant_id]
        if request.args.get("status"): q += " AND i.status=%s"; p.append(request.args["status"])
        if request.args.get("company_id"): q += " AND i.company_id=%s"; p.append(request.args["company_id"])
        c.execute(q + " ORDER BY i.invoice_date DESC, i.number DESC", p); r = rows(c.fetchall()); conn.close(); return jsonify(r)

    @app.route("/api/invoices", methods=["POST"])
    @office
    def invoices_add():
        if need_tenant(): return need_tenant()
        d = request.get_json(silent=True) or {}; ids = [str(x) for x in d.get("fee_ids") or []][:100]
        if not ids: raise ValueError("Choose at least one fee")
        on = pd(d.get("invoice_date")) or today(); conn = get_db(); c = conn.cursor()
        c.execute("SELECT pg_advisory_xact_lock(hashtext(%s))", ("inv" + g.tenant_id,))      # one invoice number at a time
        c.execute("SELECT * FROM fee_items WHERE id = ANY(%s) AND tenant_id=%s AND status='unbilled' ORDER BY work_date, created_at FOR UPDATE", (ids, g.tenant_id)); items = rows(c.fetchall())
        if len(items) != len(set(ids)): conn.rollback(); conn.close(); return jsonify({"error": "Some of these fees are already billed. Refresh and try again"}), 409
        if len({x["company_id"] for x in items}) != 1: raise ValueError("Choose fees of one company only")
        c.execute("SELECT * FROM companies WHERE id=%s AND tenant_id=%s", (items[0]["company_id"], g.tenant_id)); co = row(c.fetchone()); st = settings(c, g.tenant_id); firm = st["firm"]
        fee, gov = sum(Decimal(str(x["fee"])) for x in items), sum(Decimal(str(x["govt_fee"])) for x in items)
        kind = d.get("tax_type") if d.get("tax_type") in ("cgst", "igst", "none") else tax_kind(firm, co)
        if not firm.get("gstin"): kind = "none"
        rate = Decimal(str(firm["gst_rate"])) if kind != "none" else Decimal(0)
        tax = (fee * rate / 100).quantize(Decimal("0.01"), ROUND_HALF_UP)
        y = on.year if on.month >= 4 else on.year - 1; pre = f"{firm['prefix']}/{y % 100:02d}-{(y + 1) % 100:02d}/"
        c.execute("SELECT number FROM invoices WHERE tenant_id=%s AND number LIKE %s", (g.tenant_id, pre.replace("_", r"\_") + "%"))
        n = max([int(x["number"].rsplit("/", 1)[1]) for x in rows(c.fetchall()) if x["number"].rsplit("/", 1)[1].isdigit()] or [0]) + 1
        iid, number = str(uuid.uuid4()), f"{pre}{n:03d}"
        c.execute("""INSERT INTO invoices (id,tenant_id,company_id,number,invoice_date,due_date,tax_type,tax_rate,fee_total,govt_total,tax_total,total,lines,firm,client,notes,created_by)
                     VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
                  (iid, g.tenant_id, co["id"], number, on, on + timedelta(days=int(firm["pay_days"])), kind, rate, fee, gov, tax, fee + gov + tax,
                   json.dumps([{"description": x["description"], "fee": x["fee"], "govt_fee": x["govt_fee"]} for x in items]), json.dumps(firm),
                   json.dumps({"name": co["name"], "address": co.get("registered_office"), "gstin": co.get("gstin"), "cin": co.get("cin")}), str(d.get("notes") or "").strip()[:1000], g.user_id))
        c.execute("UPDATE fee_items SET status='billed', invoice_id=%s WHERE id = ANY(%s)", (iid, ids)); conn.commit(); conn.close()
        return jsonify({"id": iid, "number": number, "total": float(fee + gov + tax)}), 201

    def _invoice(c, iid, lock=False):
        c.execute("SELECT * FROM invoices WHERE id=%s AND tenant_id=%s" + (" FOR UPDATE" if lock else ""), (iid, g.tenant_id)); return row(c.fetchone())

    @app.route("/api/invoices/<iid>/pdf")
    @office
    def invoices_pdf(iid):
        conn = get_db(); inv = _invoice(conn.cursor(), iid); conn.close()
        if not inv: return jsonify({"error": "Invoice not found"}), 404
        return send_file(io.BytesIO(invoice_pdf(inv)), mimetype="application/pdf", as_attachment=True, download_name=f"Invoice {inv['number'].replace('/', '-')}.pdf")

    @app.route("/api/invoices/<iid>/email", methods=["POST"])
    @office
    def invoices_email(iid):
        conn = get_db(); c = conn.cursor(); inv = _invoice(c, iid)
        if not inv: return jsonify({"error": "Invoice not found"}), 404
        if inv["status"] == "cancelled": return jsonify({"error": "This invoice is cancelled"}), 400
        cfg, firm = mail_config(c, g.tenant_id), settings(c, g.tenant_id)["firm"]
        if not cfg: return jsonify({"error": "Set up the mailbox in Settings first"}), 400
        c.execute("SELECT name, email FROM companies WHERE id=%s", (inv["company_id"],)); co = row(c.fetchone()) or {}
        to = str((request.get_json(silent=True) or {}).get("to") or co.get("email") or ""); bal = float(inv["total"]) - float(inv["received"] or 0) - float(inv["tds"] or 0)
        h, t = layout(f"Invoice {inv['number']}", [f"Please find attached our invoice for {co.get('name')}.", f"Amount to pay: Rs. {money(bal)}. Please pay by {dmy(inv['due_date'])}."], [], None,
                      (("Payment details\n" + firm["bank"] + "\n\n") if firm.get("bank") else "") + "Regards,\n" + "\n".join(x for x in (firm["name"], firm["phone"]) if x))
        try: deliver(cfg, to, f"Invoice {inv['number']} from {firm['name']}", h, t, [(f"Invoice_{inv['number'].replace('/', '-')}.pdf", invoice_pdf(inv))], firm["email"], cfg.get("from_name") or firm["name"])
        except ValueError as e: return jsonify({"error": str(e)}), 400
        c.execute("UPDATE invoices SET emailed_at=NOW() WHERE id=%s", (iid,)); conn.commit(); conn.close(); return jsonify({"success": True, "to": to})

    @app.route("/api/invoices/<iid>/payments", methods=["POST"])
    @office
    def invoices_pay(iid):
        d = request.get_json(silent=True) or {}; amt, tds, on = _num(d.get("amount")), _num(d.get("tds"), "TDS amount"), pd(d.get("paid_on")) or today()
        if not amt and not tds: raise ValueError("Enter the amount received")
        if on > today(): raise ValueError("Enter a payment date that is not in the future")
        conn = get_db(); c = conn.cursor(); inv = _invoice(c, iid, True)
        if not inv: return jsonify({"error": "Invoice not found"}), 404
        if inv["status"] != "unpaid": return jsonify({"error": "This invoice is not open for payment"}), 400
        left = Decimal(str(inv["total"])) - Decimal(str(inv["received"] or 0)) - Decimal(str(inv["tds"] or 0)) - amt - tds
        if left < 0: return jsonify({"error": f"This is Rs. {money(-left)} more than the balance"}), 400
        c.execute("INSERT INTO invoice_payments (id,tenant_id,invoice_id,paid_on,amount,tds,mode,reference,created_by) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                  (str(uuid.uuid4()), g.tenant_id, iid, on, amt, tds, str(d.get("mode") or "")[:30], str(d.get("reference") or "")[:80], g.user_id))
        c.execute("UPDATE invoices SET received=COALESCE(received,0)+%s, tds=COALESCE(tds,0)+%s, status=%s WHERE id=%s", (amt, tds, "paid" if left == 0 else "unpaid", iid)); conn.commit(); conn.close()
        return jsonify({"success": True, "balance": float(left)})

    @app.route("/api/invoices/<iid>/cancel", methods=["POST"])
    @owner
    def invoices_cancel(iid):
        conn = get_db(); c = conn.cursor(); inv = _invoice(c, iid, True)
        if not inv: return jsonify({"error": "Invoice not found"}), 404
        if inv["status"] == "cancelled" or float(inv["received"] or 0) or float(inv["tds"] or 0): return jsonify({"error": "An invoice with a payment cannot be cancelled"}), 400
        c.execute("UPDATE invoices SET status='cancelled' WHERE id=%s", (iid,)); c.execute("UPDATE fee_items SET status='unbilled', invoice_id=NULL WHERE invoice_id=%s AND tenant_id=%s", (iid, g.tenant_id))
        conn.commit(); conn.close(); return jsonify({"success": True})

    # website enquiries
    @app.route("/api/public/enquiry", methods=["POST"])
    def enquiry():
        d = request.get_json(silent=True) or {}
        if d.get("website"): return jsonify({"success": True})        # hidden field that only robots fill in
        v = {k: str(d.get(k) or "").strip()[:n] for k, n in (("name", 120), ("email", 160), ("phone", 40), ("company", 160), ("subject", 120), ("message", 4000))}
        if not v["name"] or not v["message"]: raise ValueError("Enter your name and a message")
        if not EMAIL_RE.match(v["email"]): raise ValueError("Enter a valid email address")
        if not _rate_limit("enq:" + str(client_ip()), 5, 3600) or not _rate_limit("enq:all", 60, 3600): return jsonify({"error": "Too many enquiries from this connection. Please call us instead"}), 429
        i = str(uuid.uuid4()); conn = get_db(); c = conn.cursor()
        c.execute("INSERT INTO enquiries (id,name,email,phone,company,subject,message) VALUES (%s,%s,%s,%s,%s,%s,%s)", (i, *[v[k] for k in ("name", "email", "phone", "company", "subject", "message")]))
        cfg = mail_config(c, HOME_TENANT, True); to = settings(c, HOME_TENANT)["firm"]["email"] or "info@taxlyindia.com"; conn.commit(); conn.close()

        def notify():
            try:
                h, t = layout("New enquiry from the website", [v["message"]], [("Contact", [(v["name"], " ".join(x for x in (v["email"], v["phone"], v["company"]) if x), v["subject"] or "Enquiry", BLUE)])], ("Open TaxlyCMS", SITE))
                deliver(cfg, to, f"Website enquiry: {v['name']}", h, t, reply_to=v["email"])
                cn = get_db(); cn.cursor().execute("UPDATE enquiries SET emailed=1 WHERE id=%s", (i,)); cn.commit(); cn.close()
            except Exception as e: log.warning("enquiry mail: %s", e)
        if cfg: threading.Thread(target=notify, daemon=True).start()
        return jsonify({"success": True})

    def _may_read_enquiries():
        return g.is_platform_admin or (g.role == "superadmin" and g.tenant_id == HOME_TENANT)

    @app.route("/api/enquiries")
    @login_required
    def enquiries_list():
        if not _may_read_enquiries(): return jsonify({"error": "Access denied"}), 403
        conn = get_db(); c = conn.cursor(); c.execute("SELECT * FROM enquiries ORDER BY created_at DESC LIMIT 500"); r = rows(c.fetchall()); conn.close(); return jsonify(r)

    @app.route("/api/enquiries/<qid>", methods=["PUT"])
    @login_required
    def enquiries_change(qid):
        if not _may_read_enquiries(): return jsonify({"error": "Access denied"}), 403
        s = (request.get_json(silent=True) or {}).get("status")
        if s not in ("new", "contacted", "closed"): raise ValueError("Choose a status")
        conn = get_db(); c = conn.cursor(); c.execute("UPDATE enquiries SET status=%s WHERE id=%s", (s, qid)); conn.commit(); conn.close(); return jsonify({"success": True})

    @app.after_request
    def _meeting_changed(resp):
        """A new, moved or held AGM changes the dates that are counted from it."""
        try:
            if request.method in ("POST", "PUT", "DELETE") and resp.status_code < 300 and getattr(g, "tenant_id", None) and \
                    (request.path.startswith("/api/meetings") or request.path.startswith("/api/compliance-calendar") or re.match(r"^/api/companies/[^/]+$", request.path)):
                conn = get_db(); c = conn.cursor(); refresh_due_dates(c, g.tenant_id); conn.commit(); conn.close()
        except Exception as e: log.warning("due dates: %s", e)
        return resp

    try:
        ensure_tables(); conn = get_db(); c = conn.cursor(); refresh_due_dates(c); conn.commit(); conn.close()
    except Exception as e:
        log.error("practice tables: %s", e)
    os.register_at_fork(after_in_child=start_worker)

    @app.before_request
    def _jobs_alive():
        start_worker()


def tax_kind(firm, co):
    """CGST and SGST inside the firm's own state, IGST elsewhere."""
    mine = (firm.get("gstin") or "")[:2]
    if not mine: return "none"
    theirs = (co.get("gstin") or "")[:2]
    if not theirs:
        codes = {"JK": "01", "HP": "02", "PB": "03", "CH": "04", "UR": "05", "UT": "05", "HR": "06", "DL": "07", "RJ": "08", "UP": "09", "BR": "10", "SK": "11", "AR": "12", "NL": "13", "MN": "14", "MZ": "15", "TR": "16",
                 "ML": "17", "AS": "18", "WB": "19", "JH": "20", "OR": "21", "CT": "22", "CG": "22", "MP": "23", "GJ": "24", "DN": "26", "MH": "27", "KA": "29", "GA": "30", "KL": "32", "TN": "33", "PY": "34", "AN": "35", "TG": "36", "TS": "36", "AP": "37"}
        cin = co.get("cin") or ""; theirs = codes.get(cin[6:8].upper(), mine)
    return "cgst" if theirs == mine else "igst"
