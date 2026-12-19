"""portal.py: client portal. A private link shows a client the sections that the firm chose, lets them download
shared files, upload requested documents and write to the firm. Nothing internal (tasks, notes, drafts) is shown."""
import hmac, html, io, json, logging, re, secrets, threading, uuid
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from flask import request, jsonify, g, send_file, redirect, make_response
from itsdangerous import URLSafeTimedSerializer, BadData
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from werkzeug.exceptions import RequestEntityTooLarge
from database import get_db, row, rows
from auth import login_required, require_role, client_ip, _rate_limit
import practice
from practice import pd, dmy, money, today, EMAIL_RE, IST

log = logging.getLogger("portal")
SECTIONS = {"filings": "Filings", "requests": "Documents we need from you", "documents": "Shared documents", "messages": "Messages", "report": "Status report", "meetings": "Meetings",
            "directors": "Directors", "shareholders": "Shareholders", "auditors": "Auditor", "dsc": "Digital signatures", "invoices": "Invoices"}
OLD = {"documents_only": ["documents"], "compliance_view": ["filings", "meetings"], "full_readonly": ["filings", "documents", "meetings", "directors", "shareholders", "auditors", "dsc"], "custom": ["documents"]}
TYPES = {".pdf", ".jpg", ".jpeg", ".png", ".doc", ".docx", ".xls", ".xlsx", ".csv", ".zip"}
MAX_MB = 15


def ensure_tables():
    conn = get_db(); c = conn.cursor(); c.execute("SELECT pg_advisory_xact_lock(771203)")
    for q in ("ALTER TABLE portal_links ADD COLUMN IF NOT EXISTS sections TEXT", "ALTER TABLE portal_links ADD COLUMN IF NOT EXISTS password_hash TEXT", "ALTER TABLE portal_links ADD COLUMN IF NOT EXISTS email TEXT",
              "ALTER TABLE portal_links ADD COLUMN IF NOT EXISTS last_accessed TIMESTAMPTZ", "ALTER TABLE portal_links ADD COLUMN IF NOT EXISTS emailed_at TIMESTAMPTZ",
              """CREATE TABLE IF NOT EXISTS portal_requests (id TEXT PRIMARY KEY, tenant_id TEXT NOT NULL, company_id TEXT NOT NULL, title TEXT, note TEXT, due_date DATE, status TEXT DEFAULT 'open',
                 reply TEXT, created_by TEXT, created_at TIMESTAMPTZ DEFAULT NOW())""",
              """CREATE TABLE IF NOT EXISTS portal_files (id TEXT PRIMARY KEY, tenant_id TEXT NOT NULL, company_id TEXT NOT NULL, request_id TEXT, link_id TEXT, direction TEXT, title TEXT, stored TEXT, original_name TEXT,
                 size INTEGER, by_name TEXT, seen INTEGER DEFAULT 0, created_at TIMESTAMPTZ DEFAULT NOW())""",
              """CREATE TABLE IF NOT EXISTS portal_messages (id TEXT PRIMARY KEY, tenant_id TEXT NOT NULL, company_id TEXT NOT NULL, link_id TEXT NOT NULL, sender TEXT, author TEXT, body TEXT, seen INTEGER DEFAULT 0, created_at TIMESTAMPTZ DEFAULT NOW())""",
              "CREATE TABLE IF NOT EXISTS portal_visits (id TEXT PRIMARY KEY, link_id TEXT NOT NULL, action TEXT, ip TEXT, created_at TIMESTAMPTZ DEFAULT NOW())",
              "CREATE INDEX IF NOT EXISTS idx_pf ON portal_files (company_id, direction)", "CREATE INDEX IF NOT EXISTS idx_pv ON portal_visits (link_id, created_at)", "CREATE INDEX IF NOT EXISTS idx_pm ON portal_messages (link_id, created_at)"):
        c.execute(q)
    conn.commit(); conn.close()


def sections_of(l):
    try: s = json.loads(l.get("sections") or "null")
    except ValueError: s = None
    return [k for k in SECTIONS if k in (s if isinstance(s, list) else OLD.get(l.get("access_level"), ["documents"]))]


def expired(l):
    e = l.get("expires_at")
    if not e: return False
    try: d = datetime.fromisoformat(str(e).replace("Z", "+00:00"))
    except ValueError: return True
    return (d if d.tzinfo else d.replace(tzinfo=timezone.utc)) < datetime.now(timezone.utc)


def stamp(v):
    try:
        d = datetime.fromisoformat(str(v).replace("Z", "+00:00")); d = d if d.tzinfo else d.replace(tzinfo=timezone.utc)
        return d.astimezone(IST).strftime("%d %b %Y, %I:%M %p")
    except ValueError: return ""


def size(n):
    n = n or 0; return f"{n / 1048576:.1f} MB" if n >= 1048576 else f"{max(1, n // 1024)} KB"


# ─── The page that clients see ────────────────────────────────────────────────
CSS = """
:root{--ink:#071434;--blue:#1f52d1;--text:#101a30;--mid:#43506a;--soft:#5f6c84;--line:#dfe4ec;--bg:#f4f6fa}
*{box-sizing:border-box;margin:0}body{font-family:'Anek Latin',system-ui,sans-serif;font-size:16px;line-height:1.5;color:var(--text);background:var(--bg)}
a{color:var(--blue)}:focus-visible{outline:2px solid var(--blue);outline-offset:2px}.w{max-width:960px;margin:auto;padding:0 20px}
header{background:var(--ink);color:#fff;padding:22px 0 26px}header .w{display:flex;justify-content:space-between;gap:20px;align-items:flex-start;flex-wrap:wrap}header img{max-height:46px;max-width:190px;background:#fff;padding:5px;border-radius:5px;display:block;margin-bottom:14px}
header h1{font-size:28px;font-weight:620;line-height:1.2;letter-spacing:-.01em}header p{color:rgba(255,255,255,.75)}header .f{font-weight:600;color:#fff;margin-bottom:12px}
nav{background:#fff;border-bottom:1px solid var(--line);position:sticky;top:0;z-index:2}nav .w{display:flex;gap:22px;overflow-x:auto;scrollbar-width:none}nav a{padding:13px 0;color:var(--mid);text-decoration:none;white-space:nowrap}nav a:hover{color:var(--text)}
section{background:#fff;border:1px solid var(--line);border-radius:10px;margin:18px 0;scroll-margin-top:62px;overflow:hidden}h2{font-size:19px;font-weight:620;padding:16px 20px 12px}
.sum{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));margin:18px 0;background:#fff;border:1px solid var(--line);border-radius:10px;overflow:hidden}.sum div{padding:15px 20px;border-left:1px solid var(--line);margin-left:-1px;color:var(--mid)}.sum b{display:block;font-size:26px;font-weight:620;color:var(--text);line-height:1.25}
.r{display:flex;justify-content:space-between;gap:16px;padding:13px 20px;border-top:1px solid var(--line);align-items:flex-start}.r>div{min-width:0}.r small,.n{display:block;color:var(--soft);font-size:14.5px}.r .e{text-align:right;white-space:nowrap;flex:none}
.late{color:#b3261e!important;font-weight:600}.ok{color:#11734b!important;font-weight:600}.soon{color:#8a5000!important;font-weight:600}.n{padding:4px 20px 18px}
.b,button{display:inline-block;font:600 15px 'Anek Latin',system-ui,sans-serif;padding:9px 15px;border-radius:7px;border:1px solid #c6cedb;background:#fff;color:var(--text);text-decoration:none;cursor:pointer}button.p{background:var(--blue);border-color:var(--blue);color:#fff}
form.u{margin-top:10px;display:flex;gap:8px;flex-wrap:wrap;align-items:center}input,textarea{font:16px 'Anek Latin',system-ui,sans-serif;border:1px solid #c6cedb;border-radius:7px;padding:9px 11px;max-width:100%;color:var(--text);background:#fff}textarea{width:100%;min-height:90px;display:block;margin:6px 0 10px}label{font-weight:550}
.m{padding:11px 20px;border-top:1px solid var(--line);white-space:pre-line;overflow-wrap:anywhere}.m small{display:block;color:var(--soft)}.msg{margin:18px 0 0;padding:12px 18px;border-radius:8px;background:#e9f4ee;color:#0d5a3b;font-weight:550}.msg.x{background:#fbeceb;color:#8f1d17}
footer{color:var(--soft);font-size:14.5px;padding:6px 0 40px}.card{max-width:430px;margin:12vh auto;background:#fff;border:1px solid var(--line);border-radius:12px;padding:30px}.card h1{font-size:23px;font-weight:620;margin-bottom:8px}.card p{color:var(--mid);margin-bottom:16px}.card input{width:100%;margin:6px 0 14px}.card button{width:100%}
@media(max-width:600px){header h1{font-size:23px}.r{flex-direction:column;gap:6px}.r .e{text-align:left;white-space:normal}.r>div{width:100%}form.u input{width:100%}.card{margin:8vh 16px}}
"""
e = lambda v: html.escape(str(v if v not in (None, "") else "-"))


def page(title, body, code=200):
    r = make_response(f"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex,nofollow"><title>{e(title)}</title>
<link href="https://fonts.googleapis.com/css2?family=Anek+Latin:wght@400..700&display=swap" rel="stylesheet"><style>{CSS}</style></head><body>{body}</body></html>""", code)
    r.headers.update({"Cache-Control": "no-store", "Referrer-Policy": "no-referrer", "X-Robots-Tag": "noindex, nofollow", "X-Frame-Options": "DENY",
                      "Content-Security-Policy": "default-src 'none'; style-src 'unsafe-inline' https://fonts.googleapis.com; font-src https://fonts.gstatic.com; img-src data:; form-action 'self'; base-uri 'none'; frame-ancestors 'none'"})
    return r


def notice(title, text, code):
    return page(title, f"<main class='card'><h1>{e(title)}</h1><p style='margin:0'>{e(text)}</p></main>", code)


def register(app):
    office = require_role("superadmin", "manager"); store = practice.DATA / "portal"
    try: ensure_tables()
    except Exception as ex: log.error("portal tables: %s", ex)
    signer = lambda: URLSafeTimedSerializer(app.secret_key or app.config.get("SECRET_KEY") or _key(), salt="portal")

    def _key():
        f = practice.DATA / "portal.key"
        if not f.exists():
            practice.DATA.mkdir(parents=True, exist_ok=True)
            try:
                with open(f, "x") as h: h.write(secrets.token_hex(32))
                f.chmod(0o600)
            except FileExistsError: pass
        return f.read_text().strip()

    def visit(c, l, action):
        c.execute("INSERT INTO portal_visits (id,link_id,action,ip) VALUES (%s,%s,%s,%s)", (str(uuid.uuid4()), l["id"], action[:200], str(client_ip())[:60]))

    def keep(c, tid, cid, direction, f, title="", request_id=None, link_id=None, by=""):
        ext = Path(f.filename or "").suffix.lower()
        if ext not in TYPES: raise ValueError("Choose a PDF, image, Word, Excel or ZIP file")
        raw = f.read(MAX_MB * 1048576 + 1)
        if not raw: raise ValueError("Choose a file that is not empty")
        if len(raw) > MAX_MB * 1048576: raise ValueError(f"Choose a file smaller than {MAX_MB} MB")
        i = str(uuid.uuid4()); store.mkdir(parents=True, exist_ok=True); (store / (i + ext)).write_bytes(raw); name = secure_filename(f.filename) or "file" + ext
        c.execute("INSERT INTO portal_files (id,tenant_id,company_id,request_id,link_id,direction,title,stored,original_name,size,by_name,seen) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                  (i, tid, cid, request_id, link_id, direction, (title or Path(name).stem)[:160], i + ext, name[:160], len(raw), by[:120], 1 if direction == "to_client" else 0)); return name

    def send(f): return send_file(str(store / f["stored"]), as_attachment=True, download_name=f["original_name"], mimetype="application/octet-stream")

    def tell_firm(l, subject, text):
        """Emails the person who made the link, in the background."""
        def go():
            try:
                cn = get_db(); c = cn.cursor(); cfg = practice.mail_config(c, l["tenant_id"]); c.execute("SELECT email FROM users WHERE id=%s AND is_active=1", (l["created_by"],)); u = row(c.fetchone()); firm = practice.settings(c, l["tenant_id"])["firm"]; cn.close()
                if not cfg: return
                h, t = practice.layout(subject, text, [], ("Open TaxlyCMS", practice.SITE)); to = (u or {}).get("email") or ""
                practice.deliver(cfg, firm["email"] if to.lower().endswith(practice.PLACEHOLDER_DOMAINS) or not to else to, subject, h, t, reply_to=l.get("email"))
            except Exception as ex: log.warning("portal notice: %s", ex)
        threading.Thread(target=go, daemon=True).start()

    # ── open a link ──
    def load(token, write=False):
        """Returns (connection, cursor, link, company) or a page to show instead."""
        if not _rate_limit("ptl:" + str(client_ip()), 120, 60): return notice("Please wait", "Too many requests. Try again in a minute.", 429)
        cn = get_db(); c = cn.cursor(); c.execute("SELECT * FROM portal_links WHERE token=%s", (token,)); l = row(c.fetchone())
        if not l or not l["active"]:
            if not _rate_limit("ptlbad:" + str(client_ip()), 20, 600): return notice("Please wait", "Too many attempts. Try again later.", 429)
            return notice("This link does not work", "It may have been switched off or copied incompletely. Please ask your company secretary for a new link.", 404)
        if expired(l): return notice("This link has expired", "Please ask your company secretary for a new link.", 410)
        c.execute("SELECT * FROM companies WHERE id=%s AND tenant_id=%s", (l["company_id"], l["tenant_id"])); co = row(c.fetchone())
        if not co: return notice("This link does not work", "Please ask your company secretary for a new link.", 404)
        if l.get("password_hash"):
            try: ok = hmac.compare_digest(signer().loads(request.cookies.get("ptl_" + l["id"][:8], ""), max_age=43200), l["id"] + l["password_hash"][-12:])
            except (BadData, TypeError): ok = False
            if not ok: return ask(token, co, "" if not write else "Enter the password again.")
        return cn, c, l, co

    def ask(token, co, err=""):
        return page("Client portal", f"<main class='card'><h1>{e(co['name'])}</h1><p>This page is protected. Enter the password that your company secretary gave you.</p>" + (f"<p class='late'>{e(err)}</p>" if err else "")
                    + f"<form method='post' action='/portal/{e(token)}/open'><label for='p'>Password</label><input id='p' name='password' type='password' required autofocus autocomplete='current-password'><button class='p'>Open</button></form></main>", 401 if err else 200)

    def back(token, note="", at="", bad=False):
        r = redirect(f"/portal/{token}" + (f"#{at}" if at else ""), 303)
        if note: r.set_cookie("ptl_note", signer().dumps([note, bad]), max_age=30, httponly=True, samesite="Lax", path="/portal", secure=https())
        return r

    https = lambda: request.is_secure or request.headers.get("X-Forwarded-Proto") == "https"

    @app.route("/portal/<token>/open", methods=["POST"])
    def portal_open(token):
        cn = get_db(); c = cn.cursor(); c.execute("SELECT * FROM portal_links WHERE token=%s AND active=1", (token,)); l = row(c.fetchone())
        if not l or expired(l) or not l.get("password_hash"): return back(token)
        c.execute("SELECT name FROM companies WHERE id=%s", (l["company_id"],)); co = row(c.fetchone()) or {"name": ""}
        if not _rate_limit(f"ptlpw:{l['id']}", 8, 600): return notice("Please wait", "Too many wrong passwords. Try again in 10 minutes.", 429)
        if not check_password_hash(l["password_hash"], (request.form.get("password") or "")[:200]):
            visit(c, l, "Wrong password"); cn.commit(); cn.close(); return ask(token, co, "The password is not correct.")
        cn.close(); r = back(token); r.set_cookie("ptl_" + l["id"][:8], signer().dumps(l["id"] + l["password_hash"][-12:]), max_age=43200, httponly=True, samesite="Lax", secure=https(), path="/portal/" + token); return r

    @app.route("/portal/<token>")
    def portal_view(token):
        x = load(token)
        if not isinstance(x, tuple): return x
        cn, c, l, co = x; S = sections_of(l); st = practice.settings(c, l["tenant_id"]); firm = st["firm"]; t = today(); cid = co["id"]; P = f"/portal/{e(token)}"; body = {}; cards = []
        one = lambda q, *a: (c.execute(q, a), rows(c.fetchall()))[1]
        line = lambda a, b="", r="", cls="": f"<div class='r'><div>{a}" + (f"<small>{b}</small>" if b else "") + f"</div><div class='e {cls}'>{r}</div></div>"
        if "filings" in S:
            f = practice.enrich(c, one("SELECT * FROM compliance_calendar WHERE company_id=%s AND COALESCE(status,'pending')<>'na' ORDER BY due_date", cid), l["tenant_id"])
            late = [i for i in f if i["status"] != "filed" and pd(i["due_date"]) < t]; nxt = [i for i in f if i["status"] != "filed" and t <= pd(i["due_date"]) <= t + timedelta(days=200)]
            done = sorted((i for i in f if i["status"] == "filed" and (pd(i.get("filed_date")) or pd(i["due_date"])) >= t - timedelta(days=400)), key=lambda i: str(i.get("filed_date")), reverse=True)
            nm = lambda i: f"<b>{e(i['form_code'])}</b>" + (f" {e(i['form_name'])}" if i.get('form_name') and i['form_name'] != i['form_code'] else ''); fy = lambda i: f"FY {e(i['financial_year'])}" if i.get("financial_year") else ""
            rowsf = [line(nm(i), fy(i), "Overdue since " + dmy(i["due_date"]), "late") for i in late] + [line(nm(i), fy(i), "Due " + dmy(i["due_date"]), "soon" if (pd(i["due_date"]) - t).days <= 15 else "") for i in nxt]
            rowsf += [line(nm(i), fy(i) + (f", SRN {e(i['srn'])}" if i.get("srn") else ""), f"<span class='ok'>Filed {dmy(i.get('filed_date') or i['due_date'])}</span>" + (f"<br><a href='{P}/proof/{i['id']}'>Download proof</a>" if i.get("proof_files") else "")) for i in done[:25]]
            body["filings"] = "".join(rowsf) or "<p class='n'>No filings are due in the next few months.</p>"
            cards += [(len(late), "overdue filings", "late" if late else ""), (len(nxt), "filings coming up", ""), (len(done), "filed in the last year", "")]
        if "requests" in S:
            q = one("SELECT * FROM portal_requests WHERE company_id=%s AND (status<>'done' OR created_at > NOW() - INTERVAL '60 days') ORDER BY CASE status WHEN 'open' THEN 0 WHEN 'received' THEN 1 ELSE 2 END, due_date NULLS LAST, created_at", cid)
            up = {}
            for i in one("SELECT * FROM portal_files WHERE company_id=%s AND direction='from_client' AND request_id IS NOT NULL ORDER BY created_at", cid): up.setdefault(i["request_id"], []).append(i)
            out = ""
            for i in q:
                sent = "".join(f"<small>Received: {e(u['original_name'])}, {stamp(u['created_at'])}</small>" for u in up.get(i["id"], [])); due = pd(i.get("due_date"))
                state = {"open": ("Needed" + (f" by {dmy(due)}" if due else ""), "late" if due and due < t else "soon"), "received": ("Received, being checked", ""), "done": ("Complete", "ok")}[i["status"]]
                form = "" if i["status"] == "done" else f"<form class='u' method='post' enctype='multipart/form-data' action='{P}/upload'><input type='hidden' name='request' value='{i['id']}'><input type='file' name='file' multiple required aria-label='Files for {e(i['title'])}'><button class='p'>Send</button></form>"
                out += line(f"<b>{e(i['title'])}</b>", (e(i["note"]) if i.get("note") else "") + (f"<span class='late' style='display:block'>{e(i['reply'])}</span>" if i.get("reply") and i["status"] == "open" else ""), state[0], state[1]).replace("</div><div class='e", sent + form + "</div><div class='e", 1)
            n = sum(i["status"] == "open" for i in q); cards.insert(0, (n, "documents needed from you", "soon" if n else ""))
            body["requests"] = (out or "<p class='n'>Nothing is needed from you at the moment.</p>") + f"<div class='r'><div><b>Send something else</b><small>PDF, image, Word, Excel or ZIP, up to {MAX_MB} MB each and 30 MB at a time</small><form class='u' method='post' enctype='multipart/form-data' action='{P}/upload'><input name='title' maxlength='120' placeholder='What is it?' aria-label='What is it?' required><input type='file' name='file' multiple required aria-label='Files'><button>Send</button></form></div></div>"
        if "documents" in S:
            d = one("SELECT * FROM portal_files WHERE company_id=%s AND direction='to_client' ORDER BY created_at DESC LIMIT 100", cid)
            body["documents"] = "".join(line(f"<b>{e(i['title'])}</b>", f"{e(i['original_name'])}, {size(i['size'])}, shared {dmy(i['created_at'])}", f"<a class='b' href='{P}/file/{i['id']}'>Download</a>") for i in d) or "<p class='n'>No documents have been shared yet.</p>"
        if "report" in S: body["report"] = line("<b>Compliance status report</b>", f"One page, as on {dmy(t)}", f"<a class='b' href='{P}/report'>Download PDF</a>")
        if "meetings" in S:
            m = one("SELECT * FROM meetings WHERE company_id=%s AND COALESCE(status,'')<>'cancelled' AND meeting_date >= %s ORDER BY meeting_date DESC LIMIT 20", cid, t - timedelta(days=400))
            body["meetings"] = "".join(line(f"<b>{e(i['meeting_type'])}</b>", e(i.get("venue")) if i.get("venue") else "", dmy(i["meeting_date"]) + (f", {e(str(i['meeting_time'])[:5])}" if i.get("meeting_time") else "") + ("<br>Held" if i["status"] in ("held", "completed") else "<br>Planned" if pd(i["meeting_date"]) >= t else "")) for i in m) or "<p class='n'>No meetings in the last year.</p>"
        if "directors" in S:
            m = one("SELECT d.name, d.din, d.designation, MAX(k.next_due_date) AS kyc FROM directors d LEFT JOIN director_kyc k ON k.director_id=d.id WHERE d.company_id=%s AND d.is_active=1 GROUP BY d.id, d.name, d.din, d.designation ORDER BY d.name", cid)
            body["directors"] = "".join(line(f"<b>{e(i['name'])}</b>", f"{e(i['designation'])}, DIN {e(i['din'])}", ("KYC due " + dmy(i["kyc"])) if pd(i["kyc"]) else "", "late" if pd(i["kyc"]) and pd(i["kyc"]) < t else "") for i in m) or "<p class='n'>No directors recorded.</p>"
        if "shareholders" in S:
            m = one("SELECT name, share_class, shares_held, face_value, folio_no FROM shareholders WHERE company_id=%s AND is_active=1 ORDER BY shares_held DESC NULLS LAST", cid); tot = sum((i["shares_held"] or 0) * float(i["face_value"] or 0) for i in m)
            body["shareholders"] = "".join(line(f"<b>{e(i['name'])}</b>", f"{e(i['share_class'] or 'Equity')}, folio {e(i['folio_no'])}", f"{money(i['shares_held'] or 0)} shares" + (f"<br>{(i['shares_held'] or 0) * float(i['face_value'] or 0) / tot * 100:.2f}%" if tot else "")) for i in m) or "<p class='n'>No shareholders recorded.</p>"
        if "auditors" in S:
            m = one("SELECT name, firm_name, frn, end_date FROM auditors WHERE company_id=%s AND is_active=1 LIMIT 3", cid); body["auditors"] = "".join(line(f"<b>{e(i['firm_name'] or i['name'])}</b>", f"{e(i['name'])}, FRN {e(i['frn'])}", "Until " + dmy(i["end_date"]) if pd(i["end_date"]) else "") for i in m) or "<p class='n'>No auditor recorded.</p>"
        if "dsc" in S:
            m = one("SELECT holder_name, valid_to FROM dsc_records WHERE company_id=%s AND is_active=1 ORDER BY valid_to", cid); body["dsc"] = "".join(line(f"<b>{e(i['holder_name'])}</b>", "", ("Expired " if pd(i["valid_to"]) and pd(i["valid_to"]) < t else "Valid to ") + dmy(i["valid_to"]), "late" if pd(i["valid_to"]) and pd(i["valid_to"]) < t else "") for i in m) or "<p class='n'>No digital signatures recorded.</p>"
        if "invoices" in S:
            m = one("SELECT * FROM invoices WHERE company_id=%s AND status<>'cancelled' ORDER BY invoice_date DESC LIMIT 40", cid); bal = lambda i: float(i["total"]) - float(i["received"] or 0) - float(i["tds"] or 0)
            body["invoices"] = "".join(line(f"<b>{e(i['number'])}</b>", f"{dmy(i['invoice_date'])}, Rs. {money(i['total'])}", ("<span class='ok'>Paid</span>" if i["status"] == "paid" else f"<span class='{'late' if pd(i['due_date']) < t else ''}'>Rs. {money(bal(i))} due {dmy(i['due_date'])}</span>") + f"<br><a href='{P}/invoice/{i['id']}'>Download</a>") for i in m) or "<p class='n'>No invoices.</p>"
        if "messages" in S:
            m = one("SELECT * FROM (SELECT * FROM portal_messages WHERE link_id=%s ORDER BY created_at DESC LIMIT 60) q ORDER BY created_at", l["id"])
            body["messages"] = "".join(f"<div class='m'><b>{'You' if i['sender'] == 'client' else e(i['author'] or firm['name'])}</b><small>{stamp(i['created_at'])}</small>{e(i['body'])}</div>" for i in m) + f"<div class='r'><form style='width:100%' method='post' action='{P}/message'><label for='b'>Write to {e(firm['name'] or 'your company secretary')}</label><textarea id='b' name='body' maxlength='3000' required></textarea><button class='p'>Send message</button></form></div>"
            c.execute("UPDATE portal_messages SET seen=1 WHERE link_id=%s AND sender='firm' AND seen=0", (l["id"],))
        c.execute("UPDATE portal_links SET view_count=COALESCE(view_count,0)+1, last_accessed=NOW() WHERE id=%s", (l["id"],)); visit(c, l, "Opened the portal")
        cn.commit(); cn.close()
        try: note, bad = signer().loads(request.cookies.get("ptl_note", ""), max_age=30)
        except BadData: note = bad = None
        order = [k for k in ("requests", "filings", "documents", "messages", "report", "invoices", "meetings", "directors", "shareholders", "auditors", "dsc") if k in body]
        contact = ", ".join(e(x) for x in (firm["phone"], firm["email"]) if x)
        logo = f"<img src='{e(firm['logo'])}' alt=''>" if (firm.get("logo") or "").startswith("data:image/") else ""
        r = page(f"{co['name']}: client portal", f"<header><div class='w'><div>{logo}<p class='f'>{e(firm['name'] or 'Company secretary')}</p><h1>{e(co['name'])}</h1><p>CIN {e(co.get('cin'))}</p></div><p>{'For ' + e(l['client_name']) if l.get('client_name') else ''}</p></div></header>"
                 + "<nav aria-label='Sections'><div class='w'>" + "".join(f"<a href='#{k}'>{SECTIONS[k]}</a>" for k in order) + "</div></nav><main class='w'>" + (f"<p class='msg{' x' if bad else ''}' role='status'>{e(note)}</p>" if note else "")
                 + ("<div class='sum'>" + "".join(f"<div><b class='{k}'>{n}</b>{e(x)}</div>" for n, x, k in cards) + "</div>" if cards else "") + "".join(f"<section id='{k}'><h2>{SECTIONS[k]}</h2>{body[k]}</section>" for k in order)
                 + "</main><footer class='w'>" + (f"Questions? {contact}<br>" if contact else "") + (f"This link works until {dmy(l['expires_at'])}. " if l.get("expires_at") else "") + "Please do not forward it.</footer>")
        if note: r.delete_cookie("ptl_note", path="/portal")
        return r

    # ── downloads ──
    def gate(token, sec):
        x = load(token)
        if isinstance(x, tuple) and sec not in sections_of(x[2]): return notice("Not available", "This section is not part of your link.", 404)
        return x

    @app.route("/portal/<token>/file/<fid>")
    def portal_file(token, fid):
        x = gate(token, "documents")
        if not isinstance(x, tuple): return x
        cn, c, l, co = x; c.execute("SELECT * FROM portal_files WHERE id=%s AND company_id=%s AND direction='to_client'", (fid, co["id"])); f = row(c.fetchone())
        if not f or not (store / f["stored"]).exists(): return notice("File not found", "It may have been removed.", 404)
        visit(c, l, "Downloaded " + f["title"]); cn.commit(); cn.close(); return send(f)

    @app.route("/portal/<token>/proof/<eid>")
    def portal_proof(token, eid):
        x = gate(token, "filings")
        if not isinstance(x, tuple): return x
        cn, c, l, co = x; c.execute("SELECT form_code FROM compliance_calendar WHERE id=%s AND company_id=%s AND status='filed'", (eid, co["id"])); i = row(c.fetchone())
        c.execute("SELECT * FROM attachments WHERE entity_type='calendar' AND entity_id=%s AND tenant_id=%s ORDER BY created_at DESC LIMIT 1", (eid, l["tenant_id"])); a = row(c.fetchone())
        if not i or not a or not (practice.DATA / "attachments" / a["filename"]).exists(): return notice("File not found", "Please ask your company secretary.", 404)
        visit(c, l, f"Downloaded proof of {i['form_code']}"); cn.commit(); cn.close(); return send_file(str(practice.DATA / "attachments" / a["filename"]), as_attachment=True, download_name=a["original_name"], mimetype="application/octet-stream")

    @app.route("/portal/<token>/report")
    def portal_report(token):
        x = gate(token, "report")
        if not isinstance(x, tuple): return x
        cn, c, l, co = x; data, _ = practice.status_report(c, l["tenant_id"], co["id"]); visit(c, l, "Downloaded the status report"); cn.commit(); cn.close()
        return send_file(io.BytesIO(data), as_attachment=True, download_name=f"{secure_filename(co['name'])} status {today()}.pdf", mimetype="application/pdf")

    @app.route("/portal/<token>/invoice/<iid>")
    def portal_invoice(token, iid):
        x = gate(token, "invoices")
        if not isinstance(x, tuple): return x
        cn, c, l, co = x; c.execute("SELECT * FROM invoices WHERE id=%s AND company_id=%s AND status<>'cancelled'", (iid, co["id"])); i = row(c.fetchone())
        if not i: return notice("Invoice not found", "Please ask your company secretary.", 404)
        visit(c, l, "Downloaded invoice " + i["number"]); cn.commit(); cn.close(); return send_file(io.BytesIO(practice.invoice_pdf(i)), as_attachment=True, download_name=f"Invoice {i['number'].replace('/', '-')}.pdf", mimetype="application/pdf")

    # ── what a client sends ──
    @app.route("/portal/<token>/upload", methods=["POST"])
    def portal_upload(token):
        x = load(token, True)
        if isinstance(x, tuple) and "requests" not in sections_of(x[2]): return notice("Not available", "This section is not part of your link.", 404)
        if not isinstance(x, tuple): return x
        cn, c, l, co = x
        try: request.files
        except RequestEntityTooLarge: cn.close(); return back(token, "These files are too large together. Please send at most 30 MB at a time.", "requests", True)
        fs = [f for f in request.files.getlist("file") if f and f.filename][:10]; rid = request.form.get("request") or None; title = (request.form.get("title") or "").strip()[:120]
        c.execute("SELECT COUNT(*) AS n, COALESCE(SUM(size),0) AS s FROM portal_files WHERE link_id=%s AND direction='from_client' AND created_at > NOW() - INTERVAL '1 day'", (l["id"],)); n = row(c.fetchone())
        if not fs: return back(token, "Choose a file first.", "requests", True)
        if n["n"] + len(fs) > 60 or float(n["s"]) > 300 * 1048576: return back(token, "The limit for today is reached. Please send the rest tomorrow.", "requests", True)
        if rid:
            c.execute("SELECT * FROM portal_requests WHERE id=%s AND company_id=%s AND status<>'done'", (rid, co["id"])); r = row(c.fetchone())
            if not r: return back(token, "This request is already complete.", "requests", True)
            title = r["title"]
        try: names = [keep(c, l["tenant_id"], co["id"], "from_client", f, title, rid, l["id"], l.get("client_name") or "Client") for f in fs]
        except ValueError as ex: cn.rollback(); return back(token, str(ex) + ".", "requests", True)
        if rid: c.execute("UPDATE portal_requests SET status='received', reply=NULL WHERE id=%s", (rid,))
        visit(c, l, f"Sent {', '.join(names)}"); cn.commit(); cn.close(); tell_firm(l, f"{co['name']} sent a document", [f"{l.get('client_name') or 'The client'} sent {len(names)} file{'s' if len(names) != 1 else ''} through the client portal: {title or 'no title'}.", "Open Client Portal in TaxlyCMS to check and download."])
        return back(token, "Thank you. We have received " + ("your file." if len(names) == 1 else f"your {len(names)} files."), "requests")

    @app.route("/portal/<token>/message", methods=["POST"])
    def portal_message(token):
        x = load(token, True)
        if isinstance(x, tuple) and "messages" not in sections_of(x[2]): return notice("Not available", "This section is not part of your link.", 404)
        if not isinstance(x, tuple): return x
        cn, c, l, co = x; b = (request.form.get("body") or "").strip()[:3000]
        if not b: return back(token, "Write a message first.", "messages", True)
        if not _rate_limit("ptlmsg:" + l["id"], 15, 3600): return back(token, "Too many messages. Please call us instead.", "messages", True)
        c.execute("INSERT INTO portal_messages (id,tenant_id,company_id,link_id,sender,author,body) VALUES (%s,%s,%s,%s,'client',%s,%s)", (str(uuid.uuid4()), l["tenant_id"], co["id"], l["id"], l.get("client_name") or "Client", b)); visit(c, l, "Sent a message"); cn.commit(); cn.close()
        tell_firm(l, f"Message from {co['name']}", [f"{l.get('client_name') or 'The client'} wrote through the client portal:", b[:600], "Open Client Portal in TaxlyCMS to answer."]); return back(token, "Your message is sent.", "messages")

    # ── for the firm ──
    def company(c, cid):
        c.execute("SELECT * FROM companies WHERE id=%s AND tenant_id=%s", (cid, g.tenant_id)); return row(c.fetchone())

    def fields(d, new):
        out = {}
        if "client_name" in d or new: out["client_name"] = str(d.get("client_name") or "").strip()[:120]
        if "email" in d or new:
            out["email"] = str(d.get("email") or "").strip()[:160]
            if out["email"] and not EMAIL_RE.match(out["email"]): raise ValueError("Enter a valid email address, or leave it empty")
        if "sections" in d or new:
            s = [k for k in SECTIONS if k in (d.get("sections") or [])]
            if not s: raise ValueError("Choose at least one section")
            out["sections"] = json.dumps(s); out["access_level"] = "sections"
        if "expires_days" in d or new:
            n = int(d["expires_days"]) if str(d.get("expires_days", "")).isdigit() else 90
            out["expires_at"] = (datetime.now(timezone.utc) + timedelta(days=min(max(n, 1), 730))).isoformat()
        if d.get("password"):
            if len(str(d["password"])) < 8: raise ValueError("Use a password with at least 8 characters")
            out["password_hash"] = generate_password_hash(str(d["password"])[:200])
        elif d.get("no_password"): out["password_hash"] = None
        return out

    def mine(c, lid):
        c.execute("SELECT * FROM portal_links WHERE id=%s AND tenant_id=%s", (lid, g.tenant_id)); return row(c.fetchone())

    url = lambda l: f"{practice.SITE}/portal/{l['token']}"

    @app.route("/api/portal/overview")
    @login_required
    def portal_overview():
        conn = get_db(); c = conn.cursor(); T = (g.tenant_id,); one = lambda q: (c.execute(q, T), rows(c.fetchall()))[1]; boss = g.role in ("superadmin", "manager")
        L = one("SELECT l.*, co.name AS company_name FROM portal_links l JOIN companies co ON co.id=l.company_id WHERE l.tenant_id=%s AND co.tenant_id=l.tenant_id ORDER BY l.active DESC, l.created_at DESC LIMIT 500")
        for l in L:
            l["status"] = "off" if not l["active"] else "expired" if expired(l) else "active"; l["old"] = not l.get("sections"); l["sections"] = sections_of(l); l["has_password"] = bool(l.pop("password_hash", None)); tok = l.pop("token"); l["url"] = f"{practice.SITE}/portal/{tok}" if boss and l["status"] == "active" else None
        out = {"links": L, "requests": one("SELECT r.*, co.name AS company_name FROM portal_requests r JOIN companies co ON co.id=r.company_id WHERE r.tenant_id=%s ORDER BY CASE r.status WHEN 'received' THEN 0 WHEN 'open' THEN 1 ELSE 2 END, r.due_date NULLS LAST, r.created_at DESC LIMIT 500"),
               "files": one("SELECT f.*, co.name AS company_name FROM portal_files f JOIN companies co ON co.id=f.company_id WHERE f.tenant_id=%s ORDER BY f.created_at DESC LIMIT 800"),
               "messages": one("SELECT m.*, co.name AS company_name, l.client_name FROM portal_messages m JOIN companies co ON co.id=m.company_id JOIN portal_links l ON l.id=m.link_id WHERE m.tenant_id=%s ORDER BY m.created_at LIMIT 1500"),
               "section_names": [[k, "Document requests" if k == "requests" else v] for k, v in SECTIONS.items()], "mail": practice.mail_config(c, g.tenant_id) is not None, "can_manage": boss}
        for f in out["files"]: f.pop("stored", None)
        conn.close(); return jsonify(out)

    @app.route("/api/portal/unread")
    @login_required
    def portal_unread():
        conn = get_db(); c = conn.cursor(); c.execute("SELECT (SELECT COUNT(*) FROM portal_messages WHERE tenant_id=%s AND sender='client' AND seen=0) + (SELECT COUNT(*) FROM portal_files WHERE tenant_id=%s AND direction='from_client' AND seen=0) AS n", (g.tenant_id,) * 2); n = row(c.fetchone())["n"]; conn.close(); return jsonify({"n": n})

    @app.route("/api/portal/links", methods=["POST"])
    @office
    def portal_link_add():
        d = request.get_json(silent=True) or {}; conn = get_db(); c = conn.cursor(); co = company(c, d.get("company_id"))
        if not co: conn.close(); raise ValueError("Choose a company")
        f = fields(d, True); f.update(id=str(uuid.uuid4()), tenant_id=g.tenant_id, company_id=co["id"], token=secrets.token_urlsafe(24), active=1, view_count=0, created_by=g.user_id, created_at=datetime.now(timezone.utc).isoformat())
        c.execute(f"INSERT INTO portal_links ({','.join(f)}) VALUES ({','.join(['%s'] * len(f))})", list(f.values())); conn.commit(); conn.close(); return jsonify({"id": f["id"], "url": url(f)}), 201

    @app.route("/api/portal/links/<lid>", methods=["PUT"])
    @office
    def portal_link_edit(lid):
        d = request.get_json(silent=True) or {}; conn = get_db(); c = conn.cursor(); l = mine(c, lid)
        if not l: conn.close(); return jsonify({"error": "Link not found"}), 404
        f = fields(d, False)
        if "active" in d: f["active"] = 1 if d["active"] else 0
        if d.get("new_address"): f["token"] = secrets.token_urlsafe(24)
        if not f: raise ValueError("Enter a change")
        c.execute(f"UPDATE portal_links SET {','.join(k + '=%s' for k in f)} WHERE id=%s", [*f.values(), lid]); conn.commit(); conn.close(); return jsonify({"success": True, "url": url({**l, **f})})

    @app.route("/api/portal/links/<lid>/activity")
    @office
    def portal_link_activity(lid):
        conn = get_db(); c = conn.cursor()
        if not mine(c, lid): conn.close(); return jsonify({"error": "Link not found"}), 404
        c.execute("SELECT action, ip, created_at FROM portal_visits WHERE link_id=%s ORDER BY created_at DESC LIMIT 200", (lid,)); r = rows(c.fetchall()); conn.close(); return jsonify(r)

    @app.route("/api/portal/links/<lid>/email", methods=["POST"])
    @office
    def portal_link_email(lid):
        """Sends the link. If documents are still needed, they are listed. The password is never put in the email."""
        conn = get_db(); c = conn.cursor(); l = mine(c, lid)
        if not l or not l["active"] or expired(l): conn.close(); return jsonify({"error": "This link is not active"}), 400
        to = str((request.get_json(silent=True) or {}).get("to") or l.get("email") or "").strip(); co = company(c, l["company_id"]); cfg = practice.mail_config(c, g.tenant_id); firm = practice.settings(c, g.tenant_id)["firm"]
        if not cfg: conn.close(); return jsonify({"error": "Connect a mailbox in Settings first"}), 400
        need = []
        if "requests" in sections_of(l): c.execute("SELECT title, note, due_date FROM portal_requests WHERE company_id=%s AND status='open' ORDER BY due_date NULLS LAST", (l["company_id"],)); need = rows(c.fetchall())
        intro = [f"This is your private page for {co['name']}. You can follow its filings there" + (" and send us documents safely." if "requests" in sections_of(l) else ".")] + (["We will give you the password separately."] if l.get("password_hash") else [])
        h, t = practice.layout(("Documents needed for " if need else "Your client portal for ") + co["name"], intro, [("Please send us", [(n["title"], n["note"] or "Upload it on your page", *(practice.when(n["due_date"]) if n["due_date"] else ("", practice.BLUE))) for n in need])] if need else [], ("Open your page", url(l)), "Regards,\n" + "\n".join(x for x in (firm["name"], firm["phone"]) if x))
        try: practice.deliver(cfg, to, ("Documents needed for " if need else "Client portal for ") + co["name"], h, t, reply_to=firm["email"], sender_name=cfg.get("from_name") or firm["name"])
        except ValueError as ex: conn.close(); return jsonify({"error": str(ex)}), 400
        c.execute("UPDATE portal_links SET emailed_at=NOW(), email=COALESCE(NULLIF(email,''),%s) WHERE id=%s", (to, lid)); conn.commit(); conn.close(); return jsonify({"success": True, "to": to})

    @app.route("/api/portal/requests", methods=["POST"])
    @login_required
    def portal_request_add():
        d = request.get_json(silent=True) or {}; conn = get_db(); c = conn.cursor(); co = company(c, d.get("company_id")); items = [str(x).strip()[:160] for x in d.get("items") or [] if str(x).strip()][:40]
        if not co: conn.close(); raise ValueError("Choose a company")
        if not items: conn.close(); raise ValueError("Enter at least one document")
        for i in items: c.execute("INSERT INTO portal_requests (id,tenant_id,company_id,title,note,due_date,created_by) VALUES (%s,%s,%s,%s,%s,%s,%s)", (str(uuid.uuid4()), g.tenant_id, co["id"], i, str(d.get("note") or "").strip()[:500], pd(d.get("due_date")), g.user_id))
        conn.commit(); conn.close(); return jsonify({"success": True, "n": len(items)}), 201

    @app.route("/api/portal/requests/<rid>", methods=["PUT", "DELETE"])
    @login_required
    def portal_request_change(rid):
        conn = get_db(); c = conn.cursor(); c.execute("SELECT * FROM portal_requests WHERE id=%s AND tenant_id=%s", (rid, g.tenant_id)); r = row(c.fetchone())
        if not r: conn.close(); return jsonify({"error": "Request not found"}), 404
        if request.method == "DELETE":
            c.execute("UPDATE portal_files SET request_id=NULL WHERE request_id=%s", (rid,)); c.execute("DELETE FROM portal_requests WHERE id=%s", (rid,))
        else:
            d = request.get_json(silent=True) or {}
            if d.get("status") not in ("open", "received", "done"): raise ValueError("Choose a status")
            c.execute("UPDATE portal_requests SET status=%s, reply=%s WHERE id=%s", (d["status"], str(d.get("reply") or "").strip()[:500] or None, rid))
        conn.commit(); conn.close(); return jsonify({"success": True})

    @app.route("/api/portal/files", methods=["POST"])
    @login_required
    def portal_file_share():
        conn = get_db(); c = conn.cursor(); co = company(c, request.form.get("company_id")); f = request.files.get("file")
        if not co: conn.close(); raise ValueError("Choose a company")
        if not f or not f.filename: conn.close(); raise ValueError("Choose a file")
        c.execute("SELECT name FROM users WHERE id=%s", (g.user_id,)); keep(c, g.tenant_id, co["id"], "to_client", f, (request.form.get("title") or "").strip(), by=(row(c.fetchone()) or {}).get("name") or ""); conn.commit(); conn.close(); return jsonify({"success": True}), 201

    @app.route("/api/portal/files/<fid>", methods=["GET", "DELETE"])
    @login_required
    def portal_file_firm(fid):
        conn = get_db(); c = conn.cursor(); c.execute("SELECT * FROM portal_files WHERE id=%s AND tenant_id=%s", (fid, g.tenant_id)); f = row(c.fetchone())
        if not f: conn.close(); return jsonify({"error": "File not found"}), 404
        if request.method == "DELETE":
            if f["direction"] == "from_client" and g.role == "staff": conn.close(); return jsonify({"error": "Only a manager can delete a client's file"}), 403
            c.execute("DELETE FROM portal_files WHERE id=%s", (fid,)); conn.commit(); conn.close(); (store / f["stored"]).unlink(missing_ok=True); return jsonify({"success": True})
        if not (store / f["stored"]).exists(): conn.close(); return jsonify({"error": "File missing on the server"}), 404
        c.execute("UPDATE portal_files SET seen=1 WHERE id=%s", (fid,)); conn.commit(); conn.close(); return send(f)

    @app.route("/api/portal/messages/<lid>", methods=["POST"])
    @login_required
    def portal_reply(lid):
        d = request.get_json(silent=True) or {}; conn = get_db(); c = conn.cursor(); l = mine(c, lid)
        if not l: conn.close(); return jsonify({"error": "Link not found"}), 404
        c.execute("UPDATE portal_messages SET seen=1 WHERE link_id=%s AND sender='client'", (lid,)); b = str(d.get("body") or "").strip()[:3000]; mailed = False
        if b:
            c.execute("SELECT name FROM users WHERE id=%s", (g.user_id,)); who = (row(c.fetchone()) or {}).get("name") or ""
            c.execute("INSERT INTO portal_messages (id,tenant_id,company_id,link_id,sender,author,body) VALUES (%s,%s,%s,%s,'firm',%s,%s)", (str(uuid.uuid4()), g.tenant_id, l["company_id"], lid, who, b)); cfg = practice.mail_config(c, g.tenant_id)
            if cfg and l.get("email") and l["active"] and not expired(l):
                co = company(c, l["company_id"]); firm = practice.settings(c, g.tenant_id)["firm"]; h, t = practice.layout("You have a new message", [f"{firm['name'] or 'Your company secretary'} wrote to you about {co['name']}. Open your page to read and answer."], [], ("Open your page", url(l)))
                try: practice.deliver(cfg, l["email"], f"New message about {co['name']}", h, t, reply_to=firm["email"], sender_name=cfg.get("from_name") or firm["name"]); mailed = True
                except ValueError as ex: log.warning("portal reply mail: %s", ex)
        conn.commit(); conn.close(); return jsonify({"success": True, "mailed": mailed})
