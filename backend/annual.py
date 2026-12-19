"""annual.py: yearly reports (Directors' Report, Audit Report, AGM Notice, lists of shareholders and directors).
Fills Word templates that use <<Placeholders>>, the same ones as the firm's Excel macro."""
import io, json, re, uuid, zipfile, copy, logging
from datetime import date, datetime, timedelta
from pathlib import Path
from flask import request, jsonify, g, send_file
from werkzeug.utils import secure_filename
from database import get_db, row, rows
from auth import login_required, require_role
from practice import pd, money, first_fy, fy_year, today, DATA

log = logging.getLogger("annual")
BUILTIN = Path(__file__).parent / "report_templates"
REPORTS = {"director": "Directors' Report", "audit": "Audit Report", "notice": "Notice of AGM", "shareholders": "List of Shareholders", "directors": "List of Directors"}
TAG = re.compile(r"<<\s*([A-Za-z]+\d*)\s*>>")


# ─── Word engine ──────────────────────────────────────────────────────────────
def _texts(p):
    from docx.oxml.ns import qn
    return [t for t in p.iter(qn("w:t")) if next(a for a in t.iterancestors() if a.tag == qn("w:p")) is p]


def sub_par(p, rx, fn):
    """Replaces text in a paragraph. The new text takes the format of the first replaced letter."""
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    ts = _texts(p); full = "".join(t.text or "" for t in ts); hits = list(rx.finditer(full))
    for m in reversed(hits):
        new = fn(m)
        if new is None: continue
        pos, first = 0, True
        for t in ts:
            s = t.text or ""; a, b = max(m.start() - pos, 0), min(m.end() - pos, len(s)); pos += len(s)
            if a >= len(s) and not (a == 0 and not s) or b <= a: continue
            t.text = s[:a] + (new if first else "") + s[b:]; first = False
    for t in ts if hits else ():
        t.set(qn("xml:space"), "preserve")
        if "\n" in (t.text or ""):
            parts = t.text.split("\n"); t.text = parts[0]; at = t
            for x in parts[1:]:
                br = OxmlElement("w:br"); nt = OxmlElement("w:t"); nt.text = x; nt.set(qn("xml:space"), "preserve"); at.addnext(br); br.addnext(nt); at = nt
    return len(hits)


def _roots(doc):
    out = [doc.element.body]
    for s in doc.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            if not part.is_linked_to_previous: out.append(part._element)
    return out


def _cell_text(el):
    return "".join(t.text or "" for p in el.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p") for t in _texts(p))


def _repeat_rows(root, lists):
    """One table row for each shareholder, director or meeting, however many the template was drawn with."""
    from docx.oxml.ns import qn
    for tbl in list(root.iter(qn("w:tbl"))):
        trs = tbl.findall(qn("w:tr"))
        for key, need, items in lists:
            mine = [(tr, {m.group(1) for m in TAG.finditer(_cell_text(tr))}) for tr in trs]
            mine = [(tr, tags) for tr, tags in mine if any(all((n + str(i)).lower() in {x.lower() for x in tags} for n in need) for i in range(1, 60))]
            if not mine: continue
            # A signature block holds two directors side by side and must not repeat
            if key == "director" and any(len({x for x in tags if re.match(r"(?i)director\d+$", x)}) > 1 for _, tags in mine): continue
            proto = mine[0][0]; num = next(re.search(r"\d+$", x).group() for x in mine[0][1] if re.search(r"\d+$", x)); at = proto
            for n, it in enumerate(items, 1):
                tr = copy.deepcopy(proto); low = {k.lower(): v for k, v in it.items()}
                for tc in tr.findall(qn("w:tc")):
                    whole = _cell_text(tc).strip()
                    for p in tc.iter(qn("w:p")):
                        if re.fullmatch(r"0*1\.?", whole): sub_par(p, re.compile(r"0*1"), lambda m: str(n).zfill(len(m.group())))
                        sub_par(p, TAG, lambda m: low.get(re.sub(num + "$", "", m.group(1)).lower()) if m.group(1).endswith(num) else None)
                at.addnext(tr); at = tr
            for tr, _ in mine: tbl.remove(tr)


def _one_signatory(root):
    """With a single signatory, the empty second column of a signature block is cleared."""
    from docx.oxml.ns import qn
    for tbl in root.iter(qn("w:tbl")):
        trs = [tr.findall(qn("w:tc")) for tr in tbl.findall(qn("w:tr"))]
        cols = {i for tcs in trs if len(tcs) == 2 for i, tc in enumerate(tcs) if "<<director2>>" in _cell_text(tc).lower()}
        for tcs in trs:
            for i in cols:
                if i < len(tcs):
                    for p in tcs[i].iter(qn("w:p")):
                        for t in _texts(p): t.text = ""


def fill(src, values, lists, single=False):
    from docx import Document
    from docx.oxml.ns import qn
    doc = Document(io.BytesIO(src)); low = {k.lower(): v for k, v in values.items()}; missing = set()

    def val(m):
        k = m.group(1).lower()
        if k in low: return str(low[k] if low[k] is not None else "")
        missing.add(m.group(1)); return ""
    for root in _roots(doc):
        _repeat_rows(root, lists)
        if single: _one_signatory(root)
        for p in root.iter(qn("w:p")): sub_par(p, TAG, val)
    if any(r.reltype.endswith("package/2006/relationships/metadata/core-properties") for r in doc.part.package.rels.values()):
        doc.core_properties.title = doc.core_properties.author = doc.core_properties.last_modified_by = ""
    out = io.BytesIO(); doc.save(out)
    return out.getvalue(), sorted(missing)


# ─── Values ───────────────────────────────────────────────────────────────────
def ordinal(n):
    n = int(n); return f"{n}{'th' if 10 <= n % 100 <= 20 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')}"


def long_date(v, comma=False):
    d = pd(v)
    return f"{ordinal(d.day)} {d.strftime('%B')}{',' if comma else ''} {d.year}" if d else ""


def clock(t):
    m = re.match(r"^(\d{1,2}):(\d{2})", str(t or ""))
    if not m: return ""
    h = int(m[1]); return f"{h % 12 or 12}:{m[2]} {'A.M.' if h < 12 else 'P.M.'}"


def num(v):
    try: return float(str(v if v not in (None, "") else 0).replace(",", ""))
    except ValueError: return 0.0


def amt(v):
    """Losses are shown in brackets, as in the accounts."""
    n = num(v); return f"({money(-n)})" if n < 0 else money(n)


def results(d, who):
    f = d.get(who) or {}; inc, exp, ct, dt = (num(f.get(k)) for k in ("income", "expenses", "current_tax", "deferred_tax"))
    return {"income": inc, "expenses": exp, "pbt": round(inc - exp, 2), "current_tax": ct, "deferred_tax": dt, "pat": round(inc - exp - ct - dt, 2)}


NUMBERS = "Zero One Two Three Four Five Six Seven Eight Nine Ten Eleven Twelve".split()


def auto_text(d, co, y):
    """Wording that depends on the year's facts. A person can type over each of these."""
    pat = results(d, "cy")["pat"]; end = long_date(date(y + 1, 3, 31))
    web = (co.get("website") or "").strip()
    return {
        "dividend": (f"The Company has incurred losses and in view of this, your Directors do not recommend any dividend for the year ended {end}." if pat < 0
                     else f"Your Directors do not recommend any dividend for the year ended {end}."),
        "director_change": d.get("_change") or "During the year under review, there is no change in director.",
        "annual_return": (f"The annual return of the Company is available on its website at {web}, as required by section 92(3) read with section 134(3)(a) of the Companies Act, 2013." if web
                          else "The Company does not have a website. The requirement to give the web address of the annual return under section 92(3) read with section 134(3)(a) of the Companies Act, 2013 therefore does not apply."),
    }


def build(d, co, fy):
    y = fy_year(fy); end = date(y + 1, 3, 31); cy, py = results(d, "cy"), results(d, "py"); pat = cy["pat"]; au = d.get("auditor") or {}
    dirs = [x for x in d.get("directors") or [] if x.get("name")]; sig = [x for x in (d.get("sign1"), d.get("sign2")) if x and x != "-"]
    by = {(x.get("din") or x["name"]): x for x in dirs}; s = [by[k] for k in dict.fromkeys(sig) if k in by]; s += [{}] * (2 - len(s))
    bms = sorted(x for x in (pd(b) for b in d.get("board_meetings") or []) if x)
    sh = [x for x in d.get("shareholders") or [] if x.get("name")]; tot_sh = sum(int(num(x.get("shares"))) for x in sh); tot_paid = sum(num(x.get("shares")) * num(x.get("face_value")) for x in sh)
    auto = auto_text(d, co, y); txt = lambda k: (d.get(k) or "").strip() or auto[k]; agm = pd(d.get("agm_date"))
    cash = bool(d.get("cash_flow")); trail = d.get("audit_trail") or ("first" if y == 2023 else "")
    pre = "reporting under Rule 11(g) of the Companies (Audit and Auditors) Rules, 2014"
    v = {
        "CompanyName": co.get("name"), "CompanyAddress": (co.get("registered_office") or "").strip(), "CIN": co.get("cin") or "", "Email": co.get("email") or "", "Phone": d.get("phone") or co.get("phone") or "",
        "ReportNumber": ordinal(d["report_no"]) if str(d.get("report_no") or "").isdigit() else "", "YearEndedOn": long_date(end), "FinancialYear": fy,
        "CurrentYear": f"Current Year {date(y, 4, 1):%d/%m/%Y} to {end:%d/%m/%Y}", "PreviousYear": f"Previous Year {date(y - 1, 4, 1):%d/%m/%Y} to {date(y, 3, 31):%d/%m/%Y}",
        "SigningDate": long_date(d.get("signing_date")), "Place": d.get("place") or "",
        "Director1": s[0].get("name", ""), "DIN1": s[0].get("din", ""), "AddressDirector1": s[0].get("address", ""), "Director2": s[1].get("name", ""), "DIN2": s[1].get("din", ""), "AddressDirector2": s[1].get("address", ""),
        "AuditorName": au.get("firm", ""), "FRN": au.get("frn", ""), "MRN": au.get("mrn", ""), "SigningPartnerName": au.get("partner", ""), "BSUDIN": au.get("udin", ""), "AuditorEligibility": au.get("until", ""),
        "AGMDate": long_date(agm, True), "AGMDay": agm.strftime("%A") if agm else "", "AGMTime": clock(d.get("agm_time")),
        "TransferedAmount": amt(pat), "ResultText": f"{'incurred a loss' if pat < 0 else 'earned a profit'} of Rs. {money(abs(pat))}", "ReservesAmount": money(abs(pat)), "ReservesHead": "Deficit" if pat < 0 else "Surplus",
        "ProfitOrLoss": "Loss" if pat < 0 else "Profit", "profitorlosslower": "loss" if pat < 0 else "profit",
        "DividendText": txt("dividend"), "DirectorChangeText": txt("director_change"), "AnnualReturnText": txt("annual_return"),
        "BMCount": f"{len(bms)} ({NUMBERS[len(bms)] if len(bms) < 13 else len(bms)}) {'time' if len(bms) == 1 else 'times'}",
        "PoshText": "The details of complaints during the year are: received {}, disposed of {}, and pending for more than ninety days {}.".format(*(int(num(d.get(k))) for k in ("posh_received", "posh_disposed", "posh_pending"))),
        "MaternityText": "The Company has complied with the provisions of the Maternity Benefit Act, 1961." if d.get("maternity", True) else "",
        "CashFlowAudit": " and the Statement of Cash Flows" if cash else "", "CashFlowNotice": " and Cash Flow Statement" if cash else "", "CashSep": "," if cash else " and",
        "AuditTrailText": {"preserved": "Additionally, the audit trail has been preserved by the Company as per the statutory requirements for record retention.",
                           "not_preserved": "However, the audit trail has not been preserved by the Company as per the statutory requirements for record retention.",
                           "first": f"As proviso to Rule 3(1) of the Companies (Accounts) Rules, 2014 is applicable from April 1, 2023, {pre} on preservation of audit trail as per the statutory requirements for record retention is not applicable for the financial year ended {long_date(end)}.",
                           }.get(trail, "[To be completed by the auditor: whether the audit trail was preserved]"),
        "Total1": money(tot_sh), "Total2": "100%" if tot_paid else "", "Total3": money(tot_paid),
    }
    for tag, k in (("TotalIncome", "income"), ("TotalExpense", "expenses"), ("ProfitBeforeTax", "pbt"), ("CurrentTax", "current_tax"), ("DeferredTax", "deferred_tax"), ("ProfitAfterTax", "pat")):
        v[tag + "CY"], v[tag + "PY"] = amt(cy[k]), amt(py[k])
    pct = lambda x: f"{x:.2f}".rstrip("0").rstrip(".") + "%"
    L = [("shareholder", ("shareholder",), [{"Shareholder": x["name"], "Folio": x.get("folio") or str(i).zfill(3), "ShareClass": x.get("cls") or "Equity", "Share": money(int(num(x.get("shares")))), "NV": money(num(x.get("face_value"))),
                                             "TP": money(num(x.get("shares")) * num(x.get("face_value"))), "Holding": pct(num(x.get("shares")) * num(x.get("face_value")) / tot_paid * 100) if tot_paid else ""} for i, x in enumerate(sh, 1)]),
         ("director", ("director", "din"), [{"Director": x["name"], "DIN": x.get("din") or "", "AddressDirector": x.get("address") or ""} for x in dirs]),
         ("bm", ("bm",), [{"BM": b.strftime("%d.%m.%Y")} for b in bms])]
    return v, L, not s[1]


def checks(d, co, fy, inv=0):
    """Points to look at before signing. Each is (reports it concerns, text)."""
    y = fy_year(fy); end = date(y + 1, 3, 31); out = []; add = lambda k, t: out.append({"for": k, "text": t}); cy = results(d, "cy"); au = d.get("auditor") or {}
    typ = (co.get("company_type") or "").lower(); sd, agm = pd(d.get("signing_date")), pd(d.get("agm_date")); dirs = [x for x in d.get("directors") or [] if x.get("name")]; small = "one person" in typ or "opc" in typ
    if not cy["income"] and not cy["expenses"]: add("director", "Enter the financial results of this year.")
    if not any(results(d, "py").values()): add("director", "The previous year's figures are empty.")
    for k, t in (("cin", "CIN"), ("registered_office", "registered office"), ("email", "email address")):
        if not (co.get(k) or "").strip(): add("all", f"The company record has no {t}.")
    if not d.get("place"): add("all", "Enter the place of signing.")
    if not sd: add("all", "Enter the signing date.")
    elif sd <= end: add("all", "The signing date is not after the end of the financial year.")
    if not d.get("sign1"): add("all", "Choose the first signing director.")
    elif d.get("sign2") in (None, "", "-") and not small: add("director", "Only one director signs. Unless a chairperson is authorised by the Board, at least two directors must sign, one of them a managing director if there is one.")
    if any(not x.get("din") or not x.get("address") for x in dirs): add("all", "A director has no DIN or address.")
    if not str(d.get("report_no") or "").isdigit(): add("notice", "Enter the number of the annual general meeting.")
    if not agm: add("notice", "Enter the AGM date.")
    else:
        if sd and sd >= agm: add("notice", "The signing date is not before the AGM.")
        elif sd and (agm - sd).days - 1 < 21: add("notice", f"The notice gives {(agm - sd).days - 1} clear days. An AGM needs 21 clear days, unless the members agree to shorter notice.")
        last = date(y + 1, 12, 31) if pd(co.get("incorporation_date")) and first_fy(co["incorporation_date"]) == y else date(y + 1, 9, 30)
        if agm > last: add("notice", f"The AGM is after {long_date(last)}, the usual last date for this financial year.")
        if (agm.month, agm.day) in ((1, 26), (8, 15), (10, 2)): add("notice", "The AGM falls on a national holiday.")
    tm = str(d.get("agm_time") or "")
    if not tm: add("notice", "Enter the AGM time.")
    elif not "09:00" <= tm <= "18:00": add("notice", f"The AGM is set for {clock(tm)} It must start between 9 A.M. and 6 P.M.")
    if small: add("notice", "A One Person Company does not hold an AGM.")
    bms = sorted(x for x in (pd(b) for b in d.get("board_meetings") or []) if x)
    if not bms: add("director", "Enter the dates of the Board meetings held in the year.")
    else:
        if any(not date(y, 4, 1) <= b <= end for b in bms): add("director", "A Board meeting date is outside the financial year.")
        gap = max([(b - a).days for a, b in zip(bms, bms[1:])] or [0])
        if gap > 120: add("director", f"Point 9 says that the gap between meetings did not exceed 120 days, but the longest gap is {gap} days.")
        if len(bms) < 4 and not small: add("director", f"Only {len(bms)} Board meeting{'s are' if len(bms) != 1 else ' is'} listed. Four a year are needed, or two for a small company.")
    for k, t in (("firm", "the auditor's firm name"), ("frn", "the firm registration number"), ("partner", "the signing partner"), ("mrn", "the membership number")):
        if not au.get(k): add("audit", f"Enter {t}.")
    if not au.get("until"): add("director", "Enter the year until which the auditor holds office.")
    elif str(au["until"]).isdigit() and int(au["until"]) < y + 1: add("director", "The auditor's term ended before this financial year closed.")
    if not au.get("udin"): add("audit", "The UDIN is empty. Generate it on the ICAI portal and enter it before the report is issued.")
    elif not re.fullmatch(r"\d{8}[A-Za-z0-9]{10}", str(au["udin"])): add("audit", "The UDIN should have 18 characters and start with the last two digits of the year and the membership number.")
    if y >= 2024 and d.get("audit_trail") in (None, "", "first"): add("audit", "Choose whether the audit trail was preserved. The old \"not applicable\" wording was only for FY 2023-24.")
    paid = num(co.get("paid_up_capital")); sh = [x for x in d.get("shareholders") or [] if x.get("name")]; tot = sum(num(x.get("shares")) * num(x.get("face_value")) for x in sh)
    if not sh: add("shareholders", "No shareholders are listed.")
    elif paid and abs(tot - paid) > .5: add("shareholders", f"The shares listed come to Rs. {money(tot)}, but the paid-up capital on record is Rs. {money(paid)}.")
    if "private" in typ and len(sh) == 1: add("shareholders", "A private company needs at least two shareholders.")
    if "public" in typ or "section 8" in typ: add("director", "These templates are worded for a private company. Check each point that says \"being private company\".")
    if co.get("parent_company_id") or (co.get("group_role") or "").lower() in ("holding", "parent", "subsidiary"): add("audit", "This company is part of a group. Check the CARO exemption in the Audit Report and point 10 of the Directors' Report.")
    if cy["income"] > 10_00_00_000 or max(paid, tot) > 1_00_00_000: add("audit", "The income is above Rs. 10 crore or the capital is above Rs. 1 crore, so the CARO 2020 exemption in the report may not apply.")
    if cy["income"] > 50_00_00_000: add("audit", "The income is above Rs. 50 crore, so the exemption from reporting on internal financial controls may not apply.")
    if inv: add("director", "Loans or investments are recorded for this year, but point 17 says that there were none.")
    return out


# ─── Starting values from the company's records ───────────────────────────────
def prefill(c, tid, co, fy):
    y = fy_year(fy); a, b = date(y, 4, 1), date(y + 1, 3, 31); cid = co["id"]
    c.execute("SELECT * FROM directors WHERE company_id=%s ORDER BY date_of_appointment NULLS LAST, created_at, name", (cid,)); alld = rows(c.fetchall())
    gone = lambda x: pd(x.get("date_of_cessation")) or pd(x.get("date_of_resignation"))
    dirs = [{"name": x["name"], "din": x.get("din") or "", "address": x.get("address") or ""} for x in alld if x.get("is_active") and not gone(x)]
    ch = [f"{x['name']}{' (DIN ' + x['din'] + ')' if x.get('din') else ''} was appointed as director on {long_date(x['date_of_appointment'])}" for x in alld if pd(x.get("date_of_appointment")) and a <= pd(x["date_of_appointment"]) <= b
          and pd(x["date_of_appointment"]) != pd(co.get("incorporation_date"))]
    ch += [f"{x['name']}{' (DIN ' + x['din'] + ')' if x.get('din') else ''} ceased to be a director on {long_date(gone(x))}" for x in alld if gone(x) and a <= gone(x) <= b]
    c.execute("SELECT * FROM shareholders WHERE company_id=%s AND is_active=1 ORDER BY folio_no NULLS LAST, name", (cid,))
    sh = [{"name": x["name"], "folio": x.get("folio_no") or "", "cls": x.get("share_class") or "Equity", "shares": x.get("shares_held") or 0, "face_value": float(x.get("face_value") or 10)} for x in rows(c.fetchall())]
    c.execute("SELECT * FROM auditors WHERE company_id=%s AND is_active=1 ORDER BY start_date DESC NULLS LAST LIMIT 1", (cid,)); au = row(c.fetchone()) or {}
    c.execute("SELECT meeting_type, meeting_date, meeting_time, status FROM meetings WHERE company_id=%s ORDER BY meeting_date", (cid,)); ms = rows(c.fetchall())
    bm = [str(m["meeting_date"])[:10] for m in ms if "board" in (m["meeting_type"] or "").lower() and m["status"] in ("held", "completed") and a <= (pd(m["meeting_date"]) or a - timedelta(1)) <= b]
    agm = next((m for m in ms if re.search(r"\bagm\b|annual general", (m["meeting_type"] or "").lower()) and m["status"] not in ("cancelled", "adjourned") and pd(m["meeting_date"]) and date(y + 1, 4, 1) <= pd(m["meeting_date"]) <= date(y + 2, 3, 31)), {})
    c.execute("SELECT data FROM annual_reports WHERE company_id=%s AND fy=%s AND tenant_id=%s", (cid, f"{y - 1}-{y % 100:02d}", tid)); last = row(c.fetchone()); last = json.loads(last["data"]) if last else {}
    la = last.get("auditor") or {}; f1 = first_fy(co["incorporation_date"]) if pd(co.get("incorporation_date")) else (int(co["cin"][8:12]) if re.match(r"^[A-Z]\d{5}[A-Z]{2}\d{4}", co.get("cin") or "") else None)
    tm = re.match(r"^(\d{2}:\d{2})", str(agm.get("meeting_time") or "")); keys = [x["din"] or x["name"] for x in dirs]; keep = lambda k: last.get(k) if last.get(k) in keys else None
    return {"cy": {}, "py": last.get("cy") or {}, "report_no": (last["report_no"] + 1 if isinstance(last.get("report_no"), int) else y - f1 + 1 if f1 and y >= f1 else ""), "signing_date": "", "place": last.get("place") or "",
            "agm_date": str(agm.get("meeting_date") or "")[:10], "agm_time": tm[1] if tm else "", "phone": last.get("phone") or co.get("phone") or "", "directors": dirs,
            "sign1": keep("sign1") or (keys[0] if keys else ""), "sign2": keep("sign2") or (keys[1] if len(keys) > 1 else ""), "board_meetings": bm, "shareholders": sh,
            "auditor": {"firm": au.get("firm_name") or la.get("firm") or "", "frn": au.get("frn") or la.get("frn") or "", "partner": au.get("name") or la.get("partner") or "", "mrn": au.get("membership_no") or la.get("mrn") or "",
                        "until": str(pd(au.get("end_date")).year) if pd(au.get("end_date")) else la.get("until") or "", "udin": ""},
            "cash_flow": bool(last.get("cash_flow")), "maternity": True, "posh_received": 0, "posh_disposed": 0, "posh_pending": 0, "audit_trail": "first" if y == 2023 else "",
            "dividend": "", "director_change": "", "annual_return": last.get("annual_return") or "", "_change": ("During the year under review, " + "; ".join(ch) + ".") if ch else ""}


SECTIONS = ("directors", "shareholders", "board_meetings", "auditor")


def effective(saved, fresh):
    """Saved details on top of the company's records. Records win, except for sections changed for this report only."""
    own = [k for k in saved.get("own") or [] if k in SECTIONS]; d = {**fresh, **{k: v for k, v in saved.items() if k not in SECTIONS or k in own}}
    if "auditor" not in own: d["auditor"] = {**fresh["auditor"], "udin": (saved.get("auditor") or {}).get("udin", "")}
    for k in ("report_no", "agm_date", "agm_time", "place", "phone"):
        if not d.get(k): d[k] = fresh.get(k)
    if not any((d.get("py") or {}).values()): d["py"] = fresh["py"]
    keys = [x.get("din") or x["name"] for x in d["directors"]]
    for k, i in (("sign1", 0), ("sign2", 1)):
        if d.get(k) not in keys and not (k == "sign2" and d.get(k) == "-"): d[k] = fresh[k] if fresh[k] in keys else keys[i] if len(keys) > i else ""
    d["own"] = own; d["_change"] = fresh["_change"]
    return d


def clean(d):
    """Keeps only known fields, with sensible limits."""
    s = lambda v, n=300: str(v if v is not None else "").strip()[:n]; day = lambda v: pd(v).isoformat() if pd(v) else ""
    fin = lambda f: {k: num((f or {}).get(k)) for k in ("income", "expenses", "current_tax", "deferred_tax")}
    no = s(d.get("report_no"), 4); au = d.get("auditor") or {}
    return {"own": [k for k in d.get("own") or [] if k in SECTIONS], "cy": fin(d.get("cy")), "py": fin(d.get("py")), "report_no": int(no) if no.isdigit() else "", "signing_date": day(d.get("signing_date")), "place": s(d.get("place"), 80), "agm_date": day(d.get("agm_date")),
            "agm_time": s(d.get("agm_time"), 5) if re.match(r"^\d{2}:\d{2}$", s(d.get("agm_time"), 5)) else "", "phone": s(d.get("phone"), 40),
            "directors": [{k: s(x.get(k), 400) for k in ("name", "din", "address")} for x in (d.get("directors") or [])[:40] if s(x.get("name"))], "sign1": s(d.get("sign1")), "sign2": s(d.get("sign2")),
            "board_meetings": sorted({day(b) for b in (d.get("board_meetings") or [])[:40]} - {""}),
            "shareholders": [{"name": s(x.get("name")), "folio": s(x.get("folio"), 30), "cls": s(x.get("cls"), 40) or "Equity", "shares": int(num(x.get("shares"))), "face_value": num(x.get("face_value"))} for x in (d.get("shareholders") or [])[:500] if s(x.get("name"))],
            "auditor": {k: s(au.get(k), 160) for k in ("firm", "frn", "partner", "mrn", "until", "udin")}, "cash_flow": bool(d.get("cash_flow")), "maternity": bool(d.get("maternity", True)),
            **{k: max(0, int(num(d.get(k)))) for k in ("posh_received", "posh_disposed", "posh_pending")}, "audit_trail": d.get("audit_trail") if d.get("audit_trail") in ("preserved", "not_preserved", "first") else "",
            **{k: s(d.get(k), 1500) for k in ("dividend", "director_change", "annual_return", "_change")}}


# ─── The firm's Excel workbook ────────────────────────────────────────────────
def loose_date(v):
    if pd(v): return pd(v).isoformat()
    t = re.sub(r"(\d)(st|nd|rd|th)\b", r"\1", str(v or ""), flags=re.I).replace(",", " "); t = re.sub(r"\s+", " ", t).strip()
    for f in ("%d %B %Y", "%d %b %Y", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%B %d %Y"):
        try: return datetime.strptime(t, f).date().isoformat()
        except ValueError: pass
    return ""


def loose_time(v):
    if hasattr(v, "hour"): return f"{v.hour:02d}:{v.minute:02d}"
    m = re.match(r"\s*(\d{1,2})[:.](\d{2})\s*([AaPp])?", str(v or ""))
    if not m: return ""
    h = int(m[1]) % 12 + (12 if m[3] in ("P", "p") else 0) if m[3] else int(m[1])
    return f"{h:02d}:{m[2]}" if h < 24 else ""


def read_workbook(raw):
    import openpyxl
    ws = openpyxl.load_workbook(io.BytesIO(raw), data_only=True, keep_vba=False).worksheets[0]
    cell = lambda r, c: ws.cell(r, c).value; s = lambda v: str(int(v) if isinstance(v, float) and v.is_integer() else v if v is not None else "").strip()
    A, Dd, G, bms, sh = {}, {}, {}, [], []; listing = False
    for r in range(1, min(ws.max_row, 300) + 1):
        a, d, gg = s(cell(r, 1)).lower(), s(cell(r, 4)).lower(), s(cell(r, 7)).lower()
        if a: A.setdefault(a, cell(r, 2))
        if listing:
            if d == "total": listing = False
            elif d and num(cell(r, 5)): sh.append({"name": s(cell(r, 4)), "folio": str(len(sh) + 1).zfill(3), "cls": "Equity", "shares": int(num(cell(r, 5))), "face_value": num(cell(r, 6))})
        elif d == "name of shareholder": listing = True
        elif re.match(r"bm-?\s*\d+", d):
            if loose_date(cell(r, 5)): bms.append(loose_date(cell(r, 5)))
        elif d: Dd.setdefault(d, (cell(r, 5), cell(r, 6)))
        if gg and not listing: G.setdefault(gg, cell(r, 8))
    if "company name" not in A or "cin" not in A: raise ValueError("Use the master data workbook. This file has no Company Name and CIN in column A")
    fin = lambda i: {"income": num((Dd.get("total income") or (0, 0))[i]), "expenses": num((Dd.get("total expenses") or (0, 0))[i]), "current_tax": num((Dd.get("current tax") or (0, 0))[i]), "deferred_tax": num((Dd.get("deferred tax") or (0, 0))[i])}
    dirs = [{"name": s(A[f"director {n} name"]), "din": s(A.get(f"director {n} din")).zfill(8) if s(A.get(f"director {n} din")) else "", "address": s(A.get(f"director {n} address"))} for n in range(1, 20) if s(A.get(f"director {n} name"))]
    fy = re.match(r"(\d{4})\s*[-–]\s*(\d{2,4})", s(A.get("financial year"))); no = re.match(r"\d+", s(A.get("annual report")))
    k = [x["din"] or x["name"] for x in dirs] + ["", ""]
    return {"company": {"name": s(A["company name"]), "registered_office": s(A.get("company address")), "cin": s(A["cin"]).upper(), "email": s(A.get("email id"))}, "fy": f"{fy[1]}-{fy[2][-2:]}" if fy else "",
            "data": {"cy": fin(0), "py": fin(1), "report_no": int(no[0]) if no else "", "signing_date": loose_date(A.get("signing date")), "place": s(A.get("place")), "agm_date": loose_date(G.get("agm date")), "agm_time": loose_time(G.get("agm time")),
                     "phone": s(G.get("phone no.")), "directors": dirs, "sign1": k[0], "sign2": k[1], "board_meetings": bms, "shareholders": sh,
                     "auditor": {"firm": s(A.get("auditor firm name")), "frn": s(A.get("auditor frn")), "mrn": s(A.get("auditor mrn")), "partner": s(A.get("signing partner name")), "until": s(A.get("eligibility period")), "udin": s(A.get("udin"))}}}


# ─── Routes ───────────────────────────────────────────────────────────────────
def register(app):
    office = require_role("superadmin", "manager")
    try:
        conn = get_db(); c = conn.cursor(); c.execute("SELECT pg_advisory_xact_lock(771202)")
        c.execute("""CREATE TABLE IF NOT EXISTS annual_reports (id TEXT PRIMARY KEY, tenant_id TEXT NOT NULL, company_id TEXT NOT NULL, fy TEXT NOT NULL, data TEXT, updated_by TEXT,
                     updated_at TIMESTAMPTZ DEFAULT NOW(), UNIQUE (company_id, fy))"""); conn.commit(); conn.close()
    except Exception as e: log.error("annual tables: %s", e)

    def company(c, cid, fy):
        if not re.match(r"^20\d\d-\d\d$", fy or "") or (int(fy[:4]) + 1) % 100 != int(fy[-2:]): raise ValueError("Choose a financial year")
        c.execute("SELECT * FROM companies WHERE id=%s AND tenant_id=%s", (cid, g.tenant_id)); return row(c.fetchone())

    def investments(c, cid, fy):
        y = fy_year(fy); c.execute("SELECT COUNT(*) AS n FROM investments WHERE company_id=%s AND date_of_investment BETWEEN %s AND %s", (cid, date(y, 4, 1), date(y + 1, 3, 31))); return row(c.fetchone())["n"]

    def tpl_path(key): return DATA / "report_templates" / secure_filename(str(g.tenant_id)) / f"{key}.docx"

    def template(key):
        p = tpl_path(key); return (p if p.exists() else BUILTIN / f"{key}.docx").read_bytes()

    @app.route("/api/annual-reports", methods=["GET"])
    @login_required
    def annual_get():
        fy = request.args.get("fy"); conn = get_db(); c = conn.cursor(); co = company(c, request.args.get("company_id"), fy)
        if not co: conn.close(); return jsonify({"error": "Company not found"}), 404
        c.execute("SELECT data, updated_at FROM annual_reports WHERE company_id=%s AND fy=%s AND tenant_id=%s", (co["id"], fy, g.tenant_id)); r = row(c.fetchone())
        d = effective(json.loads(r["data"]) if r else {}, prefill(c, g.tenant_id, co, fy))
        n = investments(c, co["id"], fy); conn.close()
        return jsonify({"company": {k: co.get(k) for k in ("name", "cin", "registered_office", "email", "company_type")}, "data": d, "saved_at": r["updated_at"] if r else None, "checks": checks(d, co, fy, n), "auto": auto_text(d, co, fy_year(fy)), "custom": [k for k in REPORTS if tpl_path(k).exists()]})

    @app.route("/api/annual-reports", methods=["PUT"])
    @login_required
    def annual_put():
        b = request.get_json(silent=True) or {}; fy = b.get("fy"); conn = get_db(); c = conn.cursor(); co = company(c, b.get("company_id"), fy)
        if not co: conn.close(); return jsonify({"error": "Company not found"}), 404
        d = clean(b.get("data") or {})
        c.execute("""INSERT INTO annual_reports (id,tenant_id,company_id,fy,data,updated_by) VALUES (%s,%s,%s,%s,%s,%s)
                     ON CONFLICT (company_id, fy) DO UPDATE SET data=EXCLUDED.data, updated_by=EXCLUDED.updated_by, updated_at=NOW()""", (str(uuid.uuid4()), g.tenant_id, co["id"], fy, json.dumps(d), g.user_id))
        d = effective(d, prefill(c, g.tenant_id, co, fy)); n = investments(c, co["id"], fy); conn.commit(); conn.close()
        return jsonify({"data": d, "checks": checks(d, co, fy, n), "auto": auto_text(d, co, fy_year(fy))})

    @app.route("/api/annual-reports/download")
    @login_required
    def annual_download():
        fy, key = request.args.get("fy"), request.args.get("report"); conn = get_db(); c = conn.cursor(); co = company(c, request.args.get("company_id"), fy)
        if not co: conn.close(); return jsonify({"error": "Company not found"}), 404
        c.execute("SELECT data FROM annual_reports WHERE company_id=%s AND fy=%s AND tenant_id=%s", (co["id"], fy, g.tenant_id)); r = row(c.fetchone())
        if not r: conn.close(); return jsonify({"error": "Save the details first"}), 400
        data_ = effective(json.loads(r["data"]), prefill(c, g.tenant_id, co, fy)); conn.close()
        if key != "all" and key not in REPORTS: return jsonify({"error": "Choose a report"}), 400
        v, lists, single = build(data_, co, fy); short = re.sub(r"[^\w -]", "", co["name"]).strip()[:60]; out = {}
        for k in REPORTS if key == "all" else [key]:
            try: out[f"{REPORTS[k].replace(chr(39), '')} - {short} - {fy}.docx"] = fill(template(k), v, lists, single)[0]
            except Exception as e:
                log.exception("report %s", k); return jsonify({"error": f"The {REPORTS[k]} template could not be filled. Use the original template, or upload yours again"}), 500
        if key != "all":
            n, data = next(iter(out.items()))
            return send_file(io.BytesIO(data), as_attachment=True, download_name=n, mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        z = io.BytesIO()
        with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as f:
            for n, data in out.items(): f.writestr(n, data)
        z.seek(0); return send_file(z, as_attachment=True, download_name=f"Annual reports - {short} - {fy}.zip", mimetype="application/zip")

    def upload(limit_mb, exts, what):
        f = request.files.get("file")
        if not f or Path(f.filename or "").suffix.lower() not in exts: raise ValueError(f"Choose {what}")
        raw = f.read(limit_mb * 1024 * 1024 + 1)
        if len(raw) > limit_mb * 1024 * 1024: raise ValueError(f"Choose a file smaller than {limit_mb} MB")
        try:
            with zipfile.ZipFile(io.BytesIO(raw)) as z:
                if sum(i.file_size for i in z.infolist()) > 80 * 1024 * 1024: raise ValueError("Choose a smaller file")
        except zipfile.BadZipFile: raise ValueError(f"Choose {what}. This file cannot be read")
        return raw

    @app.route("/api/annual-reports/import", methods=["POST"])
    @login_required
    def annual_import():
        """Reads the workbook and returns its values. Nothing is saved until the user saves the form."""
        raw = upload(5, (".xlsm", ".xlsx"), "the master data workbook (.xlsm or .xlsx)")
        try: r = read_workbook(raw)
        except ValueError: raise
        except Exception as e: log.warning("workbook: %s", e); raise ValueError("Choose the master data workbook. This file cannot be read")
        conn = get_db(); c = conn.cursor(); c.execute("SELECT id FROM companies WHERE tenant_id=%s AND UPPER(TRIM(cin))=%s", (g.tenant_id, r["company"]["cin"])); m = row(c.fetchone()); conn.close()
        r["company_id"] = m["id"] if m else None; return jsonify(r)

    @app.route("/api/annual-reports/templates/<key>", methods=["GET", "POST", "DELETE"])
    @office
    def annual_template(key):
        if key not in REPORTS: return jsonify({"error": "Choose a report"}), 404
        if request.method == "GET": return send_file(io.BytesIO(template(key)), as_attachment=True, download_name=f"{REPORTS[key].replace(chr(39), '')} template.docx", mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        p = tpl_path(key)
        if request.method == "DELETE": p.unlink(missing_ok=True); return jsonify({"success": True})
        raw = upload(5, (".docx",), "a Word file saved as .docx")
        v, lists, _ = build({"directors": [{"name": "A", "din": "1"}], "shareholders": [{"name": "A", "shares": 1, "face_value": 1}], "board_meetings": ["2025-05-01"]}, {"name": "X"}, "2025-26")
        try: _, unknown = fill(raw, v, lists)
        except Exception as e: log.warning("template: %s", e); raise ValueError("Choose a Word file saved as .docx. This file cannot be read")
        p.parent.mkdir(parents=True, exist_ok=True); p.write_bytes(raw)
        return jsonify({"success": True, "unknown": [u for u in unknown if not re.fullmatch(r"(Shareholder|Share|NV|TP|Holding|BM|Director|DIN|AddressDirector|Folio|ShareClass)\d+", u)]})
