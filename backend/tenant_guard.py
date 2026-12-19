"""Central client (tenant) separation.

login_required calls blocked() before every API handler. Any record ID in the
address, query string or body must belong to the signed-in user's own tenant.
Platform admins are not limited.
"""
from flask import request, jsonify, g
from database import get_db, row

# address segment before the ID -> table
_SEGMENT = {
    "alerts": "alerts", "attachments": "attachments", "auditors": "auditors",
    "charges": "charges", "companies": "companies", "documents": "companies",
    "compliance-calendar": "compliance_calendar", "custom-alert-rules": "custom_alert_rules",
    "custom-placeholders": "custom_placeholders", "director-interests": "director_interests",
    "directors": "directors", "document-templates": "document_templates", "doc": "documents",
    "dsc": "dsc_records", "esop-grants": "esop_grants", "investments": "investments",
    "loans-guarantees": "loans_guarantees", "mca-filings": "mca_filings", "meetings": "meetings",
    "permission-presets": "permission_presets", "apply-preset": "permission_presets",
    "recurring-templates": "recurring_task_templates",
    "related-party-transactions": "related_party_transactions", "shareholders": "shareholders",
    "tasks": "tasks", "users": "users", "word-templates": "word_templates",
    "fees": "fee_items", "invoices": "invoices",
    "wa-templates": "wa_templates", "wa-schedules": "wa_schedules",
}
_ATTACH = {"task": "tasks", "company": "companies", "director": "directors", "document": "documents",
           "meeting": "meetings", "auditor": "auditors", "dsc": "dsc_records", "shareholder": "shareholders",
           "filing": "mca_filings", "calendar": "compliance_calendar", "mca_filing": "mca_filings"}
# query string / body field -> table
_FIELD = {
    "company_id": "companies", "cid": "companies", "parent_company_id": "companies",
    "director_id": "directors", "director2_id": "directors", "shareholder_id": "shareholders",
    "transferor_id": "shareholders", "transferee_id": "shareholders", "auditor_id": "auditors",
    "meeting_id": "meetings", "task_id": "tasks", "dsc_id": "dsc_records", "doc_id": "documents",
    "document_id": "documents", "template_id": "document_templates",
    "assigned_to": "users", "task_leader": "users", "task_manager": "users", "user_id": "users",
    "reassign_to": "users", "new_user_id": "users",
}


def owner_of(c, table, rid):
    """Returns (found, tenant_id, record). tenant_id None means shared or unknown."""
    c.execute("SAVEPOINT tg")
    try:
        c.execute(f"SELECT * FROM {table} WHERE id=%s", (rid,))   # table names come from the maps above
        r = row(c.fetchone())
        c.execute("RELEASE SAVEPOINT tg")
    except Exception:
        c.execute("ROLLBACK TO SAVEPOINT tg")
        return False, None, None
    if not r:
        return False, None, None
    if r.get("company_id"):
        c.execute("SELECT tenant_id FROM companies WHERE id=%s", (r["company_id"],))
        co = row(c.fetchone())
        if co and co.get("tenant_id"):
            return True, co["tenant_id"], r
    if r.get("tenant_id"):
        return True, r["tenant_id"], r
    for k in ("created_by", "user_id"):
        if r.get(k):
            c.execute("SELECT tenant_id FROM users WHERE id=%s", (r[k],))
            u = row(c.fetchone())
            if u and u.get("tenant_id"):
                return True, u["tenant_id"], r
    return True, None, r


def _targets():
    segs = (request.url_rule.rule if request.url_rule else "").split("/")
    args = request.view_args or {}
    for i, s in enumerate(segs):
        if not s.startswith("<"):
            continue
        name = s.strip("<>").split(":")[-1]
        val = args.get(name)
        if name in ("cid", "company_id"):
            yield "companies", val
        elif name == "entity_id":
            t = _ATTACH.get(str(args.get("entity_type")))
            if t:
                yield t, val
        elif segs[i - 1] in _SEGMENT:
            yield _SEGMENT[segs[i - 1]], val
    sources = [request.args, request.form]
    body = request.get_json(silent=True) if request.is_json else None
    if isinstance(body, dict):
        sources.append(body)
    for src in sources:
        for k, t in _FIELD.items():
            v = src.get(k)
            if v and isinstance(v, str):
                yield t, v


def blocked():
    """Returns an error response when a record belongs to another client, else None."""
    tid = getattr(g, "tenant_id", None)
    if not tid or getattr(g, "is_platform_admin", False):
        return None
    conn = get_db()
    try:
        c = conn.cursor()
        seen = set()
        for table, rid in _targets():
            if not rid or (table, rid) in seen:
                continue
            seen.add((table, rid))
            found, owner, rec = owner_of(c, table, rid)
            if not found:
                continue
            if owner != tid and (owner is not None or
                                 (table == "users" and rid in (request.view_args or {}).values())):
                return jsonify({"error": "Not found"}), 404
            if table == "document_templates" and rec.get("is_system") and \
                    request.method in ("PUT", "DELETE"):
                return jsonify({"error": "System templates are shared. Clone it and edit the copy."}), 403
    finally:
        conn.close()
    return None
