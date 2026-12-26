from __future__ import annotations

from dataclasses import dataclass, field
import re

from outlook_assistant.db import Database

PUBLIC_FREEMAIL_DOMAINS = {
    "gmail.com",
    "googlemail.com",
    "yahoo.com",
    "yahoo.com.vn",
    "yahoo.co.jp",
    "hotmail.com",
    "outlook.com",
    "outlook.com.vn",
    "live.com",
    "msn.com",
    "icloud.com",
    "me.com",
    "aol.com",
    "proton.me",
    "protonmail.com",
    "zalo.me",
    "qq.com",
    "163.com",
    "126.com",
    "naver.com",
    "daum.net",
    "hanmail.net",
    "yandex.com",
    "yandex.ru",
    "mail.ru",
}

_MULTI_PART_TLDS = (
    ".com.vn",
    ".net.vn",
    ".org.vn",
    ".edu.vn",
    ".gov.vn",
    ".co.jp",
    ".ne.jp",
    ".or.jp",
    ".co.kr",
    ".co.uk",
    ".com.cn",
    ".com.tw",
    ".com.hk",
    ".com.sg",
    ".com.au",
)

_EMAIL_EXTRACT_RE = re.compile(r"([a-zA-Z0-9_.+\-]+@[a-zA-Z0-9\-]+\.[a-zA-Z0-9.\-]+)")


def normalize_email(raw: str) -> str:
    if not raw:
        return ""
    m = _EMAIL_EXTRACT_RE.search(raw.strip())
    return m.group(1).lower() if m else ""


def extract_domain(email_addr: str) -> str:
    norm = normalize_email(email_addr)
    if "@" not in norm:
        return ""
    return norm.split("@", 1)[1].lower()


def pretty_company_name_from_domain(domain: str) -> str:
    dom = domain.strip().lower().lstrip("@")
    for suffix in _MULTI_PART_TLDS:
        if dom.endswith(suffix) and len(dom) > len(suffix):
            dom = dom[: -len(suffix)]
            break
    else:
        if "." in dom:
            dom = dom.rsplit(".", 1)[0]
    parts = [p for p in re.split(r"[\-_.]", dom) if p and p not in {"mail", "smtp", "mx", "corp"}]
    if not parts:
        return domain.upper()
    return " ".join(parts).upper()


@dataclass
class ResolvedMailIdentity:
    direction: str  # "inbound" | "outbound" | "outbound_teammate" | "internal"
    is_direct_to_me: bool
    customer_id: int | None
    external_emails: list[str] = field(default_factory=list)
    department: str = ""
    entity_type: str = "customer"


def classify_participants_and_resolve_customer(
    db: Database,
    sender_email: str,
    sender_name: str,
    to_list: list[dict[str, str]],
    cc_list: list[dict[str, str]],
    subject: str,
    my_emails: list[str],
    internal_domains: list[str],
    folder_role: str = "",
    _preloaded_rules: list[dict] | None = None,
    _preloaded_internal_domains: list[str] | None = None,
) -> ResolvedMailIdentity:
    effective_my_list = my_emails if my_emails else db.get_active_user_emails()
    my_set = {normalize_email(e) for e in effective_my_list if normalize_email(e)}
    s_email_pre = normalize_email(sender_email)
    if folder_role == "sent" and s_email_pre:
        my_set.add(s_email_pre)
    internal_doms = {d.strip().lower().lstrip("@") for d in internal_domains if d.strip()}
    for me in my_set:
        dom = extract_domain(me)
        if dom and dom not in PUBLIC_FREEMAIL_DOMAINS:
            internal_doms.add(dom)

    rules = _preloaded_rules if _preloaded_rules is not None else db.list_customer_rules()
    int_org_doms = (
        _preloaded_internal_domains
        if _preloaded_internal_domains is not None
        else db.list_internal_org_domains()
    )
    for d_int in int_org_doms:
        if d_int and d_int not in PUBLIC_FREEMAIL_DOMAINS:
            internal_doms.add(d_int)
    internal_rule_emails: set[str] = set()
    for r_item in rules:
        if str(r_item.get("entity_type") or "customer") == "internal":
            if r_item["match_type"] == "domain" and r_item["match_value"] and r_item["match_value"] not in PUBLIC_FREEMAIL_DOMAINS:
                internal_doms.add(str(r_item["match_value"]).lower().lstrip("@"))
            elif r_item["match_type"] == "email" and r_item["match_value"]:
                internal_rule_emails.add(str(r_item["match_value"]).lower())

    def is_mine(addr: str) -> bool:
        return bool(addr and addr in my_set)

    def is_internal(addr: str) -> bool:
        if not addr:
            return False
        if is_mine(addr) or addr in internal_rule_emails:
            return True
        dom = extract_domain(addr)
        return bool(dom and dom in internal_doms)

    s_email = normalize_email(sender_email)
    to_parsed = [(normalize_email(r.get("email", "")), (r.get("name") or "").strip()) for r in (to_list or [])]
    cc_parsed = [(normalize_email(r.get("email", "")), (r.get("name") or "").strip()) for r in (cc_list or [])]

    all_participants: list[tuple[str, str]] = []
    if s_email:
        all_participants.append((s_email, (sender_name or "").strip()))
    all_participants.extend([(e, n) for e, n in to_parsed if e])
    all_participants.extend([(e, n) for e, n in cc_parsed if e])

    external_participants = [(e, n) for e, n in all_participants if not is_internal(e)]
    external_emails = list(dict.fromkeys(e for e, _ in external_participants))

    # Determine direction
    if is_mine(s_email) or folder_role == "sent":
        if external_participants or (folder_role == "sent" and (to_list or cc_list) and not all(is_internal(e) for e, _ in to_parsed + cc_parsed if e)):
            direction = "outbound"
        elif folder_role == "sent" and any(not e for e, _ in to_parsed + cc_parsed):
            # Unhydrated Sent item where recipients only have display names so far
            direction = "outbound"
        else:
            direction = "internal"
    elif is_internal(s_email):
        direction = "outbound_teammate" if external_participants else "internal"
    else:
        direction = "inbound"

    # Direct-to-me check
    if not my_set:
        is_direct_to_me = direction == "inbound"
    else:
        to_emails_set = {e for e, _ in to_parsed if e}
        if to_emails_set:
            is_direct_to_me = bool(to_emails_set & my_set)
        else:
            # Display-name fallback for unhydrated headers without SMTP addresses:
            # Only treat as direct-to-me if a display name in To matches one of my_emails / local-parts
            my_tokens = set(my_set) | {me.split("@", 1)[0].lower() for me in my_set if "@" in me}
            to_names_low = " ; ".join(n.lower() for _, n in to_parsed if n)
            is_direct_to_me = any(tok and tok in to_names_low for tok in my_tokens) if to_names_low else False

    # 1. Separate external (customer/supplier) rules from internal-organization colleague rules
    subj_lower = (subject or "").lower()
    all_emails_list = [e for e, _ in all_participants if e]
    non_mine_emails = [e for e in all_emails_list if not is_mine(e)] or all_emails_list

    ext_rules = [r for r in rules if str(r.get("entity_type") or "customer") != "internal"]
    int_rules = [r for r in rules if str(r.get("entity_type") or "customer") == "internal"]

    # Purely internal email (no external counterparties at all): resolve against internal colleague/department rules
    if direction == "internal" or not external_participants:
        matched_int_subj = next(
            (r for r in int_rules if r["match_type"] == "subject_keyword" and r["match_value"] and r["match_value"] in subj_lower),
            None,
        )
        int_subj_dept = str((matched_int_subj or {}).get("department") or "")
        sender_pool = [s_email] if (s_email and not is_mine(s_email)) else []
        for pool in (sender_pool, non_mine_emails, all_emails_list):
            if not pool:
                continue
            for rule in int_rules:
                if rule["match_type"] == "email" and rule["match_value"] in pool:
                    cid = int(rule["customer_id"])
                    dept = str(rule.get("department") or int_subj_dept or rule.get("customer_default_department") or "")
                    return ResolvedMailIdentity("internal", is_direct_to_me, cid, [], department=dept, entity_type="internal")

        if matched_int_subj is not None:
            cid = int(matched_int_subj["customer_id"])
            dept = str(matched_int_subj.get("department") or matched_int_subj.get("customer_default_department") or "")
            return ResolvedMailIdentity("internal", is_direct_to_me, cid, [], department=dept, entity_type="internal")

        int_cand_doms = [extract_domain(e) for e in ([s_email] + non_mine_emails + all_emails_list) if extract_domain(e)]
        for rule in int_rules:
            if rule["match_type"] == "domain" and rule["match_value"] in int_cand_doms:
                cid = int(rule["customer_id"])
                dept = str(int_subj_dept or rule.get("department") or rule.get("customer_default_department") or "")
                return ResolvedMailIdentity("internal", is_direct_to_me, cid, [], department=dept, entity_type="internal")

        for d_cand in int_cand_doms:
            int_cid = db.find_customer_by_domain(d_cand)
            if int_cid is not None:
                c_obj = db.get_customer(int_cid)
                c_dept = str((c_obj or {}).get("default_department") or "")
                return ResolvedMailIdentity("internal", is_direct_to_me, int_cid, [], department=c_dept, entity_type="internal")
        return ResolvedMailIdentity("internal", is_direct_to_me, None, [], department="", entity_type="internal")

    # External counterparty email (Customer / Supplier): NEVER allow internal colleague rules to hijack it!
    matched_subject_dept = ""
    matched_subject_rule = None
    for rule in ext_rules:
        if rule["match_type"] == "subject_keyword" and rule["match_value"] and rule["match_value"] in subj_lower:
            matched_subject_rule = rule
            if rule.get("department"):
                matched_subject_dept = str(rule["department"])
            break

    for rule in ext_rules:
        if rule["match_type"] == "email" and rule["match_value"] in external_emails:
            cid = int(rule["customer_id"])
            etype = str(rule.get("entity_type") or "customer")
            dept = str(rule.get("department") or matched_subject_dept or rule.get("customer_default_department") or "")
            return ResolvedMailIdentity(direction, is_direct_to_me, cid, external_emails, department=dept, entity_type=etype)

    if matched_subject_rule is not None:
        cid = int(matched_subject_rule["customer_id"])
        etype = str(matched_subject_rule.get("entity_type") or "customer")
        dept = str(matched_subject_rule.get("department") or matched_subject_rule.get("customer_default_department") or "")
        return ResolvedMailIdentity(direction, is_direct_to_me, cid, external_emails, department=dept, entity_type=etype)

    ext_domains = [extract_domain(e) for e in external_emails if extract_domain(e)]
    for rule in ext_rules:
        if rule["match_type"] == "domain" and rule["match_value"] in ext_domains:
            cid = int(rule["customer_id"])
            etype = str(rule.get("entity_type") or "customer")
            dept = str(matched_subject_dept or rule.get("department") or rule.get("customer_default_department") or "")
            return ResolvedMailIdentity(direction, is_direct_to_me, cid, external_emails, department=dept, entity_type=etype)

    # 2. Pick primary external counterparty
    if direction == "inbound" and s_email and not is_internal(s_email):
        primary_email, primary_name = s_email, (sender_name or "").strip()
    else:
        primary_email, primary_name = external_participants[0]

    primary_dom = extract_domain(primary_email)
    if primary_dom in PUBLIC_FREEMAIL_DOMAINS:
        label = f"{primary_name} ({primary_email})" if primary_name and primary_name.lower() != primary_email else primary_email
        cust_id = db.upsert_customer(display_name=label, primary_domain="")
        db.add_customer_rule(cust_id, "email", primary_email)
        return ResolvedMailIdentity(direction, is_direct_to_me, cust_id, external_emails)

    existing_dom_cust = db.find_customer_by_domain(primary_dom, exclude_internal=True)
    if existing_dom_cust is not None:
        c_obj = db.get_customer(existing_dom_cust) or {}
        etype = str(c_obj.get("entity_type") or "customer")
        c_dept = str(matched_subject_dept or c_obj.get("default_department") or "")
        return ResolvedMailIdentity(direction, is_direct_to_me, existing_dom_cust, external_emails, department=c_dept, entity_type=etype)

    company_label = pretty_company_name_from_domain(primary_dom)
    cust_id = db.upsert_customer(display_name=company_label, primary_domain=primary_dom)
    db.add_customer_rule(cust_id, "domain", primary_dom)
    return ResolvedMailIdentity(direction, is_direct_to_me, cust_id, external_emails, department=matched_subject_dept)


def reapply_all_classification_rules(db: Database, my_emails: list[str], internal_domains: list[str]) -> int:
    """Re-classify all stored emails against current Customer / Supplier / Internal & Department rules."""
    import json
    from outlook_assistant.followup_tracker import normalize_thread_key

    effective_my_emails = db.get_active_user_emails(my_emails)
    with db._lock:
        valid_cust_ids = {
            int(r["id"]) for r in db._conn.execute("SELECT id FROM customers").fetchall()
        }
        rows = db._conn.execute(
            "SELECT id, folder_id, subject, sender_name, sender_email, recipients_json, direction, customer_id, department, COALESCE(manual_customer_lock, 0) AS manual_lock FROM emails"
        ).fetchall()

    updated = 0
    for r in rows:
        try:
            recips = json.loads(r["recipients_json"] or "{}")
        except Exception:
            recips = {}
        folder_role = "sent" if (r["direction"] == "outbound" or r["folder_id"] == "local_sent") else ""
        ident = classify_participants_and_resolve_customer(
            db=db,
            sender_email=str(r["sender_email"] or ""),
            sender_name=str(r["sender_name"] or ""),
            to_list=recips.get("to") or [],
            cc_list=recips.get("cc") or [],
            subject=str(r["subject"] or ""),
            my_emails=effective_my_emails,
            internal_domains=internal_domains,
            folder_role=folder_role,
        )
        is_locked = int(r["manual_lock"] or 0) == 1 and r["customer_id"] is not None and int(r["customer_id"]) in valid_cust_ids
        eff_cid = int(r["customer_id"]) if is_locked else ident.customer_id
        eff_dept = (str(r["department"] or "") or ident.department) if is_locked else ident.department
        new_tkey = normalize_thread_key(str(r["subject"] or ""), eff_cid)
        with db._lock:
            db._conn.execute(
                """
                UPDATE emails
                SET customer_id = ?, department = ?, direction = ?, is_direct_to_me = ?, thread_key = ?
                WHERE id = ?
                """,
                (
                    eff_cid,
                    eff_dept,
                    ident.direction if not is_locked else str(r["direction"]),
                    int(ident.is_direct_to_me),
                    new_tkey,
                    int(r["id"]),
                ),
            )
        updated += 1
    with db._lock:
        db._conn.commit()
    db.harvest_contacts_from_emails(my_emails)
    return updated


def merge_customers(db: Database, target_customer_id: int, source_customer_id: int) -> None:
    if target_customer_id == source_customer_id:
        return
    src = db.get_customer(source_customer_id)
    tgt = db.get_customer(target_customer_id)
    if not src or not tgt:
        return

    from outlook_assistant.followup_tracker import normalize_thread_key

    with db._lock:
        db._conn.execute(
            "UPDATE emails SET customer_id = ? WHERE customer_id = ?",
            (target_customer_id, source_customer_id),
        )
        moved_rows = db._conn.execute(
            "SELECT id, subject FROM emails WHERE customer_id = ?",
            (target_customer_id,),
        ).fetchall()
        for mr in moved_rows:
            new_tkey = normalize_thread_key(str(mr["subject"] or ""), target_customer_id)
            db._conn.execute("UPDATE emails SET thread_key = ? WHERE id = ?", (new_tkey, int(mr["id"])))
        db._conn.execute(
            "UPDATE tasks SET customer_id = ? WHERE customer_id = ?",
            (target_customer_id, source_customer_id),
        )
        db._conn.execute(
            "UPDATE contacts SET customer_id = ? WHERE customer_id = ?",
            (target_customer_id, source_customer_id),
        )
        db._conn.execute(
            "UPDATE contact_groups SET customer_id = ? WHERE customer_id = ?",
            (target_customer_id, source_customer_id),
        )
        src_rules = db._conn.execute(
            "SELECT match_type, match_value, department FROM customer_rules WHERE customer_id = ?",
            (source_customer_id,),
        ).fetchall()
        for r in src_rules:
            db._conn.execute(
                """
                INSERT INTO customer_rules(customer_id, match_type, match_value, department)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(match_type, match_value) DO UPDATE SET
                    customer_id = excluded.customer_id,
                    department = COALESCE(NULLIF(excluded.department, ''), customer_rules.department)
                """,
                (target_customer_id, r["match_type"], r["match_value"], r["department"] or ""),
            )
        if src.get("primary_domain"):
            db._conn.execute(
                """
                INSERT INTO customer_rules(customer_id, match_type, match_value)
                VALUES (?, 'domain', ?)
                ON CONFLICT(match_type, match_value) DO UPDATE SET customer_id = excluded.customer_id
                """,
                (target_customer_id, src["primary_domain"].lower()),
            )
        db._conn.execute("DELETE FROM customers WHERE id = ?", (source_customer_id,))
        db._conn.commit()
