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
) -> ResolvedMailIdentity:
    my_set = {normalize_email(e) for e in my_emails if normalize_email(e)}
    internal_doms = {d.strip().lower().lstrip("@") for d in internal_domains if d.strip()}
    for me in my_set:
        dom = extract_domain(me)
        if dom and dom not in PUBLIC_FREEMAIL_DOMAINS:
            internal_doms.add(dom)

    def is_mine(addr: str) -> bool:
        return bool(addr and addr in my_set)

    def is_internal(addr: str) -> bool:
        if not addr:
            return False
        if is_mine(addr):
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

    # 1. Check explicit customer_rules first (subject_keyword -> email -> domain)
    rules = db.list_customer_rules()
    subj_lower = (subject or "").lower()
    for rule in rules:
        if rule["match_type"] == "subject_keyword" and rule["match_value"] and rule["match_value"] in subj_lower:
            return ResolvedMailIdentity(direction, is_direct_to_me, int(rule["customer_id"]), external_emails)

    for rule in rules:
        if rule["match_type"] == "email" and rule["match_value"] in external_emails:
            return ResolvedMailIdentity(direction, is_direct_to_me, int(rule["customer_id"]), external_emails)

    ext_domains = [extract_domain(e) for e in external_emails if extract_domain(e)]
    for rule in rules:
        if rule["match_type"] == "domain" and rule["match_value"] in ext_domains:
            return ResolvedMailIdentity(direction, is_direct_to_me, int(rule["customer_id"]), external_emails)

    if direction == "internal" or not external_participants:
        return ResolvedMailIdentity(direction, is_direct_to_me, None, external_emails)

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

    existing_dom_cust = db.find_customer_by_domain(primary_dom)
    if existing_dom_cust is not None:
        return ResolvedMailIdentity(direction, is_direct_to_me, existing_dom_cust, external_emails)

    company_label = pretty_company_name_from_domain(primary_dom)
    cust_id = db.upsert_customer(display_name=company_label, primary_domain=primary_dom)
    db.add_customer_rule(cust_id, "domain", primary_dom)
    return ResolvedMailIdentity(direction, is_direct_to_me, cust_id, external_emails)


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
        src_rules = db._conn.execute(
            "SELECT match_type, match_value FROM customer_rules WHERE customer_id = ?",
            (source_customer_id,),
        ).fetchall()
        for r in src_rules:
            db._conn.execute(
                """
                INSERT INTO customer_rules(customer_id, match_type, match_value)
                VALUES (?, ?, ?)
                ON CONFLICT(match_type, match_value) DO UPDATE SET customer_id = excluded.customer_id
                """,
                (target_customer_id, r["match_type"], r["match_value"]),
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
