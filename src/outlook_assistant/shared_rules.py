from __future__ import annotations

import base64
import hashlib
import hmac
import json
from pathlib import Path
import sys
from typing import Any

from outlook_assistant.config import resolve_app_bundle_dir
from outlook_assistant.customer_resolver import extract_domain, normalize_email
from outlook_assistant.db import Database


def _derive_lookup_and_seed(match_type: str, match_value: str) -> tuple[str, bytes]:
    mt = match_type.strip().lower()
    mv = match_value.strip().lower().lstrip("@") if mt == "domain" else normalize_email(match_value)
    lookup_hash = hashlib.sha256(f"owa-shared-lookup-v1:{mt}:{mv}".encode("utf-8")).hexdigest()
    seal_seed = hashlib.sha256(f"owa-shared-seal-v1:{mt}:{mv}".encode("utf-8")).digest()
    return lookup_hash, seal_seed


def _xor_keystream(data: bytes, seed: bytes) -> bytes:
    n = len(data)
    blocks = (n + 31) // 32
    stream = b"".join(hashlib.sha256(seed + i.to_bytes(4, "big")).digest() for i in range(blocks))[:n]
    return bytes(a ^ b for a, b in zip(data, stream))


def seal_rule_entry(match_type: str, match_value: str, meta: dict[str, Any]) -> dict[str, str]:
    lookup_hash, seed = _derive_lookup_and_seed(match_type, match_value)
    raw = json.dumps(meta, ensure_ascii=False, separators=(",", ":"), sort_keys=True).encode("utf-8")
    mac = hmac.new(seed, raw, hashlib.sha256).hexdigest()[:24]
    ct = _xor_keystream(raw, seed)
    return {
        "k": lookup_hash,
        "m": mac,
        "p": base64.urlsafe_b64encode(ct).decode("ascii"),
    }


def unseal_rule_entry(match_type: str, match_value: str, entry: dict[str, str]) -> dict[str, Any] | None:
    _, seed = _derive_lookup_and_seed(match_type, match_value)
    try:
        ct = base64.urlsafe_b64decode(entry["p"].encode("ascii"))
        raw = _xor_keystream(ct, seed)
        expected_mac = hmac.new(seed, raw, hashlib.sha256).hexdigest()[:24]
        if not hmac.compare_digest(expected_mac, str(entry.get("m") or "")):
            return None
        return json.loads(raw.decode("utf-8"))
    except Exception:
        return None


def load_default_org_rules_path() -> Path | None:
    candidates: list[Path] = []
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(Path(meipass) / "rules" / "default_org_rules.json")
    bundle_dir = resolve_app_bundle_dir()
    candidates.extend(
        [
            bundle_dir / "rules" / "default_org_rules.json",
            bundle_dir / "_internal" / "rules" / "default_org_rules.json",
            Path(__file__).resolve().parents[2] / "rules" / "default_org_rules.json",
        ]
    )
    for c in candidates:
        if c.is_file():
            return c
    return None


def export_shared_org_rules_from_db(db: Database, dest_path: Path) -> int:
    """Export sealed, zero-plaintext organization & department rules from SQLite DB to JSON."""
    with db._lock:
        cust_rows = [
            dict(r)
            for r in db._conn.execute(
                """
                SELECT id, display_name, primary_domain, entity_type,
                       default_department, is_vip, ignore_sla
                FROM customers
                ORDER BY id ASC
                """
            ).fetchall()
        ]
        rule_rows = [
            dict(r)
            for r in db._conn.execute(
                """
                SELECT customer_id, match_type, match_value, department
                FROM customer_rules
                ORDER BY id ASC
                """
            ).fetchall()
        ]

    cust_by_id = {int(c["id"]): c for c in cust_rows}
    internal_domains = {
        str(c.get("primary_domain") or "").strip().lower()
        for c in cust_rows
        if c.get("entity_type") == "internal" and c.get("primary_domain")
    }
    for r in rule_rows:
        c = cust_by_id.get(int(r["customer_id"]))
        if c and c.get("entity_type") == "internal" and r.get("match_type") == "domain":
            internal_domains.add(str(r.get("match_value") or "").strip().lower())
    for d in list(internal_domains):
        if d.endswith(".cn"):
            internal_domains.add(d[:-3] + ".vn")
        elif d.endswith(".vn"):
            internal_domains.add(d[:-3] + ".cn")

    entries_by_key: dict[str, dict[str, str]] = {}

    # Ensure primary_domain of every organization is also exported as a domain rule
    for c in cust_rows:
        pdom = str(c.get("primary_domain") or "").strip().lower().lstrip("@")
        if pdom:
            meta = {
                "display_name": str(c.get("display_name") or pdom),
                "primary_domain": pdom,
                "entity_type": str(c.get("entity_type") or "customer"),
                "default_department": str(c.get("default_department") or ""),
                "department": "",
                "is_vip": int(bool(c.get("is_vip"))),
                "ignore_sla": int(bool(c.get("ignore_sla"))),
            }
            sealed = seal_rule_entry("domain", pdom, meta)
            entries_by_key[sealed["k"]] = sealed
            # If internal org has .cn/.vn sibling domain, include sibling domain too
            if meta["entity_type"] == "internal":
                for sib in sorted(internal_domains):
                    if sib:
                        sib_sealed = seal_rule_entry("domain", sib, meta)
                        entries_by_key.setdefault(sib_sealed["k"], sib_sealed)

    for r in rule_rows:
        c = cust_by_id.get(int(r["customer_id"]))
        if not c:
            continue
        mtype = str(r.get("match_type") or "").strip().lower()
        mval = str(r.get("match_value") or "").strip().lower()
        dept = str(r.get("department") or "").strip()
        if mtype not in ("domain", "email") or not mval:
            continue

        # Skip accidental internal email rule attached to an external customer with blank department
        if mtype == "email":
            em_dom = extract_domain(mval)
            if c.get("entity_type") != "internal" and em_dom in internal_domains:
                continue
            # Skip redundant blank-department email rule when its domain already matches primary_domain
            pdom = str(c.get("primary_domain") or "").strip().lower()
            if not dept and pdom and (em_dom == pdom or em_dom.startswith(pdom.split(".")[0] + ".")):
                continue

        meta = {
            "display_name": str(c.get("display_name") or ""),
            "primary_domain": str(c.get("primary_domain") or ""),
            "entity_type": str(c.get("entity_type") or "customer"),
            "default_department": str(c.get("default_department") or ""),
            "department": dept,
            "is_vip": int(bool(c.get("is_vip"))),
            "ignore_sla": int(bool(c.get("ignore_sla"))),
        }
        sealed = seal_rule_entry(mtype, mval, meta)
        entries_by_key[sealed["k"]] = sealed

    ordered_entries = [entries_by_key[k] for k in sorted(entries_by_key.keys())]
    dest_path.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "schema_version": 1,
        "description": "Privacy-sealed shared organization & department classification rules (zero plaintext emails/domains)",
        "entry_count": len(ordered_entries),
        "entries": ordered_entries,
    }
    dest_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return len(ordered_entries)


def try_auto_export_repo_shared_rules(db: Database, data_dir: Path | None = None) -> None:
    """When running from editable source repository against the real user profile, keep rules/default_org_rules.json synced."""
    if getattr(sys, "frozen", False):
        return
    from outlook_assistant.config import resolve_data_dir

    if data_dir is not None:
        try:
            if Path(data_dir).resolve() != resolve_data_dir().resolve():
                return
        except Exception:
            return
    repo_rules = Path(__file__).resolve().parents[2] / "rules" / "default_org_rules.json"
    if repo_rules.parent.is_dir():
        try:
            export_shared_org_rules_from_db(db, repo_rules)
        except Exception:
            pass


def _collect_distinct_mailbox_addresses_and_domains(db: Database) -> tuple[set[str], set[str]]:
    emails_set: set[str] = set()
    domains_set: set[str] = set()
    with db._lock:
        rows = db._conn.execute("SELECT sender_email, recipients_json FROM emails").fetchall()
        acc_rows = db._conn.execute("SELECT email_address FROM accounts").fetchall()

    for ar in acc_rows:
        em = normalize_email(str(ar["email_address"] or ""))
        if em:
            emails_set.add(em)
            dom = extract_domain(em)
            if dom:
                domains_set.add(dom)

    for r in rows:
        s_em = normalize_email(str(r["sender_email"] or ""))
        if s_em:
            emails_set.add(s_em)
            dom = extract_domain(s_em)
            if dom:
                domains_set.add(dom)
        raw_rec = r["recipients_json"]
        if raw_rec:
            try:
                rec_obj = json.loads(raw_rec)
                for bucket in ("to", "cc"):
                    for item in rec_obj.get(bucket) or []:
                        addr = normalize_email(str((item or {}).get("email") or ""))
                        if addr:
                            emails_set.add(addr)
                            dom = extract_domain(addr)
                            if dom:
                                domains_set.add(dom)
            except Exception:
                continue
    return emails_set, domains_set


def sync_shared_org_rules_with_db(db: Database, rules_path: Path | None = None) -> int:
    """Non-destructively unlock & merge shared organization/department rules matching addresses present in db."""
    target_path = rules_path or load_default_org_rules_path()
    if target_path is None or not target_path.is_file():
        return 0
    try:
        doc = json.loads(target_path.read_text(encoding="utf-8"))
    except Exception:
        return 0

    entries = doc.get("entries") or []
    if not entries:
        return 0

    entry_map: dict[str, dict[str, str]] = {
        str(e["k"]): e for e in entries if isinstance(e, dict) and e.get("k") and e.get("p")
    }
    if not entry_map:
        return 0

    seen_emails, seen_domains = _collect_distinct_mailbox_addresses_and_domains(db)
    if not seen_emails and not seen_domains:
        return 0

    with db._lock:
        existing_rules = {
            (str(r["match_type"]).lower(), str(r["match_value"]).lower()): (
                int(r["customer_id"]),
                str(r["department"] or ""),
            )
            for r in db._conn.execute("SELECT customer_id, match_type, match_value, department FROM customer_rules").fetchall()
        }
        excluded_pairs = {
            (int(r["customer_id"]), str(r["item_value"]).lower())
            for r in db._conn.execute(
                "SELECT customer_id, item_value FROM customer_excluded_candidates WHERE item_type = 'email'"
            ).fetchall()
        }

    unlocked_count = 0

    def _ensure_org(meta: dict[str, Any]) -> int:
        disp = str(meta.get("display_name") or "").strip()
        pdom = str(meta.get("primary_domain") or "").strip().lower()
        etype = str(meta.get("entity_type") or "customer").strip().lower()
        def_dept = str(meta.get("default_department") or "").strip()
        is_vip = bool(meta.get("is_vip"))
        cid = db.upsert_customer(
            display_name=disp,
            primary_domain=pdom,
            is_vip=is_vip,
            entity_type=etype,
            default_department=def_dept,
        )
        if meta.get("ignore_sla"):
            with db._lock:
                db._conn.execute("UPDATE customers SET ignore_sla = 1 WHERE id = ?", (cid,))
                db._conn.commit()
        return cid

    # 1. Unlock matching domain rules first
    for dom in sorted(seen_domains):
        lhash, _ = _derive_lookup_and_seed("domain", dom)
        ent = entry_map.get(lhash)
        if not ent:
            continue
        meta = unseal_rule_entry("domain", dom, ent)
        if not meta:
            continue
        unlocked_count += 1
        if ("domain", dom) in existing_rules:
            continue
        cid = _ensure_org(meta)
        db.add_customer_rule(cid, "domain", dom, str(meta.get("department") or ""))
        existing_rules[("domain", dom)] = (cid, str(meta.get("department") or ""))

    # 2. Unlock matching individual email -> department rules (preserving any existing user overrides!)
    for em in sorted(seen_emails):
        lhash, _ = _derive_lookup_and_seed("email", em)
        ent = entry_map.get(lhash)
        if not ent:
            continue
        meta = unseal_rule_entry("email", em, ent)
        if not meta:
            continue
        unlocked_count += 1
        if ("email", em) in existing_rules:
            continue
        cid = _ensure_org(meta)
        if (cid, em) in excluded_pairs:
            continue
        db.add_customer_rule(cid, "email", em, str(meta.get("department") or ""))
        existing_rules[("email", em)] = (cid, str(meta.get("department") or ""))

    return unlocked_count
