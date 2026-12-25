from __future__ import annotations

from datetime import datetime, timedelta, timezone
from pathlib import Path

from outlook_assistant.business_hours import WorkingSchedule, add_working_hours, working_hours_elapsed
from outlook_assistant.config import AppSettings
from outlook_assistant.customer_resolver import (
    classify_participants_and_resolve_customer,
    merge_customers,
)
from outlook_assistant.db import Database
from outlook_assistant.followup_tracker import (
    normalize_thread_key,
    recompute_thread_states_and_sla_tasks,
)
from outlook_assistant.models import RawMailHeader

TZ_VN = timezone(timedelta(hours=7))


def test_public_freemail_isolated_while_corporate_domains_grouped(tmp_path: Path) -> None:
    db = Database(tmp_path / "assistant.db")
    my_emails = ["me@mycompany.vn"]
    internal_domains = ["mycompany.vn"]

    # Two distinct Gmail users must NOT merge into one "GMAIL" customer
    res_alice = classify_participants_and_resolve_customer(
        db=db,
        sender_email="alice.nguyen@gmail.com",
        sender_name="Alice Nguyen",
        to_list=[{"name": "Me", "email": "me@mycompany.vn"}],
        cc_list=[],
        subject="Hỏi báo giá",
        my_emails=my_emails,
        internal_domains=internal_domains,
    )
    res_bob = classify_participants_and_resolve_customer(
        db=db,
        sender_email="bob.tran@gmail.com",
        sender_name="Bob Tran",
        to_list=[{"name": "Me", "email": "me@mycompany.vn"}],
        cc_list=[],
        subject="Đặt hàng mới",
        my_emails=my_emails,
        internal_domains=internal_domains,
    )
    assert res_alice.customer_id is not None
    assert res_bob.customer_id is not None
    assert res_alice.customer_id != res_bob.customer_id

    # Two different contacts from corporate domain @pioneer-global.co.jp MUST group together
    res_p1 = classify_participants_and_resolve_customer(
        db=db,
        sender_email="tanaka@pioneer-global.co.jp",
        sender_name="Tanaka",
        to_list=[{"name": "Me", "email": "me@mycompany.vn"}],
        cc_list=[],
        subject="PO 100",
        my_emails=my_emails,
        internal_domains=internal_domains,
    )
    res_p2 = classify_participants_and_resolve_customer(
        db=db,
        sender_email="me@mycompany.vn",
        sender_name="Me",
        to_list=[{"name": "Suzuki", "email": "suzuki@pioneer-global.co.jp"}],
        cc_list=[],
        subject="RE: PO 100",
        my_emails=my_emails,
        internal_domains=internal_domains,
    )
    assert res_p1.customer_id == res_p2.customer_id
    assert res_p1.direction == "inbound"
    assert res_p2.direction == "outbound"

    # Subject keyword rule maps forwarder email to Pioneer customer
    db.add_customer_rule(res_p1.customer_id, "subject_keyword", "pioneer-po")
    res_fwd = classify_participants_and_resolve_customer(
        db=db,
        sender_email="ops@dhl-logistics.example",
        sender_name="DHL Booking",
        to_list=[{"name": "Me", "email": "me@mycompany.vn"}],
        cc_list=[],
        subject="Booking confirmation for PIONEER-PO 889",
        my_emails=my_emails,
        internal_domains=internal_domains,
    )
    assert res_fwd.customer_id == res_p1.customer_id

    # Manual merge merges Bob into Alice cleanly
    merge_customers(db, target_customer_id=res_alice.customer_id, source_customer_id=res_bob.customer_id)
    assert db.get_customer(res_bob.customer_id) is None


def test_working_hours_pauses_over_sunday_and_overnight() -> None:
    sched = WorkingSchedule(enabled=True, start_hm=(8, 0), end_hm=(17, 30), work_days={0, 1, 2, 3, 4, 5})
    sat_late = datetime(2026, 12, 26, 17, 0, tzinfo=TZ_VN)  # Saturday 17:00 (30m left on Saturday)
    sun_noon = datetime(2026, 12, 27, 12, 0, tzinfo=TZ_VN)  # Sunday 12:00 (non-working day)
    mon_noon = datetime(2026, 12, 28, 12, 0, tzinfo=TZ_VN)  # Monday 12:00 (0.5h Sat + 4.0h Mon = 4.5h)

    assert working_hours_elapsed(sat_late, sun_noon, sched) == 0.5
    assert working_hours_elapsed(sat_late, mon_noon, sched) == 4.5

    due_dt = add_working_hours(sat_late, 4.0, sched)
    # 0.5h Saturday (17:00->17:30) + 3.5h Monday (08:00->11:30)
    assert due_dt == datetime(2026, 12, 28, 11, 30, tzinfo=TZ_VN)


def test_teammate_reply_clears_unreplied_and_cc_only_does_not_false_alarm(tmp_path: Path) -> None:
    db = Database(tmp_path / "assistant.db")
    acc_id = db.upsert_account("Classic", "classic_com", "me@mycompany.vn", {}, "")
    settings = AppSettings(
        my_emails=["me@mycompany.vn"],
        internal_domains=["mycompany.vn"],
        default_sla_reply_hours=4.0,
        default_followup_hours=24.0,
        alert_on_cc=False,
        use_business_hours=True,
    )

    # 1. Customer sends direct question at Mon 08:30
    ident1 = classify_participants_and_resolve_customer(
        db,
        "buyer@acme-client.com",
        "Buyer",
        [{"name": "Me", "email": "me@mycompany.vn"}],
        [{"name": "Colleague", "email": "teammate@mycompany.vn"}],
        "Urgent quotation #77",
        settings.my_emails,
        settings.internal_domains,
    )
    tkey = normalize_thread_key("Urgent quotation #77", ident1.customer_id)
    e1 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="m1",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f1",
            entry_id="e1",
            internet_msg_id="<m1@acme>",
            in_reply_to="",
            conversation_topic="Urgent quotation #77",
            subject="Urgent quotation #77",
            sender_name="Buyer",
            sender_email="buyer@acme-client.com",
            to_recipients=[{"name": "Me", "email": "me@mycompany.vn"}],
            cc_recipients=[{"name": "Colleague", "email": "teammate@mycompany.vn"}],
            received_at_iso="2026-12-28T08:30:00+07:00",
        ),
        ident1.customer_id,
        ident1.direction,
        ident1.is_direct_to_me,
        tkey,
    )
    db.save_email_analysis(e1, "analyzed", "Khách hỏi báo giá", "quotation_order", "high", [], "", needs_user_reply=True)

    # At Mon 13:30 (5 working hours elapsed > 4h SLA) -> marked unreplied + reply_sla task created!
    recompute_thread_states_and_sla_tasks(db, settings, datetime(2026, 12, 28, 13, 30, tzinfo=TZ_VN))
    assert db.get_email(e1)["reply_state"] == "unreplied"
    open_sla = db.list_tasks(status_filter="open", task_type="reply_sla")
    assert len(open_sla) == 1

    # 2. Teammate replies to customer at Mon 13:45 (lands in user's Inbox via CC!)
    ident2 = classify_participants_and_resolve_customer(
        db,
        "teammate@mycompany.vn",
        "Colleague",
        [{"name": "Buyer", "email": "buyer@acme-client.com"}],
        [{"name": "Me", "email": "me@mycompany.vn"}],
        "RE: Urgent quotation #77",
        settings.my_emails,
        settings.internal_domains,
    )
    assert ident2.direction == "outbound_teammate"
    db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="m2",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f1",
            entry_id="e2",
            internet_msg_id="<m2@mycompany>",
            in_reply_to="<m1@acme>",
            conversation_topic="Urgent quotation #77",
            subject="RE: Urgent quotation #77",
            sender_name="Colleague",
            sender_email="teammate@mycompany.vn",
            to_recipients=[{"name": "Buyer", "email": "buyer@acme-client.com"}],
            cc_recipients=[{"name": "Me", "email": "me@mycompany.vn"}],
            received_at_iso="2026-12-28T13:45:00+07:00",
        ),
        ident2.customer_id,
        ident2.direction,
        ident2.is_direct_to_me,
        tkey,
    )

    # Recompute -> thread is now teammate_replied and SLA task auto-completed!
    recompute_thread_states_and_sla_tasks(db, settings, datetime(2026, 12, 28, 14, 0, tzinfo=TZ_VN))
    assert db.get_email(e1)["reply_state"] == "teammate_replied"
    assert db.list_tasks(status_filter="open", task_type="reply_sla") == []

    # 3. CC-only email from customer does NOT trigger unreplied when alert_on_cc is False
    ident_cc = classify_participants_and_resolve_customer(
        db,
        "buyer@acme-client.com",
        "Buyer",
        [{"name": "Colleague", "email": "teammate@mycompany.vn"}],
        [{"name": "Me", "email": "me@mycompany.vn"}],
        "FYI shipping notice",
        settings.my_emails,
        settings.internal_domains,
    )
    assert ident_cc.is_direct_to_me is False
    e_cc = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="m-cc",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f1",
            entry_id="e-cc",
            internet_msg_id="<mcc@acme>",
            in_reply_to="",
            conversation_topic="FYI shipping notice",
            subject="FYI shipping notice",
            sender_name="Buyer",
            sender_email="buyer@acme-client.com",
            to_recipients=[{"name": "Colleague", "email": "teammate@mycompany.vn"}],
            cc_recipients=[{"name": "Me", "email": "me@mycompany.vn"}],
            received_at_iso="2026-12-28T08:00:00+07:00",
        ),
        ident_cc.customer_id,
        ident_cc.direction,
        ident_cc.is_direct_to_me,
        normalize_thread_key("FYI shipping notice", ident_cc.customer_id),
    )
    db.save_email_analysis(e_cc, "analyzed", "FYI", "shipping_docs", "normal", [], "", needs_user_reply=True)
    recompute_thread_states_and_sla_tasks(db, settings, datetime(2026, 12, 28, 16, 0, tzinfo=TZ_VN))
    assert db.get_email(e_cc)["reply_state"] != "unreplied"
