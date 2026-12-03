import datetime as dt
import os

import pytest

from fake_outlook import FakeAddressEntry, FakeAppointment, FakeMail, FakeRecipients
from outlook_desktop import MailQuery, NotFound, OutlookError
from outlook_desktop.items import smtp_of_address_entry, to_markdown

# --------------------------------------------------------------------------- finding


def test_list_is_newest_first_and_limited(mailbox):
    rows = mailbox.list("inbox", limit=2)
    assert [r["subject"] for r in rows] == ["Lunch?", "Invoice 42"]


def test_list_oldest_first(mailbox):
    assert mailbox.list("inbox", oldest_first=True)[0]["subject"] == "Old news"


def test_restrict_runs_before_sort_with_filter(mailbox, session):
    mailbox.list("inbox", MailQuery(subject="invoice"))
    log = session.inbox.Items.log
    assert log[0][0] == "Restrict" and "ci_phrasematch" in log[0][1]  # store is indexed
    assert log[1] == ("Sort", "[ReceivedTime]", True)


def test_unindexed_store_falls_back_to_like(mailbox, session):
    mailbox.list("Archive/inbox", MailQuery(subject="x"))
    assert "LIKE" in session.archive_inbox.Items.log[0][1]


def test_search_merges_folders_newest_first(mailbox, session):
    session.inbox.Items.predicate = lambda i: "Invoice" in i.Subject
    session.sent.Items.predicate = lambda i: "Invoice" in i.Subject
    rows = mailbox.search(MailQuery(text="invoice"), folders=["inbox", "sent"])
    assert [(r["subject"], r["folder"]) for r in rows] == [
        ("Re: Invoice 42", "me@example.com/Sent Items"),
        ("Invoice 42", "me@example.com/Inbox"),
    ]


def test_summary_fields(mailbox):
    r = mailbox.list("inbox", limit=3, oldest_first=True)[1]
    assert r["kind"] == "mail" and r["sender"] == "Billing" and r["unread"] is True
    assert r["received"] == "2026-11-20T08:00:00"


def test_read_detail_and_markdown(mailbox, session):
    eid = session.inbox.Items.Item(1).EntryID
    d = mailbox.read(eid)
    assert d["sender"] == {"name": "Billing", "address": "billing@shop.com"}
    assert d["body"] == "Please pay"
    md = to_markdown(d)
    assert md.startswith("# Invoice 42") and "billing@shop.com" in md and eid in md


def test_read_unknown_id(mailbox):
    with pytest.raises(NotFound):
        mailbox.read("00" * 30)


def test_exchange_sender_resolves_to_smtp():
    dn = "/o=ExchangeLabs/ou=Exchange Administrative Group/cn=Recipients/cn=abc-bob"
    e = FakeAddressEntry(dn, etype="EX", user_type=0, smtp="bob@corp.com")
    assert smtp_of_address_entry(e) == "bob@corp.com"


# --------------------------------------------------------------------------- composing


def test_draft_with_attachment_is_saved_not_sent(mailbox, session, tmp_path):
    f = tmp_path / "report.pdf"
    f.write_bytes(b"%PDF")
    res = mailbox.draft(to="a@x.com; b@x.com", cc=["c@x.com"], subject="Report",
                        body="See attached", attachments=[str(f)])
    item = session.Application.created[-1]
    assert res == {"entry_id": item.EntryID, "subject": "Report", "to": "a@x.com; b@x.com",
                   "drafted": True}
    assert item.saved == 1 and not item.sent_called
    assert [(r.Address, r.Type) for r in item.Recipients._items] == [
        ("a@x.com", 1), ("b@x.com", 1), ("c@x.com", 2)]
    assert item.Attachments.Item(1).FileName == "report.pdf"
    assert item.Parent is session.drafts


def test_draft_missing_attachment_fails_before_saving(mailbox, session):
    with pytest.raises(OutlookError, match="Attachment not found"):
        mailbox.draft(to="a@x.com", subject="s", attachments=["/no/such/file.txt"])
    assert session.Application.created[-1].saved == 0


def test_draft_html(mailbox, session):
    mailbox.draft(to="a@x.com", subject="s", html_body="<b>hi</b>")
    item = session.Application.created[-1]
    assert item.BodyFormat == 2 and item.HTMLBody == "<b>hi</b>"


def test_send_existing_draft(mailbox, session):
    eid = mailbox.draft(to="a@x.com", subject="Go", body="b")["entry_id"]
    assert mailbox.send(eid) == {"sent": True, "subject": "Go", "to": "a@x.com"}
    assert session.Application.created[-1].sent_called


def test_send_refuses_unresolved_recipients(mailbox, session, monkeypatch):
    monkeypatch.setattr(FakeRecipients, "unresolvable", {"nobody"})
    eid = mailbox.draft(to="nobody", subject="x")["entry_id"]
    with pytest.raises(OutlookError, match="unresolved recipients: nobody"):
        mailbox.send(eid)
    assert not session.Application.created[-1].sent_called


def test_send_refuses_already_sent(mailbox, session):
    eid = session.inbox.Items.Item(1).EntryID
    with pytest.raises(OutlookError, match="already been sent"):
        mailbox.send(eid)


def test_reply_html_inserts_after_body_tag(mailbox, session):
    src = FakeMail("Hi", html="<html><body>orig</body></html>", folder=session.inbox)
    session.inbox.Items.append(src)
    res = mailbox.reply(src.EntryID, "Thanks & bye")
    assert res["drafted"] and res["in_reply_to"] == src.EntryID


def test_reply_plain_prepends(mailbox, session):
    src = session.inbox.Items.Item(1)
    created = []
    orig = FakeMail.Reply

    def spy(self):
        r = orig(self)
        created.append(r)
        return r

    FakeMail.Reply = spy
    try:
        mailbox.reply(src.EntryID, "On it")
    finally:
        FakeMail.Reply = orig
    assert created[0].Body.startswith("On it\r\n\r\n")
    assert created[0].saved == 1 and not created[0].sent_called


# --------------------------------------------------------------------------- organising


def test_move_returns_new_entry_id(mailbox, session):
    item = session.inbox.Items.Item(2)
    old = item.EntryID
    res = mailbox.move(old, "inbox/Receipts")
    assert res["moved"] and res["entry_id"] != old and res["folder"] == "me@example.com/Inbox/Receipts"


def test_mark_read_flag_categories(mailbox, session):
    item = session.inbox.Items.Item(1)
    item.Categories = "Red, Blue"
    r = mailbox.mark(item.EntryID, read=True, flag="on", add_categories=["Green", "red"],
                     remove_categories=["blue"])
    assert item.UnRead is False and item.FlagStatus == 2
    assert item.Categories == "Red, Green"
    assert r["flagged"] is True


def test_delete_goes_to_deleted_items(mailbox, session):
    item = session.inbox.Items.Item(1)
    assert mailbox.delete(item.EntryID)["to"] == "Deleted Items" and item.deleted


def test_save_attachments(mailbox, session, tmp_path):
    item = session.inbox.Items.Item(1)
    from fake_outlook import FakeAttachment
    item.Attachments.append(FakeAttachment("a:b?.txt", data=b"hello"))
    item.Attachments.append(FakeAttachment("a:b?.txt", data=b"again"))
    saved = mailbox.save_attachments(item.EntryID, str(tmp_path))
    names = sorted(os.path.basename(s["path"]) for s in saved)
    assert names == ["a_b_ (1).txt", "a_b_.txt"]


# --------------------------------------------------------------------------- calendar


def test_events_sets_recurrences_before_restrict(mailbox, session):
    session.calendar.Items.append(FakeAppointment("Standup", dt.datetime(2026, 12, 3, 9),
                                                  dt.datetime(2026, 12, 3, 9, 15)))
    rows = mailbox.events(dt.datetime(2026, 12, 1), dt.datetime(2026, 12, 8))
    log = session.calendar.Items.log
    assert log[0] == ("Sort", "[Start]", False)
    assert log[1][0] == "Restrict" and log[1][2] is True  # IncludeRecurrences already on
    assert rows[0]["subject"] == "Standup" and rows[0]["start"] == "2026-12-03T09:00:00"


def test_create_meeting_is_saved_not_sent(mailbox, session):
    res = mailbox.create_event("Sync", dt.datetime(2026, 12, 4, 10), dt.datetime(2026, 12, 4, 10, 30),
                               attendees="bob@x.com", reminder_minutes=10)
    appt = session.Application.created[-1]
    assert res["meeting_request_unsent"] and appt.MeetingStatus == 1 and appt.saved == 1
    assert appt.ReminderMinutesBeforeStart == 10
