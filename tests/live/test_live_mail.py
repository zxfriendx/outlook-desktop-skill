"""Live tests: OUTLOOK_LIVE=1 pytest tests/live -v"""

import datetime as dt
import os

import pytest

from outlook_desktop import MailQuery
from outlook_desktop.constants import PR_MESSAGE_DELIVERY_TIME

OL_POST_ITEM = 6


def _seed(folder, subject, body):
    """Create a *received-looking* message inside ``folder``.

    Don't use ``Items.Add(olMailItem)`` for this: a new MailItem is an unsent
    draft, it is saved to the *default store's Drafts* (not the target folder),
    has no received time and can't be flagged. A Post item is saved in place;
    re-classing it to IPM.Note and stamping a delivery time makes it behave like
    received mail."""
    m = folder.Items.Add(OL_POST_ITEM)
    m.Subject = subject
    m.Body = body
    m.MessageClass = "IPM.Note"
    pa = m.PropertyAccessor
    pa.SetProperty(PR_MESSAGE_DELIVERY_TIME, pa.LocalTimeToUTC(dt.datetime.now()))
    m.Save()
    return m


def test_doctor_sees_classic():
    from outlook_desktop.variant import detect

    a = detect()
    assert a.com_available, a.warnings


def test_scratch_store_is_listed(client, scratch_store):
    assert scratch_store[2] in [s.name for s in client.stores()]


def test_folder_path_resolution(client, scratch_folder):
    folder, path = scratch_folder
    assert client.folder(path).EntryID == folder.EntryID
    assert client.folder(path.replace("/", "\\")).EntryID == folder.EntryID


def test_list_and_substring_search(mailbox, scratch_folder):
    folder, path = scratch_folder
    _seed(folder, "Quarterly zebra budget", "numbers inside")
    _seed(folder, "Lunch plans", "the zebra cafe")
    _seed(folder, "Unrelated", "nothing")
    assert len(mailbox.list(path)) == 3
    # A brand-new PST isn't indexed yet, so force substring matching.
    hits = mailbox.list(path, MailQuery(text="zebra", indexed=False))
    assert sorted(h["subject"] for h in hits) == ["Lunch plans", "Quarterly zebra budget"]
    hits = mailbox.list(path, MailQuery(subject="zebra", indexed=False))
    assert [h["subject"] for h in hits] == ["Quarterly zebra budget"]


def test_date_filter_is_timezone_correct(mailbox, scratch_folder):
    folder, path = scratch_folder
    _seed(folder, "Just now", "x")
    now = dt.datetime.now()
    assert mailbox.list(path, MailQuery(since=now - dt.timedelta(minutes=10)))
    assert not mailbox.list(path, MailQuery(since=now + dt.timedelta(minutes=10)))


def test_draft_with_attachment_roundtrip(mailbox, client, scratch_folder, tmp_path):
    folder, path = scratch_folder
    att = tmp_path / "live-attachment.txt"
    att.write_text("payload-123", encoding="utf-8")
    res = mailbox.draft(to="someone@example.com", subject="live draft", body="Body\nline 2",
                        attachments=[str(att)])
    # Move it out of the real Drafts folder straight away.
    moved = mailbox.move(res["entry_id"], path)
    d = mailbox.read(moved["entry_id"])
    assert d["subject"] == "live draft" and d.get("draft") is True
    assert d["to"][0]["address"] == "someone@example.com"
    assert [a["name"] for a in d["attachments"]] == ["live-attachment.txt"]
    saved = mailbox.save_attachments(moved["entry_id"], str(tmp_path / "out"))
    assert open(saved[0]["path"], encoding="utf-8").read() == "payload-123"


def test_mark_and_categories(mailbox, scratch_folder):
    folder, path = scratch_folder
    m = _seed(folder, "flag me", "x")
    r = mailbox.mark(m.EntryID, flag="on", add_categories=["odt-test"])
    assert r["flagged"] and r["categories"] == "odt-test"
    r = mailbox.mark(m.EntryID, flag="off", remove_categories=["odt-test"])
    assert not r["flagged"] and not r["categories"]


@pytest.mark.skipif(not os.environ.get("OUTLOOK_LIVE_SEND_TO"),
                    reason="real send: set OUTLOOK_LIVE_SEND_TO=<an address you own>")
def test_send_with_attachment(mailbox, tmp_path):
    att = tmp_path / "sent-attachment.txt"
    att.write_text("sent by outlook-desktop live test", encoding="utf-8")
    to = os.environ["OUTLOOK_LIVE_SEND_TO"]
    res = mailbox.draft(to=to, subject="[outlook-desktop live test] send with attachment",
                        body="Automated test message; safe to delete.", attachments=[str(att)])
    out = mailbox.send(res["entry_id"])
    assert out["sent"] and out["to"]
