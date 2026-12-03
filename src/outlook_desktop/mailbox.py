"""High-level operations: find, read, draft, reply, move, flag, calendar, contacts.

All methods return plain dicts / lists so the CLI can print them as JSON and an
agent can act on the ``entry_id`` values they contain.

Safety model (mirrored in SKILL.md):

* composing never sends: ``draft``/``reply``/``forward``/``create_event`` save to
  Drafts (or the calendar) and return the new item's ``entry_id``;
* ``send`` is a separate call on an existing draft;
* ``delete`` uses ``Item.Delete()``, which moves the item to Deleted Items.
"""

from __future__ import annotations

import datetime as _dt
import html
import os
from typing import Any, Dict, Iterable, List, Optional, Sequence

from . import _com, items as I
from .client import NotFound, OutlookClient, OutlookError, folder_display_path
from .constants import (
    OL_APPOINTMENT_ITEM, OL_BCC, OL_CC, OL_DISCARD, OL_FORMAT_HTML, OL_MAIL_ITEM,
    OL_MARK_COMPLETE, OL_MARK_NO_DATE, OL_MEETING, OL_TO,
)
from .query import MailQuery, calendar_filter

# Sort key per folder DefaultItemType (OlItemType).
_SORT = {0: "[ReceivedTime]", 1: "[Start]", 2: "[LastName]", 3: "[DueDate]"}


def _split_addrs(value: Optional[Sequence[str] | str]) -> List[str]:
    if not value:
        return []
    if isinstance(value, str):
        value = [value]
    out: List[str] = []
    for v in value:
        out += [a.strip() for a in v.replace(",", ";").split(";") if a.strip()]
    return out


def _text_to_html(text: str) -> str:
    paras = text.replace("\r\n", "\n").split("\n")
    return "".join(f"<p style=\"margin:0\">{html.escape(p) or '&nbsp;'}</p>" for p in paras)


def _prepend_html(existing: str, fragment: str) -> str:
    """Insert ``fragment`` right after the ``<body ...>`` tag (reply/forward drafts)."""
    lower = existing.lower()
    i = lower.find("<body")
    if i >= 0:
        j = lower.find(">", i)
        if j >= 0:
            return existing[: j + 1] + fragment + existing[j + 1:]
    return fragment + existing


class Mailbox:
    """Operations over a classic-Outlook profile. Pass a client to reuse/fake it."""

    def __init__(self, client: Optional[OutlookClient] = None):
        self.client = client or OutlookClient()

    # ------------------------------------------------------------------ lookups

    def get(self, entry_id: str) -> Any:
        """Item by EntryID. Tries the default store, then every other store."""
        c = self.client
        try:
            return c.item(entry_id)
        except NotFound:
            pass
        for s in c.iter_stores():
            sid = _com.get(s, "StoreID")
            if not sid:
                continue
            try:
                return c.session.GetItemFromID(entry_id, sid)
            except Exception:
                continue
        raise NotFound(f"No item with EntryID {entry_id[:16]}... in any open store "
                       "(moved items can get a new EntryID; re-run list/search).")

    # ------------------------------------------------------------------ reading

    def list(self, folder: str = "inbox", query: Optional[MailQuery] = None,
             limit: int = 25, oldest_first: bool = False) -> List[Dict[str, Any]]:
        f = self.client.folder(folder)
        return list(self._iter(f, query, limit, oldest_first))

    def search(self, query: MailQuery, folders: Iterable[str] = ("inbox", "sent"),
               limit: int = 25) -> List[Dict[str, Any]]:
        """Search several folders, newest first. Each result carries its folder."""
        results: List[Dict[str, Any]] = []
        for ref in folders:
            f = self.client.folder(ref)
            path = folder_display_path(f)
            for d in self._iter(f, query, limit, False):
                d["folder"] = path
                results.append(d)
        results.sort(key=lambda d: d.get("received") or d.get("sent") or d.get("start") or "",
                     reverse=True)
        return results[:limit]

    def _iter(self, folder: Any, query: Optional[MailQuery], limit: int, oldest_first: bool):
        """Restrict (server/store-side filter) then Sort, then walk with
        GetFirst/GetNext so only ``limit`` items are ever materialised. Never use
        ``for i in range(Items.Count)`` on big folders: each Item(i) is a round trip
        and the indices shift if anything changes."""
        coll = self.client.call(lambda: folder.Items, "Folder.Items")
        flt = query.to_filter(indexed=_indexed(folder)) if query else None
        if flt:
            coll = self.client.call(lambda: coll.Restrict(flt), f"Restrict({flt})")
        key = _SORT.get(_com.get(folder, "DefaultItemType"), "[ReceivedTime]")
        try:
            coll.Sort(key, not oldest_first)
        except Exception:
            pass  # some item types don't support every sort key
        n = 0
        item = coll.GetFirst()
        while item is not None and n < limit:
            yield I.summary(item)
            n += 1
            item = coll.GetNext()

    def read(self, entry_id: str, body: str = "text", max_body: Optional[int] = None) -> Dict[str, Any]:
        return I.detail(self.get(entry_id), body=body, max_body=max_body)

    def thread(self, entry_id: str, limit: int = 50) -> List[Dict[str, Any]]:
        """Other messages in the same conversation (``GetConversation``; needs a
        store with conversation support: Exchange or Outlook 2010+ PST/OST)."""
        item = self.get(entry_id)
        conv = self.client.call(item.GetConversation, "GetConversation")
        if conv is None:
            return [I.summary(item)]
        table = conv.GetTable()
        out = []
        while not table.EndOfTable and len(out) < limit:
            row = table.GetNextRow()
            try:
                out.append(I.summary(self.get(row("EntryID"))))
            except NotFound:
                continue
        out.sort(key=lambda d: d.get("received") or d.get("sent") or "")
        return out

    def save_attachments(self, entry_id: str, out_dir: str, which: Optional[List[int]] = None,
                         include_inline: bool = False) -> List[Dict[str, Any]]:
        item = self.get(entry_id)
        os.makedirs(out_dir, exist_ok=True)
        saved = []
        for meta, att in zip(I.attachments(item), _com.items(item.Attachments)):
            if which and meta["index"] not in which:
                continue
            if meta["inline"] and not include_inline and not which:
                continue
            name = _safe_name(meta["name"] or f"attachment_{meta['index']}")
            path = _unique(os.path.join(out_dir, name))
            self.client.call(lambda: att.SaveAsFile(os.path.abspath(path)), f"SaveAsFile({name})")
            saved.append({**meta, "path": os.path.abspath(path)})
        return saved

    # ------------------------------------------------------------------ composing

    def draft(self, to=None, subject: str = "", body: str = "", cc=None, bcc=None,
              html_body: Optional[str] = None, attachments: Sequence[str] = (),
              account: Optional[str] = None) -> Dict[str, Any]:
        """Create a new message in Drafts. Never sends."""
        app = self.client.app
        mail = self.client.call(lambda: app.CreateItem(OL_MAIL_ITEM), "CreateItem(mail)")
        mail.Subject = subject
        if html_body is not None:
            mail.BodyFormat = OL_FORMAT_HTML
            mail.HTMLBody = html_body
        else:
            mail.Body = body
        self._add_recipients(mail, to, cc, bcc)
        for path in attachments:
            if not os.path.exists(path):
                raise OutlookError(f"Attachment not found: {path}")
            mail.Attachments.Add(os.path.abspath(path))
        if account:
            mail.SendUsingAccount = self._account(account)
        self.client.call(mail.Save, "Save draft")
        return self._result(mail, drafted=True)

    def reply(self, entry_id: str, body: str, reply_all: bool = False) -> Dict[str, Any]:
        src = self.get(entry_id)
        r = self.client.call(src.ReplyAll if reply_all else src.Reply, "Reply")
        self._prepend(r, body)
        self.client.call(r.Save, "Save reply draft")
        return self._result(r, drafted=True, in_reply_to=entry_id)

    def forward(self, entry_id: str, to, body: str = "", cc=None) -> Dict[str, Any]:
        src = self.get(entry_id)
        fw = self.client.call(src.Forward, "Forward")
        self._prepend(fw, body)
        self._add_recipients(fw, to, cc, None)
        self.client.call(fw.Save, "Save forward draft")
        return self._result(fw, drafted=True, forwarded=entry_id)

    def send(self, entry_id: str) -> Dict[str, Any]:
        """Send an existing draft. The EntryID is invalid afterwards (the item
        moves to Outbox/Sent Items)."""
        item = self.get(entry_id)
        if _com.get(item, "Sent"):
            raise OutlookError("That item has already been sent.")
        unresolved = [r.Name for r in _com.items(item.Recipients) if not r.Resolve()]
        if unresolved:
            raise OutlookError("Cannot send, unresolved recipients: " + ", ".join(unresolved))
        subject = _com.get(item, "Subject")
        to = _com.get(item, "To")
        self.client.call(item.Send, "Send")
        return {"sent": True, "subject": subject, "to": to}

    def _prepend(self, item: Any, body: str) -> None:
        if not body:
            return
        if _com.get(item, "BodyFormat") == OL_FORMAT_HTML:
            item.HTMLBody = _prepend_html(item.HTMLBody or "", _text_to_html(body) + "<br>")
        else:
            item.Body = body + "\r\n\r\n" + (item.Body or "")

    def _add_recipients(self, item: Any, to, cc, bcc) -> None:
        for kind, addrs in ((OL_TO, to), (OL_CC, cc), (OL_BCC, bcc)):
            for a in _split_addrs(addrs):
                r = item.Recipients.Add(a)
                r.Type = kind
        if _com.get(item, "Recipients") is not None and item.Recipients.Count:
            item.Recipients.ResolveAll()

    def _account(self, smtp: str) -> Any:
        for a in _com.items(self.client.session.Accounts):
            if (_com.get(a, "SmtpAddress", "") or "").lower() == smtp.lower():
                return a
        raise NotFound(f"No account with address {smtp!r}")

    def _result(self, item: Any, **extra) -> Dict[str, Any]:
        return {"entry_id": _com.get(item, "EntryID"), "subject": _com.get(item, "Subject"),
                "to": _com.get(item, "To") or None, **extra}

    # ------------------------------------------------------------------ organising

    def move(self, entry_id: str, folder: str) -> Dict[str, Any]:
        item = self.get(entry_id)
        dest = self.client.folder(folder)
        moved = self.client.call(lambda: item.Move(dest), "Move")
        return {"entry_id": _com.get(moved, "EntryID"), "folder": folder_display_path(dest),
                "moved": True}

    def mark(self, entry_id: str, read: Optional[bool] = None, flag: Optional[str] = None,
             add_categories: Sequence[str] = (), remove_categories: Sequence[str] = ()) -> Dict[str, Any]:
        """``flag`` is ``"on"``, ``"off"`` or ``"complete"``."""
        item = self.get(entry_id)
        call = self.client.call
        if read is not None:
            item.UnRead = not read
        if flag == "on":  # note: Outlook refuses to flag unsent drafts
            call(lambda: item.MarkAsTask(OL_MARK_NO_DATE), "Flag")
        elif flag == "complete":
            call(lambda: item.MarkAsTask(OL_MARK_COMPLETE), "Mark complete")
        elif flag == "off":
            call(item.ClearTaskFlag, "Clear flag")
        if add_categories or remove_categories:
            cats = [c.strip() for c in (_com.get(item, "Categories", "") or "").split(",") if c.strip()]
            low = {c.lower() for c in remove_categories}
            cats = [c for c in cats if c.lower() not in low]
            for c in add_categories:
                if c.lower() not in {x.lower() for x in cats}:
                    cats.append(c)
            item.Categories = ", ".join(cats)
        self.client.call(item.Save, "Save")
        return I.summary(item)

    def delete(self, entry_id: str) -> Dict[str, Any]:
        item = self.get(entry_id)
        subject = _com.get(item, "Subject")
        self.client.call(item.Delete, "Delete")
        return {"deleted": True, "subject": subject, "to": "Deleted Items"}

    def display(self, entry_id: str) -> Dict[str, Any]:
        item = self.get(entry_id)
        self.client.call(item.Display, "Display")
        return {"displayed": True, "subject": _com.get(item, "Subject")}

    def discard_draft(self, entry_id: str) -> None:
        """Close an open draft without saving and delete it (tests / undo)."""
        item = self.get(entry_id)
        try:
            item.Close(OL_DISCARD)
        except Exception:
            pass
        item.Delete()

    # ------------------------------------------------------------------ calendar

    def events(self, start: _dt.datetime, end: _dt.datetime, calendar: str = "calendar",
               limit: int = 200) -> List[Dict[str, Any]]:
        """Appointments overlapping [start, end), recurring occurrences expanded.

        Order matters: ``Sort("[Start]")`` and ``IncludeRecurrences = True`` must be
        set on the *unrestricted* Items before ``Restrict``; ``Count`` is
        meaningless with recurrences on (it reports int32 max), so iterate."""
        f = self.client.folder(calendar)
        coll = f.Items
        coll.Sort("[Start]")
        coll.IncludeRecurrences = True
        flt = calendar_filter(start, end)
        coll = self.client.call(lambda: coll.Restrict(flt), "Restrict(calendar)")
        out = []
        item = coll.GetFirst()
        while item is not None and len(out) < limit:
            out.append(I.summary(item))
            item = coll.GetNext()
        return out

    def create_event(self, subject: str, start: _dt.datetime, end: _dt.datetime,
                     location: str = "", body: str = "", attendees=None,
                     reminder_minutes: Optional[int] = None, all_day: bool = False,
                     calendar: Optional[str] = None) -> Dict[str, Any]:
        """Create an appointment. With attendees it becomes a meeting request that is
        saved but **not sent** (send it with :meth:`send`)."""
        if calendar:
            appt = self.client.folder(calendar).Items.Add(OL_APPOINTMENT_ITEM)
        else:
            appt = self.client.call(lambda: self.client.app.CreateItem(OL_APPOINTMENT_ITEM),
                                    "CreateItem(appointment)")
        appt.Subject = subject
        appt.Start = start
        appt.End = end
        appt.AllDayEvent = all_day
        if location:
            appt.Location = location
        if body:
            appt.Body = body
        if reminder_minutes is not None:
            appt.ReminderSet = True
            appt.ReminderMinutesBeforeStart = reminder_minutes
        addrs = _split_addrs(attendees)
        if addrs:
            appt.MeetingStatus = OL_MEETING
            for a in addrs:
                appt.Recipients.Add(a).Type = OL_TO
            appt.Recipients.ResolveAll()
        self.client.call(appt.Save, "Save appointment")
        return {"entry_id": _com.get(appt, "EntryID"), "subject": subject,
                "start": _com.iso(_com.get(appt, "Start")), "end": _com.iso(_com.get(appt, "End")),
                "meeting_request_unsent": bool(addrs)}

    # ------------------------------------------------------------------ people

    def contacts(self, text: str, limit: int = 25) -> List[Dict[str, Any]]:
        """Search the default Contacts folder by name, email or company."""
        from .query import like
        email1 = "http://schemas.microsoft.com/mapi/id/{00062004-0000-0000-C000-000000000046}/8083001F"
        flt = "@SQL=" + " OR ".join([like("urn:schemas:contacts:cn", text), like(email1, text),
                                     like("urn:schemas:contacts:o", text)])
        f = self.client.folder("contacts")
        coll = self.client.call(lambda: f.Items.Restrict(flt), "Restrict(contacts)")
        out = []
        item = coll.GetFirst()
        while item is not None and len(out) < limit:
            out.append(I.summary(item))
            item = coll.GetNext()
        return out

    def resolve(self, name: str) -> Dict[str, Any]:
        """Resolve a name against the address books (GAL, Contacts), like typing it
        into the To box. Protected by the Object Model Guard."""
        r = self.client.call(lambda: self.client.session.CreateRecipient(name), "CreateRecipient")
        ok = bool(self.client.call(r.Resolve, "Resolve"))
        entry = _com.get(r, "AddressEntry") if ok else None
        return {"input": name, "resolved": ok, "name": _com.get(r, "Name"),
                "address": I.smtp_of_address_entry(entry) if entry is not None else None}


def _indexed(folder: Any) -> bool:
    """True when the folder's store is in the Windows Search index, so DASL
    ``ci_phrasematch`` works (and is orders of magnitude faster than LIKE)."""
    return bool(_com.get(_com.get(folder, "Store"), "IsInstantSearchEnabled", False))


def _safe_name(name: str) -> str:
    bad = '<>:"/\\|?*'
    cleaned = "".join("_" if ch in bad or ord(ch) < 32 else ch for ch in name).strip(" .")
    return cleaned[:150] or "attachment"


def _unique(path: str) -> str:
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 1
    while os.path.exists(f"{base} ({i}){ext}"):
        i += 1
    return f"{base} ({i}){ext}"
