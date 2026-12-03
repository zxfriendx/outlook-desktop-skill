"""Minimal fakes of the Outlook object model, shaped like pywin32 dispatch objects:
1-based ``Count``/``Item(i)`` collections, ``GetFirst``/``GetNext`` cursors,
``Restrict`` that records the filter. Enough to test our logic without Outlook."""

from __future__ import annotations

import datetime as dt
import itertools
from typing import Any, Callable, List, Optional

_ids = itertools.count(1)


def new_id() -> str:
    return "00000000" + f"{next(_ids):056X}"


class Coll:
    def __init__(self, items: Optional[List[Any]] = None):
        self._items = list(items or [])

    @property
    def Count(self):
        return len(self._items)

    def Item(self, i):
        if isinstance(i, str):
            for x in self._items:
                if getattr(x, "Name", None) == i:
                    return x
            raise KeyError(i)
        return self._items[i - 1]

    def append(self, x):
        self._items.append(x)
        return x


class Items(Coll):
    """Folder.Items with Restrict/Sort/GetFirst/GetNext."""

    def __init__(self, items=None, predicate: Optional[Callable[[Any], bool]] = None, log=None):
        super().__init__(items)
        self.log = log if log is not None else []
        self.predicate = predicate
        self.IncludeRecurrences = False
        self._cursor = 0

    def Restrict(self, flt):
        self.log.append(("Restrict", flt, self.IncludeRecurrences))
        keep = [i for i in self._items if self.predicate is None or self.predicate(i)]
        return Items(keep, log=self.log)

    def Sort(self, key, descending=False):
        self.log.append(("Sort", key, descending))
        attr = key.strip("[]")
        self._items.sort(key=lambda x: getattr(x, attr, None) or dt.datetime.min, reverse=descending)

    def GetFirst(self):
        self._cursor = 0
        return self.GetNext()

    def GetNext(self):
        if self._cursor >= len(self._items):
            return None
        self._cursor += 1
        return self._items[self._cursor - 1]

    def Add(self, kind):
        item = FakeAppointment() if kind == 1 else FakeMail()
        return self.append(item)


class FakeAttachment:
    def __init__(self, name, size=10, data=b"x"):
        self.FileName = name
        self.DisplayName = name
        self.Size = size
        self.Type = 1
        self._data = data

    def SaveAsFile(self, path):
        with open(path, "wb") as fh:
            fh.write(self._data)


class FakeAttachments(Coll):
    def Add(self, path):
        import os
        return self.append(FakeAttachment(os.path.basename(path)))


class FakeAddressEntry:
    def __init__(self, address, etype="SMTP", user_type=None, smtp=None):
        self.Address = address
        self.Type = etype
        self.AddressEntryUserType = user_type
        self._smtp = smtp

    def GetExchangeUser(self):
        return type("XU", (), {"PrimarySmtpAddress": self._smtp})()


class FakeRecipient:
    def __init__(self, address, resolvable=True):
        self.Name = address
        self.Address = address
        self.Type = 1
        self.AddressEntry = FakeAddressEntry(address)
        self._ok = resolvable

    def Resolve(self):
        return self._ok


class FakeRecipients(Coll):
    unresolvable = set()

    def Add(self, a):
        return self.append(FakeRecipient(a, a not in self.unresolvable))

    def ResolveAll(self):
        return all(r.Resolve() for r in self._items)


class FakeMail:
    Class = 43

    def __init__(self, subject="", body="", sender="Alice", sender_addr="alice@example.com",
                 received=None, unread=False, folder=None, html=None):
        self.EntryID = new_id()
        self.Subject = subject
        self.Body = body
        self.HTMLBody = html or ""
        self.BodyFormat = 2 if html else 1
        self.SenderName = sender
        self.SenderEmailAddress = sender_addr
        self.SenderEmailType = "SMTP"
        self.ReceivedTime = received or dt.datetime(2026, 11, 1, 9, 0)
        self.SentOn = self.ReceivedTime
        self.UnRead = unread
        self.FlagStatus = 0
        self.Categories = ""
        self.Importance = 1
        self.To = ""
        self.Sent = True
        self.Recipients = FakeRecipients()
        self.Attachments = FakeAttachments()
        self.Parent = folder
        self.saved = 0
        self.sent_called = False
        self.deleted = False
        self.task_marks = []

    def Save(self):
        self.saved += 1
        self.To = "; ".join(r.Address for r in self.Recipients._items if r.Type == 1)

    def Send(self):
        self.sent_called = True

    def Delete(self):
        self.deleted = True

    def Reply(self):
        r = FakeMail(subject="RE: " + self.Subject, body="\r\n> " + self.Body,
                     html=f"<html><body><p>quoted</p></body></html>" if self.BodyFormat == 2 else None)
        r.Sent = False
        r.Recipients.Add(self.SenderEmailAddress)
        return r

    ReplyAll = Reply

    def Forward(self):
        f = FakeMail(subject="FW: " + self.Subject, body=self.Body)
        f.Sent = False
        return f

    def Move(self, dest):
        self.Parent = dest
        dest.Items.append(self)
        self.EntryID = new_id()
        return self

    def MarkAsTask(self, interval):
        self.task_marks.append(interval)
        self.FlagStatus = 1 if interval == 5 else 2

    def ClearTaskFlag(self):
        self.FlagStatus = 0


class FakeAppointment:
    Class = 26

    def __init__(self, subject="", start=None, end=None):
        self.EntryID = new_id()
        self.Subject = subject
        self.Start = start
        self.End = end
        self.Location = ""
        self.AllDayEvent = False
        self.IsRecurring = False
        self.Organizer = "me"
        self.Body = ""
        self.Recipients = FakeRecipients()
        self.MeetingStatus = 0
        self.saved = 0

    def Save(self):
        self.saved += 1


class FakeStore:
    def __init__(self, name, file_path="", indexed=True):
        self.DisplayName = name
        self.StoreID = "S" + new_id()
        self.ExchangeStoreType = 3
        self.FilePath = file_path
        self.IsInstantSearchEnabled = indexed
        self.root = FakeFolder(name, store=self, path=f"\\\\{name}")
        self.defaults = {}

    def GetRootFolder(self):
        return self.root

    def GetDefaultFolder(self, kind):
        return self.defaults[kind]


class FakeFolder:
    def __init__(self, name, store=None, path=None, items=None, item_type=0, predicate=None):
        self.Name = name
        self.Store = store
        self.FolderPath = path or f"\\\\{name}"
        self.EntryID = new_id()
        self.StoreID = store.StoreID if store else ""
        self.Folders = Coll()
        self.DefaultItemType = item_type
        self.Items = Items(items, predicate=predicate)
        self.UnReadItemCount = 0
        for i in self.Items._items:
            i.Parent = self

    def add(self, name, item_type=0, items=None, predicate=None):
        f = FakeFolder(name, store=self.Store, path=self.FolderPath + "\\" + name,
                       items=items, item_type=item_type, predicate=predicate)
        return self.Folders.append(f)


class FakeApp:
    Version = "16.0.0.0"
    IsTrusted = False

    def __init__(self, session):
        self.Session = session
        self.created = []

    def CreateItem(self, kind):
        item = FakeAppointment() if kind == 1 else FakeMail()
        if kind == 0:
            item.Sent = False
            drafts = self.Session.GetDefaultFolder(16)
            item.Parent = drafts
            drafts.Items.append(item)
        self.Session.register(item)
        self.created.append(item)
        return item


class FakeSession:
    """A profile with one default store: Inbox (+Receipts), Sent, Drafts, Calendar,
    Contacts, Deleted; plus a second PST store 'Archive' with an Inbox."""

    CurrentProfileName = "Test"
    ExchangeConnectionMode = 0

    def __init__(self):
        me = FakeStore("me@example.com")
        self.store = me
        r = me.root
        self.inbox = r.add("Inbox")
        self.receipts = self.inbox.add("Receipts")
        self.sent = r.add("Sent Items")
        self.drafts = r.add("Drafts")
        self.deleted = r.add("Deleted Items")
        self.calendar = r.add("Calendar", item_type=1)
        self.contacts = r.add("Contacts", item_type=2)
        me.defaults = {6: self.inbox, 5: self.sent, 16: self.drafts, 3: self.deleted,
                       9: self.calendar, 10: self.contacts}
        arch = FakeStore("Archive", file_path=r"C:\mail\archive.pst", indexed=False)
        self.archive_inbox = arch.root.add("Inbox")
        arch.defaults = {6: self.archive_inbox}
        self.Stores = Coll([me, arch])
        self.DefaultStore = me
        self.Accounts = Coll([type("A", (), {"DisplayName": "me", "SmtpAddress": "me@example.com",
                                             "AccountType": 0})()])
        self.Application = FakeApp(self)
        self._registry = {}

    def register(self, item):
        self._registry[item.EntryID] = item

    def GetDefaultFolder(self, kind):
        return self.store.GetDefaultFolder(kind)

    def _all_items(self):
        def walk(f):
            for it in f.Items._items:
                yield it
            for sub in f.Folders._items:
                yield from walk(sub)
        for s in self.Stores._items:
            yield from walk(s.root)
        yield from self._registry.values()

    def GetItemFromID(self, entry_id, store_id=None):
        for it in self._all_items():
            if it.EntryID == entry_id:
                return it
        raise Exception("not found")

    def GetFolderFromID(self, entry_id, store_id=None):
        raise Exception("not found")

    def CreateRecipient(self, name):
        return FakeRecipient(name)
