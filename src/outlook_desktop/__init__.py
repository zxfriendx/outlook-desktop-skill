"""Read and write classic Outlook for Windows through its COM object model.

Quick start::

    from outlook_desktop import Mailbox, MailQuery

    mb = Mailbox()
    for m in mb.search(MailQuery(text="invoice", since=...), folders=["inbox"]):
        print(m["received"], m["subject"], m["entry_id"])
    draft = mb.draft(to="a@example.com", subject="Hi", body="Draft only")

New Outlook for Windows (olk.exe) has no COM API; see ``variant.detect()``.
"""

__version__ = "0.1.0"

from .client import FolderInfo, NotFound, OutlookClient, OutlookError, StoreInfo, connect
from .mailbox import Mailbox
from .query import MailQuery, calendar_filter, parse_when
from .variant import Assessment, Facts, assess, detect

__all__ = [
    "__version__",
    "OutlookClient", "OutlookError", "NotFound", "StoreInfo", "FolderInfo", "connect",
    "Mailbox", "MailQuery", "calendar_filter", "parse_when",
    "Assessment", "Facts", "assess", "detect",
]
