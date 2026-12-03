"""Turn Outlook COM items into plain dicts (JSON-ready).

Every property read goes through :func:`_com.get`, because any single property
can throw: the item type doesn't have it, the Object Model Guard blocked it,
or the body hasn't been downloaded from the server yet.
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional

from . import _com
from .constants import (
    BUSY_STATUS, CLASS_NAMES, EXCHANGE_DL_TYPES, EXCHANGE_USER_TYPES, IMPORTANCE,
    PR_ATTACHMENT_HIDDEN, PR_INTERNET_MESSAGE_ID, PR_SMTP_ADDRESS, RECIPIENT_TYPES,
    RESPONSE_STATUS,
)


def kind(item: Any) -> str:
    return CLASS_NAMES.get(_com.get(item, "Class"), "other")


def smtp_of_address_entry(entry: Any) -> Optional[str]:
    """Best SMTP address for an ``AddressEntry``.

    Exchange senders/recipients carry an X.500 DN (``/o=ExchangeLabs/ou=.../cn=...``)
    in ``Address``; the SMTP form needs ``GetExchangeUser().PrimarySmtpAddress`` (or
    ``GetExchangeDistributionList()``), falling back to the ``PR_SMTP_ADDRESS``
    MAPI property, which also works offline/cached."""
    if entry is None:
        return None
    etype = (_com.get(entry, "Type", "") or "").upper()
    addr = _com.get(entry, "Address", "") or ""
    if etype == "SMTP" or ("@" in addr and not addr.startswith("/")):
        return addr or None
    utype = _com.get(entry, "AddressEntryUserType")
    try:
        if utype in EXCHANGE_USER_TYPES:
            u = entry.GetExchangeUser()
            if u is not None and u.PrimarySmtpAddress:
                return u.PrimarySmtpAddress
        elif utype in EXCHANGE_DL_TYPES:
            dl = entry.GetExchangeDistributionList()
            if dl is not None and dl.PrimarySmtpAddress:
                return dl.PrimarySmtpAddress
    except Exception:
        pass
    try:
        v = entry.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
        if v:
            return v
    except Exception:
        pass
    return addr or None


def sender(item: Any) -> Dict[str, Optional[str]]:
    name = _com.get(item, "SenderName")
    etype = (_com.get(item, "SenderEmailType", "") or "").upper()
    addr = _com.get(item, "SenderEmailAddress")
    if etype == "EX" or (addr and addr.startswith("/")):
        addr = smtp_of_address_entry(_com.get(item, "Sender")) or addr
    return {"name": name, "address": addr}


def recipients(item: Any) -> Dict[str, List[Dict[str, Optional[str]]]]:
    out: Dict[str, List[Dict[str, Optional[str]]]] = {"to": [], "cc": [], "bcc": []}
    recips = _com.get(item, "Recipients")
    if recips is None:
        return out
    for r in _com.items(recips):
        key = RECIPIENT_TYPES.get(_com.get(r, "Type"), "to")
        addr = _com.get(r, "Address")
        if addr and addr.startswith("/"):
            addr = smtp_of_address_entry(_com.get(r, "AddressEntry")) or addr
        out[key].append({"name": _com.get(r, "Name"), "address": addr})
    return out


def attachments(item: Any) -> List[Dict[str, Any]]:
    out = []
    atts = _com.get(item, "Attachments")
    if atts is None:
        return out
    for i, a in enumerate(_com.items(atts), start=1):
        hidden = False
        try:
            hidden = bool(a.PropertyAccessor.GetProperty(PR_ATTACHMENT_HIDDEN))
        except Exception:
            pass
        out.append({
            "index": i,
            "name": _com.get(a, "FileName") or _com.get(a, "DisplayName"),
            "size": _com.get(a, "Size"),
            "type": _com.get(a, "Type"),
            "inline": hidden,
        })
    return out


def summary(item: Any) -> Dict[str, Any]:
    """Cheap fields for list views (no body, no recipient expansion)."""
    k = kind(item)
    d: Dict[str, Any] = {
        "entry_id": _com.get(item, "EntryID"),
        "kind": k,
        "subject": _com.get(item, "Subject"),
    }
    if k == "appointment" or k.startswith("meeting"):
        d.update(start=_com.iso(_com.get(item, "Start")), end=_com.iso(_com.get(item, "End")),
                 location=_com.get(item, "Location"), all_day=_com.get(item, "AllDayEvent"),
                 recurring=_com.get(item, "IsRecurring"), organizer=_com.get(item, "Organizer"))
        if k == "appointment":
            return d
    if k == "contact":
        d.update(name=_com.get(item, "FullName"), email=_com.get(item, "Email1Address"),
                 company=_com.get(item, "CompanyName"),
                 phone=_com.get(item, "MobileTelephoneNumber") or _com.get(item, "BusinessTelephoneNumber"))
        return d
    if k == "task":
        d.update(due=_com.iso(_com.get(item, "DueDate")), complete=_com.get(item, "Complete"),
                 status=_com.get(item, "Status"))
        return d
    d.update(
        received=_com.iso(_com.get(item, "ReceivedTime")),
        sent=_com.iso(_com.get(item, "SentOn")),
        sender=_com.get(item, "SenderName"),
        to=_com.get(item, "To"),
        unread=_com.get(item, "UnRead"),
        flagged=_com.get(item, "FlagStatus") == 2,
        has_attachments=bool(_com.get(_com.get(item, "Attachments"), "Count", 0)),
        categories=_com.get(item, "Categories") or None,
        importance=IMPORTANCE.get(_com.get(item, "Importance")),
    )
    if k == "mail" and _com.get(item, "Sent") is False:
        # Unsent draft: ReceivedTime is just the creation time, SentOn is "none".
        d.update(draft=True, received=None, sent=None, unread=False,
                 modified=_com.iso(_com.get(item, "LastModificationTime")))
    return d


def detail(item: Any, body: str = "text", max_body: Optional[int] = None) -> Dict[str, Any]:
    """Full read of one item. ``body`` is ``text``, ``html`` or ``none``."""
    d = summary(item)
    k = d["kind"]
    parent = _com.get(item, "Parent")
    d["folder"] = "/".join(p for p in (_com.get(parent, "FolderPath", "") or "").split("\\") if p) or None
    if k in ("mail", "post", "report") or k.startswith("meeting"):
        d["sender"] = sender(item)
        d.update(recipients(item))
        d["conversation_id"] = _com.get(item, "ConversationID")
        d["conversation_topic"] = _com.get(item, "ConversationTopic")
        try:
            d["internet_message_id"] = item.PropertyAccessor.GetProperty(PR_INTERNET_MESSAGE_ID) or None
        except Exception:
            d["internet_message_id"] = None
    if k == "appointment" or k.startswith("meeting"):
        d.update(
            required=_com.get(item, "RequiredAttendees"),
            optional=_com.get(item, "OptionalAttendees"),
            busy=BUSY_STATUS.get(_com.get(item, "BusyStatus")),
            response=RESPONSE_STATUS.get(_com.get(item, "ResponseStatus")),
            reminder_minutes=_com.get(item, "ReminderMinutesBeforeStart")
            if _com.get(item, "ReminderSet") else None,
        )
    d["attachments"] = attachments(item)
    if body != "none":
        text = _com.get(item, "HTMLBody" if body == "html" else "Body", "") or ""
        if max_body and len(text) > max_body:
            text = text[:max_body] + f"\n...[truncated, {len(text) - max_body} more chars]"
        d["body"] = text
    return d


def to_markdown(d: Dict[str, Any]) -> str:
    """Render :func:`detail` output as a readable Markdown message."""
    lines = [f"# {d.get('subject') or '(no subject)'}", ""]

    def people(lst):
        return "; ".join(
            f"{p['name']} <{p['address']}>" if p.get("address") and p.get("address") != p.get("name")
            else (p.get("name") or p.get("address") or "") for p in lst)

    meta = []
    if d.get("draft"):
        meta.append(("Status", "DRAFT (not sent)"))
    s = d.get("sender")
    if isinstance(s, dict):
        meta.append(("From", people([s])))
    for key in ("to", "cc", "bcc"):
        if isinstance(d.get(key), list) and d[key]:
            meta.append((key.capitalize(), people(d[key])))
    for key, label in (("received", "Received"), ("start", "Start"), ("end", "End"),
                       ("location", "Location"), ("folder", "Folder"), ("categories", "Categories")):
        if d.get(key):
            meta.append((label, str(d[key])))
    if d.get("attachments"):
        meta.append(("Attachments", ", ".join(
            f"{a['name']} ({a['size']} B)" for a in d["attachments"] if not a.get("inline"))))
    lines += [f"**{k}:** {v}  " for k, v in meta if v]
    lines += [f"**EntryID:** `{d.get('entry_id')}`", "", "---", ""]
    lines.append((d.get("body") or "").replace("\r\n", "\n").strip())
    return "\n".join(lines) + "\n"
