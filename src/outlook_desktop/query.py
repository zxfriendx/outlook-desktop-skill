"""Build ``Items.Restrict`` filters.

Outlook accepts two filter syntaxes and they cannot be mixed in one string:

* **Jet**: ``[ReceivedTime] >= '11/25/2026 9:00 AM'``. Dates are *local* time and
  are parsed with the user's locale, so a ``mm/dd`` string breaks on a
  ``dd/mm`` machine.
* **DASL** (``@SQL=``): ``"urn:schemas:httpmail:datereceived" >= '2026-11-25 14:00'``.
  Dates are **UTC**. Supports ``LIKE`` (substring) and, when the store is indexed
  by Windows Search, ``ci_phrasematch`` / ``ci_startswith``.

This module emits DASL only: one syntax, locale-independent ISO dates, and every
criterion can be combined with ``AND``. Local datetimes are converted to UTC
here. Mixing the two conventions is the classic source of "Restrict is off by
my UTC offset" bugs.
"""

from __future__ import annotations

import datetime as _dt
import re
from dataclasses import dataclass, field
from typing import List, Optional

# DASL property names (urn:schemas:* are mapped by Outlook to MAPI properties).
SUBJECT = "urn:schemas:httpmail:subject"
BODY = "urn:schemas:httpmail:textdescription"
FROM_NAME = "urn:schemas:httpmail:fromname"
FROM_EMAIL = "urn:schemas:httpmail:fromemail"
SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"  # PR_SENDER_SMTP_ADDRESS
DISPLAY_TO = "urn:schemas:httpmail:displayto"
DISPLAY_CC = "urn:schemas:httpmail:displaycc"
RECEIVED = "urn:schemas:httpmail:datereceived"
SENT = "urn:schemas:httpmail:date"
READ = "urn:schemas:httpmail:read"
HAS_ATTACHMENT = "urn:schemas:httpmail:hasattachment"
IMPORTANCE = "urn:schemas:httpmail:importance"
CATEGORIES = "urn:schemas-microsoft-com:office:office#Keywords"
FLAG_STATUS = "http://schemas.microsoft.com/mapi/proptag/0x10900003"  # PR_FLAG_STATUS: 2 = flagged
MESSAGE_CLASS = "http://schemas.microsoft.com/mapi/proptag/0x001A001F"
CAL_START = "urn:schemas:calendar:dtstart"
CAL_END = "urn:schemas:calendar:dtend"

DASL_DATE_FORMAT = "%Y-%m-%d %H:%M"
_REL = re.compile(r"^(\d+)\s*([mhdw])$", re.I)


def quote(value: str) -> str:
    """Escape a string literal for DASL (single quotes are doubled)."""
    return "'" + value.replace("'", "''") + "'"


def like(prop: str, text: str) -> str:
    """Case-insensitive substring match (works on every store, indexed or not)."""
    text = text.replace("%", "").replace("_", " ")  # no user wildcards
    return f'"{prop}" LIKE {quote("%" + text + "%")}'


def phrase(prop: str, text: str) -> str:
    """Word/phrase match using the content index (fast, but only on indexed stores)."""
    return f'"{prop}" ci_phrasematch {quote(text)}'


def to_utc(local: _dt.datetime) -> _dt.datetime:
    """Interpret a naive datetime as local time and return naive UTC."""
    if local.tzinfo is None:
        local = local.astimezone()  # attach the machine's local zone
    return local.astimezone(_dt.timezone.utc).replace(tzinfo=None)


def dasl_date(local: _dt.datetime) -> str:
    return quote(to_utc(local).strftime(DASL_DATE_FORMAT))


def parse_when(value: str, now: Optional[_dt.datetime] = None) -> _dt.datetime:
    """Parse ``7d`` / ``12h`` / ``30m`` / ``2w`` (ago), ``today``, ``yesterday``,
    ``tomorrow``, or an ISO date/datetime. Returns naive local time."""
    now = now or _dt.datetime.now()
    v = value.strip().lower()
    today = now.replace(hour=0, minute=0, second=0, microsecond=0)
    if v == "now":
        return now
    if v == "today":
        return today
    if v == "yesterday":
        return today - _dt.timedelta(days=1)
    if v == "tomorrow":
        return today + _dt.timedelta(days=1)
    m = _REL.match(v)
    if m:
        n, unit = int(m.group(1)), m.group(2).lower()
        delta = {"m": _dt.timedelta(minutes=n), "h": _dt.timedelta(hours=n),
                 "d": _dt.timedelta(days=n), "w": _dt.timedelta(weeks=n)}[unit]
        return now - delta
    try:
        return _dt.datetime.fromisoformat(value.strip())
    except ValueError as exc:
        raise ValueError(f"Unrecognised date {value!r}: use 7d, 12h, today, or YYYY-MM-DD[THH:MM]") from exc


def parse_future(value: str, now: Optional[_dt.datetime] = None) -> _dt.datetime:
    """Like :func:`parse_when` but relative offsets point *forward* (``7d`` = in 7 days)."""
    now = now or _dt.datetime.now()
    m = _REL.match(value.strip().lower())
    if m:
        back = parse_when(value, now)
        return now + (now - back)
    return parse_when(value, now)


@dataclass
class MailQuery:
    """Criteria for finding mail. All set criteria must match (AND)."""

    text: Optional[str] = None          # subject OR body
    subject: Optional[str] = None
    body: Optional[str] = None
    sender: Optional[str] = None        # name or address substring
    to: Optional[str] = None            # To/Cc display substring
    since: Optional[_dt.datetime] = None  # local time
    until: Optional[_dt.datetime] = None
    unread: Optional[bool] = None
    flagged: Optional[bool] = None
    has_attachments: Optional[bool] = None
    category: Optional[str] = None
    importance_high: bool = False
    # Text matching: True = ci_phrasematch (content index: word/phrase match, fast),
    # False = LIKE '%x%' (substring, scans every item: slow on big folders),
    # None = decide per folder (indexed when the store has Instant Search).
    indexed: Optional[bool] = None
    extra: List[str] = field(default_factory=list)  # raw DASL clauses

    def clauses(self, indexed: Optional[bool] = None) -> List[str]:
        use_index = self.indexed if self.indexed is not None else bool(indexed)
        m = phrase if use_index else like
        out: List[str] = []
        if self.text:
            out.append(f"({m(SUBJECT, self.text)} OR {m(BODY, self.text)})")
        if self.subject:
            out.append(m(SUBJECT, self.subject))
        if self.body:
            out.append(m(BODY, self.body))
        if self.sender:
            out.append(f"({like(FROM_NAME, self.sender)} OR {like(FROM_EMAIL, self.sender)}"
                       f" OR {like(SENDER_SMTP, self.sender)})")
        if self.to:
            out.append(f"({like(DISPLAY_TO, self.to)} OR {like(DISPLAY_CC, self.to)})")
        if self.since:
            out.append(f'"{RECEIVED}" >= {dasl_date(self.since)}')
        if self.until:
            out.append(f'"{RECEIVED}" < {dasl_date(self.until)}')
        if self.unread is not None:
            out.append(f'"{READ}" = {0 if self.unread else 1}')
        if self.flagged is not None:
            out.append(f'"{FLAG_STATUS}" = 2' if self.flagged else f'"{FLAG_STATUS}" <> 2')
        if self.has_attachments is not None:
            out.append(f'"{HAS_ATTACHMENT}" = {1 if self.has_attachments else 0}')
        if self.category:
            out.append(like(CATEGORIES, self.category))
        if self.importance_high:
            out.append(f'"{IMPORTANCE}" = 2')
        out.extend(self.extra)
        return out

    def to_filter(self, indexed: Optional[bool] = None) -> Optional[str]:
        """Full ``@SQL=`` filter string, or ``None`` if no criteria are set.
        ``indexed`` is the folder's capability, used when ``self.indexed`` is None."""
        c = self.clauses(indexed)
        return "@SQL=" + " AND ".join(c) if c else None


def calendar_filter(start: _dt.datetime, end: _dt.datetime) -> str:
    """Appointments overlapping ``[start, end)`` (local times)."""
    return (f'@SQL="{CAL_START}" < {dasl_date(end)} '
            f'AND "{CAL_END}" > {dasl_date(start)}')
