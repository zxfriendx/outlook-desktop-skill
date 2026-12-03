"""Command-line interface: ``outlook-desktop`` (or ``python -m outlook_desktop``).

Read commands print a compact table, or JSON with ``--json``. Write commands
always print exactly one JSON line. Errors go to stderr as ``error: ...`` with
exit code 1 (2 for "classic Outlook is not available").
"""

from __future__ import annotations

import argparse
import datetime as _dt
import json
import sys
from typing import Any, Dict, List, Optional

from . import __version__
from .client import OutlookClient, OutlookError
from .mailbox import Mailbox
from .query import MailQuery, parse_future, parse_when


def _out(obj: Any) -> None:
    print(json.dumps(obj, ensure_ascii=False, default=str))


def _dump(obj: Any) -> None:
    print(json.dumps(obj, indent=2, ensure_ascii=False, default=str))


def _text_arg(args) -> str:
    if getattr(args, "text", None) is not None:
        return args.text.replace("\\n", "\n")
    if getattr(args, "file", None):
        with open(args.file, encoding="utf-8") as fh:
            return fh.read()
    if not sys.stdin.isatty():
        return sys.stdin.read()
    return ""


def _short(s: Optional[str], n: int) -> str:
    s = (s or "").replace("\r", " ").replace("\n", " ")
    return s if len(s) <= n else s[: n - 1] + "…"


def _print_items(rows: List[Dict[str, Any]], show_folder: bool = False) -> None:
    if not rows:
        print("(no items)")
        return
    for r in rows:
        k = r.get("kind")
        if k == "appointment" or (r.get("start") and k != "mail"):
            when = (r.get("start") or "")[:16].replace("T", " ")
            end = (r.get("end") or "")[11:16]
            line = f"{when}-{end}  {_short(r.get('subject'), 60)}"
            if r.get("location"):
                line += f"  @ {_short(r['location'], 30)}"
        elif k == "contact":
            line = f"{_short(r.get('name'), 30):30}  {_short(r.get('email'), 35):35}  {_short(r.get('company'), 25)}"
        else:
            when = (r.get("received") or r.get("sent") or "")[:16].replace("T", " ")
            marks = ("*" if r.get("unread") else " ") + ("!" if r.get("flagged") else " ") + \
                    ("@" if r.get("has_attachments") else " ")
            line = f"{when}  {marks} {_short(r.get('sender'), 24):24}  {_short(r.get('subject'), 70)}"
        if show_folder and r.get("folder"):
            line += f"  [{r['folder']}]"
        print(line)
        print(f"    id: {r.get('entry_id')}")


def _query(args) -> MailQuery:
    return MailQuery(
        text=getattr(args, "query", None),
        subject=args.subject, body=args.body, sender=args.sender, to=args.to,
        since=parse_when(args.since) if args.since else None,
        until=parse_when(args.until) if args.until else None,
        unread=True if args.unread else None,
        flagged=True if args.flagged else None,
        has_attachments=True if args.has_attachments else None,
        category=args.category,
        indexed=False if args.substring else None,
    )


# --------------------------------------------------------------------------- commands


def cmd_doctor(args) -> int:
    from .variant import detect
    a = detect()
    report: Dict[str, Any] = a.to_dict()
    if a.com_available and not args.no_connect:
        try:
            c = OutlookClient()
            report["connection"] = c.info()
            report["connection"]["stores"] = [s.to_dict() for s in c.stores()]
        except OutlookError as exc:
            report["connection"] = {"error": str(exc)}
            a.warnings.append(f"Could not connect: {exc}")
    if args.json:
        _dump(report)
    else:
        f = a.facts
        print(f"classic Outlook : {'installed' if a.classic_installed else 'NOT installed'}"
              f"  ({f.classic_exe or '-'}, Office {f.office_version or '?'} {f.office_platform or ''})")
        print(f"new Outlook     : {'installed (' + f.new_outlook_package + ')' if a.new_installed else 'not installed'}")
        print(f"COM available   : {a.com_available}")
        print(f"toggle -> new   : {a.toggle_redirects_to_new} (UseNewOutlook={f.use_new_outlook}, "
              f"policy={f.migration_policy})")
        print(f"running         : {', '.join(f.running) or 'none'}")
        conn = report.get("connection")
        if isinstance(conn, dict) and "error" not in conn:
            print(f"connected       : Outlook {conn.get('version')} profile={conn.get('profile')!r} "
                  f"trusted={conn.get('trusted')}")
            for s in conn.get("stores", []):
                print(f"  store: {s['name']}{' (default)' if s['is_default'] else ''}  "
                      f"[{s['kind']}] {s['file_path'] or ''}")
        for w in a.warnings:
            print(f"warning: {w}")
    return 0 if a.com_available else 2


def cmd_stores(args) -> int:
    stores = [s.to_dict() for s in OutlookClient().stores()]
    if args.json:
        _dump(stores)
    else:
        for s in stores:
            print(f"{s['name']}{'  (default)' if s['is_default'] else ''}  [{s['kind']}]"
                  f"  {s['file_path'] or ''}")
    return 0


def cmd_folders(args) -> int:
    c = OutlookClient()
    root = c.folder(args.root) if args.root else None
    rows = [f.to_dict() for f in c.walk(root, max_depth=args.depth, counts=not args.no_counts)]
    if args.json:
        _dump(rows)
    else:
        for f in rows:
            counts = "" if f["item_count"] is None else f"  ({f['item_count']} items, {f['unread'] or 0} unread)"
            print(f"{'    ' * f['depth']}{f['name'] if f['depth'] else f['path']}{counts}")
    return 0


def cmd_list(args) -> int:
    rows = Mailbox().list(args.folder, _query(args), limit=args.limit, oldest_first=args.oldest)
    _dump(rows) if args.json else _print_items(rows)
    return 0


def cmd_search(args) -> int:
    folders = args.folders or ["inbox", "sent"]
    rows = Mailbox().search(_query(args), folders=folders, limit=args.limit)
    _dump(rows) if args.json else _print_items(rows, show_folder=True)
    return 0


def cmd_read(args) -> int:
    from .items import to_markdown
    body = "html" if args.format == "html" else "text"
    d = Mailbox().read(args.id, body=body, max_body=args.max_body)
    if args.format == "json":
        _dump(d)
    elif args.format == "html":
        print(d.get("body", ""))
    else:
        print(to_markdown(d))
    return 0


def cmd_thread(args) -> int:
    rows = Mailbox().thread(args.id, limit=args.limit)
    _dump(rows) if args.json else _print_items(rows, show_folder=False)
    return 0


def cmd_attachments(args) -> int:
    mb = Mailbox()
    if not args.output:
        _dump(mb.read(args.id, body="none")["attachments"])
        return 0
    _out(mb.save_attachments(args.id, args.output, which=args.index or None,
                             include_inline=args.include_inline))
    return 0


def cmd_draft(args) -> int:
    body = _text_arg(args)
    _out(Mailbox().draft(
        to=args.to, cc=args.cc, bcc=args.bcc, subject=args.subject or "",
        body="" if args.html else body, html_body=body if args.html else None,
        attachments=args.attach or [], account=args.account))
    return 0


def cmd_reply(args) -> int:
    _out(Mailbox().reply(args.id, _text_arg(args), reply_all=args.all))
    return 0


def cmd_forward(args) -> int:
    _out(Mailbox().forward(args.id, to=args.to, cc=args.cc, body=_text_arg(args)))
    return 0


def cmd_send(args) -> int:
    _out(Mailbox().send(args.id))
    return 0


def cmd_move(args) -> int:
    _out(Mailbox().move(args.id, args.folder))
    return 0


def cmd_mark(args) -> int:
    read = True if args.read else (False if args.unread else None)
    flag = "on" if args.flag else ("off" if args.unflag else ("complete" if args.complete else None))
    _out(Mailbox().mark(args.id, read=read, flag=flag,
                        add_categories=args.add_category or [],
                        remove_categories=args.remove_category or []))
    return 0


def cmd_delete(args) -> int:
    _out(Mailbox().delete(args.id))
    return 0


def cmd_open(args) -> int:
    _out(Mailbox().display(args.id))
    return 0


def cmd_events(args) -> int:
    start = parse_when(args.start) if args.start else _dt.datetime.now().replace(
        hour=0, minute=0, second=0, microsecond=0)
    end = parse_future(args.end) if args.end else start + _dt.timedelta(days=7)
    rows = Mailbox().events(start, end, calendar=args.calendar, limit=args.limit)
    _dump(rows) if args.json else _print_items(rows)
    return 0


def cmd_create_event(args) -> int:
    start = parse_when(args.start)
    if args.end:
        end = parse_when(args.end)
    else:
        end = start + _dt.timedelta(minutes=args.duration)
    _out(Mailbox().create_event(
        args.subject, start, end, location=args.location or "", body=_text_arg(args),
        attendees=args.attendees, reminder_minutes=args.reminder, all_day=args.all_day,
        calendar=args.calendar))
    return 0


def cmd_contacts(args) -> int:
    rows = Mailbox().contacts(args.text, limit=args.limit)
    _dump(rows) if args.json else _print_items(rows)
    return 0


def cmd_resolve(args) -> int:
    _out(Mailbox().resolve(args.name))
    return 0


# --------------------------------------------------------------------------- parser


def _filters(p: argparse.ArgumentParser) -> None:
    g = p.add_argument_group("filters")
    g.add_argument("--from", dest="sender", help="sender name or address contains")
    g.add_argument("--to", help="To/Cc contains")
    g.add_argument("--subject", help="subject contains")
    g.add_argument("--body", help="body contains")
    g.add_argument("--since", help="received on/after: 7d, 12h, today, 2026-11-01")
    g.add_argument("--until", help="received before (same formats)")
    g.add_argument("--unread", action="store_true")
    g.add_argument("--flagged", action="store_true")
    g.add_argument("--has-attachments", action="store_true")
    g.add_argument("--category")
    g.add_argument("--substring", action="store_true",
                   help="match text as a raw substring (LIKE) instead of using the search "
                        "index; finds partial words but is slow on large folders")
    p.add_argument("-n", "--limit", type=int, default=25)
    p.add_argument("--json", action="store_true")


def _body_opts(p: argparse.ArgumentParser) -> None:
    g = p.add_mutually_exclusive_group()
    g.add_argument("--text", help="body text (\\n for newlines)")
    g.add_argument("--file", help="read the body from a UTF-8 file")


def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="outlook-desktop",
        description="Read and write classic Outlook for Windows via its COM object model.")
    ap.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("doctor", help="detect classic vs new Outlook, check COM, list stores")
    p.add_argument("--json", action="store_true")
    p.add_argument("--no-connect", action="store_true", help="don't start/attach to Outlook")
    p.set_defaults(fn=cmd_doctor)

    p = sub.add_parser("stores", help="list mail stores (accounts, PST/OST files)")
    p.add_argument("--json", action="store_true")
    p.set_defaults(fn=cmd_stores)

    p = sub.add_parser("folders", help="folder tree with item/unread counts")
    p.add_argument("root", nargs="?", help="start folder (default: all stores)")
    p.add_argument("--depth", type=int, default=3)
    p.add_argument("--no-counts", action="store_true", help="faster: skip item counts")
    p.add_argument("--json", action="store_true")
    p.set_defaults(fn=cmd_folders)

    p = sub.add_parser("list", help="list items in a folder, newest first")
    p.add_argument("folder", nargs="?", default="inbox")
    p.add_argument("--oldest", action="store_true", help="oldest first")
    _filters(p)
    p.set_defaults(fn=cmd_list)

    p = sub.add_parser("search", help="find mail by text and filters across folders")
    p.add_argument("query", nargs="?", help="text in subject or body")
    p.add_argument("--in", dest="folders", action="append",
                   help="folder to search (repeatable; default inbox + sent)")
    _filters(p)
    p.set_defaults(fn=cmd_search)

    p = sub.add_parser("read", help="read one item")
    p.add_argument("id")
    p.add_argument("-f", "--format", choices=["md", "json", "html"], default="md")
    p.add_argument("--max-body", type=int, default=None, help="truncate body to N chars")
    p.set_defaults(fn=cmd_read)

    p = sub.add_parser("thread", help="messages in the same conversation")
    p.add_argument("id")
    p.add_argument("-n", "--limit", type=int, default=50)
    p.add_argument("--json", action="store_true")
    p.set_defaults(fn=cmd_thread)

    p = sub.add_parser("attachments", help="list (or save with -o) an item's attachments")
    p.add_argument("id")
    p.add_argument("-o", "--output", help="directory to save into")
    p.add_argument("--index", type=int, action="append", help="only this attachment (repeatable)")
    p.add_argument("--include-inline", action="store_true", help="also save inline images")
    p.set_defaults(fn=cmd_attachments)

    p = sub.add_parser("draft", help="create a new message in Drafts (does NOT send)")
    p.add_argument("--to", action="append")
    p.add_argument("--cc", action="append")
    p.add_argument("--bcc", action="append")
    p.add_argument("-s", "--subject")
    p.add_argument("--html", action="store_true", help="body is HTML")
    p.add_argument("--attach", action="append", help="file to attach (repeatable)")
    p.add_argument("--account", help="send-from account SMTP address")
    _body_opts(p)
    p.set_defaults(fn=cmd_draft)

    p = sub.add_parser("reply", help="create a reply draft (does NOT send)")
    p.add_argument("id")
    p.add_argument("--all", action="store_true", help="reply all")
    _body_opts(p)
    p.set_defaults(fn=cmd_reply)

    p = sub.add_parser("forward", help="create a forward draft (does NOT send)")
    p.add_argument("id")
    p.add_argument("--to", action="append", required=True)
    p.add_argument("--cc", action="append")
    _body_opts(p)
    p.set_defaults(fn=cmd_forward)

    p = sub.add_parser("send", help="send an existing draft by id")
    p.add_argument("id")
    p.set_defaults(fn=cmd_send)

    p = sub.add_parser("move", help="move an item to a folder")
    p.add_argument("id")
    p.add_argument("folder")
    p.set_defaults(fn=cmd_move)

    p = sub.add_parser("mark", help="read/unread, flag, categories")
    p.add_argument("id")
    g = p.add_mutually_exclusive_group()
    g.add_argument("--read", action="store_true")
    g.add_argument("--unread", action="store_true")
    g2 = p.add_mutually_exclusive_group()
    g2.add_argument("--flag", action="store_true")
    g2.add_argument("--unflag", action="store_true")
    g2.add_argument("--complete", action="store_true")
    p.add_argument("--add-category", action="append")
    p.add_argument("--remove-category", action="append")
    p.set_defaults(fn=cmd_mark)

    p = sub.add_parser("delete", help="move an item to Deleted Items")
    p.add_argument("id")
    p.set_defaults(fn=cmd_delete)

    p = sub.add_parser("open", help="show an item in an Outlook window")
    p.add_argument("id")
    p.set_defaults(fn=cmd_open)

    p = sub.add_parser("events", help="calendar events in a range (recurrences expanded)")
    p.add_argument("--from", dest="start", help="start (default today 00:00)")
    p.add_argument("--to", dest="end", help="end: date or offset like 7d (default start+7d)")
    p.add_argument("--calendar", default="calendar")
    p.add_argument("-n", "--limit", type=int, default=200)
    p.add_argument("--json", action="store_true")
    p.set_defaults(fn=cmd_events)

    p = sub.add_parser("create-event", help="create an appointment (meeting requests are NOT sent)")
    p.add_argument("subject")
    p.add_argument("--start", required=True, help="YYYY-MM-DDTHH:MM (local)")
    g = p.add_mutually_exclusive_group()
    g.add_argument("--end")
    g.add_argument("--duration", type=int, default=30, help="minutes (default 30)")
    p.add_argument("--location")
    p.add_argument("--attendees", action="append")
    p.add_argument("--reminder", type=int, help="reminder minutes before start")
    p.add_argument("--all-day", action="store_true")
    p.add_argument("--calendar", help="calendar folder (default: default calendar)")
    _body_opts(p)
    p.set_defaults(fn=cmd_create_event)

    p = sub.add_parser("contacts", help="search Contacts by name, email or company")
    p.add_argument("text")
    p.add_argument("-n", "--limit", type=int, default=25)
    p.add_argument("--json", action="store_true")
    p.set_defaults(fn=cmd_contacts)

    p = sub.add_parser("resolve", help="resolve a name against the address book")
    p.add_argument("name")
    p.set_defaults(fn=cmd_resolve)
    return ap


def main(argv: Optional[List[str]] = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")  # emoji/Unicode subjects on cp1252 consoles
        except Exception:
            pass
    args = build_parser().parse_args(argv)
    try:
        return args.fn(args) or 0
    except (OutlookError, ValueError, OSError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        return 130


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
