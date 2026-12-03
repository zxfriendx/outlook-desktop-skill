# outlook-desktop-skill

Search, read, draft and **send** email from the **classic Outlook desktop app**
on Windows, from Python, the command line, or an AI agent. It talks to Outlook
through its own COM object model, so there's no Microsoft Graph, no Azure app
registration and no sign-in: it works with whatever mailboxes classic Outlook on
your PC has open (see [Status](#status) for what has been verified).

Three ways to use it:

- **A skill for AI agents.** [`SKILL.md`](SKILL.md) teaches Claude Code (or any
  agent that supports Agent Skills) to find mail, read it, and draft replies,
  without sending anything until you approve.
- **A CLI**, `outlook-desktop`: `search`, `list`, `read`, `draft`, `send`,
  `reply`, `move`, `events`...
- **A Python library**: `Mailbox`, `MailQuery`, `OutlookClient`.

```text
$ outlook-desktop search invoice --from acme --since 30d
2026-11-28 09:14  * @ Acme Billing              Invoice 1042 for November  [me@example.com/Inbox]
    id: 00000000A1B2...

$ outlook-desktop draft --to ap@acme.com -s "Re: Invoice 1042" --text "Paid, receipt attached." --attach receipt.pdf
{"entry_id": "00000000C3D4...", "subject": "Re: Invoice 1042", "to": "ap@acme.com", "drafted": true}

$ outlook-desktop send 00000000C3D4...
{"sent": true, "subject": "Re: Invoice 1042", "to": "ap@acme.com"}
```

In list output, `*` = unread, `!` = flagged, `@` = has attachments.

## Status

Alpha (0.1.0). Verified against Microsoft 365 Apps classic Outlook 16.0 (x64) on
Windows 11, with IMAP and PST stores, by the opt-in live test suite:

| Area | State |
| --- | --- |
| `doctor`, stores, folders | Verified live |
| `search` / `list` / `read` / `attachments` | Verified live (including a 92k-message inbox) |
| `draft` with attachments, `move`, `mark`, `delete` | Verified live |
| `send` | Unit-tested; a real send is not yet in the verified set ([BACKLOG](BACKLOG.md) item 2) |
| `reply`, `forward`, `thread`, `events`, `create-event`, `contacts`, `resolve` | Unit-tested; light live use only |
| Exchange / Microsoft 365 work mailboxes (X.500 → SMTP, GAL) | Implemented, not yet verified |

## Classic vs. new Outlook

Only **classic Outlook** (`OUTLOOK.EXE`, part of Microsoft 365 Apps / Office
2016–2024) has a COM API. **New Outlook for Windows** (`olk.exe`) is a web app
with no COM, VBA, MAPI or COM add-ins; automating it means Microsoft Graph.
Both are often installed side by side, and `outlook-desktop doctor` tells you
which you have and whether classic's data is current. Details:
[docs/research/new-vs-classic-outlook.md](docs/research/new-vs-classic-outlook.md).

## Requirements

- Windows with **classic Outlook** configured with at least one account or PST
- Python 3.9+ (`pywin32` is installed automatically)

## Install

### As a Claude Code skill

```powershell
git clone https://github.com/zxfriendx/outlook-desktop-skill "$env:USERPROFILE\.claude\skills\outlook-desktop"
pip install -e "$env:USERPROFILE\.claude\skills\outlook-desktop"
outlook-desktop doctor
```

Restart Claude Code and ask things like *"find the invoice Acme sent last
month"*, *"what's on my calendar this week?"* or *"reply to Jane's last email
saying I'll be there, and attach the agenda"*. The skill makes the agent draft
first, show you the draft, and send only after you say so.

### As a CLI / library

```powershell
pip install git+https://github.com/zxfriendx/outlook-desktop-skill
```

## CLI reference

| Command | What it does |
| --- | --- |
| `doctor [--json]` | Classic/new Outlook detection, COM check, profile, stores, security policy. |
| `stores` | Mail stores (accounts, PST/OST files). |
| `folders [ROOT] [--depth N] [--no-counts]` | Folder tree with item and unread counts (`--no-counts` is faster). |
| `list [FOLDER] [filters]` | Items in a folder, newest first (`--oldest` to flip). |
| `search [TEXT] [--in FOLDER]... [filters]` | Search subject/body across folders (default inbox + sent). |
| `read ID [-f md\|json\|html] [--max-body N]` | One item with headers, recipients, attachments and body. |
| `thread ID` | All messages in the item's conversation. |
| `attachments ID [-o DIR] [--index N]... [--include-inline]` | List, or save, attachments (inline images skipped unless asked). |
| `draft --to A [--cc A] [--bcc A] -s SUBJECT [--text T\|--file F] [--attach F]... [--html] [--account SMTP]` | New message saved to the default mailbox's Drafts. **Does not send.** |
| `reply ID [--all] [--text\|--file]` / `forward ID --to A [--cc A] [--text\|--file]` | Reply/forward draft with your text above the quote. **Does not send.** |
| `send ID` | Send an existing draft (refuses unresolved recipients). |
| `move ID FOLDER` | Move; prints the new ID. |
| `mark ID [--read\|--unread] [--flag\|--unflag\|--complete] [--add-category C] [--remove-category C]` | Status, flags, categories. |
| `delete ID` | Move to Deleted Items (the account's Trash folder on IMAP). |
| `open ID` | Show the item in an Outlook window. |
| `events [--from WHEN] [--to WHEN] [--calendar FOLDER]` | Calendar events in a range (default: today + 7 days), recurrences expanded. |
| `create-event SUBJECT --start T [--end T\|--duration M] [--location L] [--attendees A]... [--reminder M] [--all-day] [--calendar FOLDER]` | Appointment, or a meeting request that is saved but **not sent**. |
| `contacts TEXT` / `resolve NAME` | Search Contacts / resolve against the address book. |

**Folders**: `inbox`, `sent`, `drafts`, `deleted`, `junk`, `calendar`... plus
subfolders (`inbox/Receipts`), or store-qualified (`me@example.com/Inbox/Receipts`,
`Archive/inbox`), case-insensitive, `/` or `\`.

**Filters**: `--from`, `--to`, `--subject`, `--body`, `--since`, `--until`
(`7d`, `12h`, `today`, `yesterday`, `2026-11-01`, `2026-11-01T09:30`),
`--unread`, `--flagged`, `--has-attachments`, `--category`, `--substring`,
`-n/--limit`, `--json`.

Text search uses Outlook's **Windows Search index** when the store is indexed:
whole-word matching that is fast even on 100k-message folders (0.2 s vs 111 s
for a substring scan, measured). `--substring` forces a raw substring scan.

Bodies for `draft`, `reply`, `forward` and `create-event` come from `--text`
(`
` for newlines), `--file`, or piped stdin. `--to`, `--cc`, `--bcc` and
`--attendees` can be repeated or take `;`/`,`-separated lists; repeat `--attach`
once per file.

Write commands print one JSON line. Errors print `error: ...` to stderr and exit 1;
`doctor` exits 2 when classic Outlook can't be automated.

## Python library

```python
from outlook_desktop import Mailbox, MailQuery, parse_when

mb = Mailbox()

# Find
hits = mb.search(MailQuery(text="invoice", sender="acme", since=parse_when("30d"),
                           has_attachments=True), folders=["inbox", "Archive/inbox"])
msg = mb.read(hits[0]["entry_id"], max_body=5000)   # dict: sender, to, cc, attachments, body...
mb.save_attachments(hits[0]["entry_id"], "out/")

# Draft, then send
d = mb.draft(to=["ap@acme.com"], subject="Re: Invoice", body="Paid.", attachments=["receipt.pdf"])
mb.send(d["entry_id"])

# Calendar
import datetime as dt
for e in mb.events(dt.datetime.now(), dt.datetime.now() + dt.timedelta(days=7)):
    print(e["start"], e["subject"])
```

Lower level: `OutlookClient().folder("inbox/Receipts")` returns the COM folder;
`OutlookClient().session` is the MAPI `Namespace`.

## Safety

- Composing (`draft`, `reply`, `forward`, meeting invites) never sends. `send` is
  a separate, explicit step, and the skill tells agents to get your approval first.
- `delete` moves to Deleted Items (Trash on IMAP accounts); nothing is purged.
- Outlook's own **Object Model Guard** still applies: if your antivirus is
  inactive, Outlook asks you before a program reads addresses or sends mail.
- Everything runs locally against your Outlook profile. Nothing is sent anywhere
  except mail you explicitly `send`.

## Troubleshooting

| Symptom | Cause / fix |
| --- | --- |
| `doctor`: only new Outlook installed | No COM API. Install classic Outlook (Microsoft 365 Apps) or use Graph. |
| Results look months old | Classic Outlook isn't syncing that account (common if you use new Outlook day to day). Open classic Outlook and let it sync. |
| `CO_E_SERVER_EXEC_FAILURE` | Outlook and your shell run at different privilege levels (one elevated). |
| `HRESULT 0x80004004` | You (or policy) denied an Object Model Guard prompt. |
| `RPC_E_CALL_REJECTED` | A dialog is open in Outlook; close it. |
| Search misses partial words | Index search matches words; use `--substring` (with `--since`). |
| Sent mail stuck in Outbox | The sending account is offline in classic Outlook. |

More gotchas, with measurements:
[docs/research/outlook-com-object-model.md](docs/research/outlook-com-object-model.md).

## How it works

Outlook exposes `Outlook.Application` as a normal `IDispatch` automation server,
so this package uses pywin32 late binding (no generated type library). Search
uses `Items.Restrict` with DASL (`@SQL=`) filters: one syntax, UTC dates,
`ci_phrasematch` against the search index when available, then
`Sort` + `GetFirst`/`GetNext` so only the requested number of items cross the
process boundary. Times are normalised (pywin32 labels Outlook's local times as
UTC). Exchange X.500 sender/recipient addresses are resolved to SMTP while the
item is open.

The package follows a reusable layout for desktop-COM agent skills, shared with
[onenote-desktop-skill](https://github.com/zxfriendx/onenote-desktop-skill):
[docs/framework.md](docs/framework.md).

## Development

```powershell
python -m venv .venv; .venv\Scripts\activate
pip install -e ".[dev]"
pytest                                    # fakes only; runs on any OS
$env:OUTLOOK_LIVE=1; pytest tests/live -v # real Outlook, in a throwaway PST
$env:OUTLOOK_LIVE_SEND_TO="you@example.com"; pytest tests/live -k send   # really sends one mail
```

The live suite attaches a temporary PST, does its work there and detaches it,
so your folders aren't changed. Drafts created by `draft` are moved into the
temporary PST immediately.

Roadmap: [BACKLOG.md](BACKLOG.md).

## License

MIT
