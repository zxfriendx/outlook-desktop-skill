# Driving classic Outlook through COM: patterns and gotchas

Lessons from this repo's live testing and from an earlier email-archive
project (`ost-analysis`, private) that pushed ~300k messages out of multi-GB
PSTs through the same API. Each item says what goes wrong and what this
package does about it.

## Connecting

- **Late binding works.** Unlike OneNote (vtable-only `IApplication`, needs
  `comtypes` + `QueryInterface`), Outlook is a normal `IDispatch` server:
  `win32com.client.Dispatch("Outlook.Application")` is enough. No `makepy`
  needed; enum values are hard-coded in `constants.py`.
- **Attach first.** Outlook is single-instance. `GetActiveObject` first, then
  `Dispatch` (`_com.attach_or_launch`). The first launch can take several seconds.
- **`CoInitialize` per thread.** Any thread that touches COM must call it.
- **Elevation mismatch.** If Outlook runs non-elevated and your shell is elevated
  (or vice versa), creation fails with `CO_E_SERVER_EXEC_FAILURE` (0x80080005).
  Run from a normal shell.
- **Busy server.** While a modal dialog is open, or during startup, calls fail
  with `RPC_E_CALL_REJECTED` (0x80010001) / `RPC_E_SERVERCALL_RETRYLATER`.
  `_com.call` retries these with backoff.
- **`Application.Session` == `GetNamespace("MAPI")`.**

## Security: the Object Model Guard

Out-of-process callers are "untrusted" (`Application.IsTrusted` is `False` for
us). Outlook then shows "A program is trying to access e-mail address
information..." / "...send an e-mail message on your behalf" prompts for
protected members (`Recipients`, `SenderEmailAddress`, `Send`, `SaveAs`,
`PropertyAccessor` on address properties, `GetExchangeUser`, ...), **unless**
Outlook sees an up-to-date antivirus product (the default "Warn me when
antivirus is inactive or out of date" setting), or policy says otherwise.

- On a normal machine with Defender healthy, there are no prompts (verified).
- `HKLM\SOFTWARE\Microsoft\Office\16.0\Outlook\Security\ObjectModelGuard`
  (2 = never warn) and Group Policy (`HKCU\Software\Policies\...\Outlook\Security`:
  `PromptOOMSend`, `PromptOOMAddressInformationAccess`, `AdminSecurityMode`)
  can change this; `doctor` reports them.
- If the user clicks **Deny**, the call fails with `E_ABORT` (0x80004004).
- When a prompt is up, every later call gets `RPC_E_CALL_REJECTED`; the retry
  loop waits briefly, then reports the error.

## Finding items fast

- **Never index big folders** with `Items.Item(i)` in a loop: one cross-process
  round trip per item, and indices shift if the folder changes. Use
  `Restrict` → `Sort` → `GetFirst`/`GetNext` and stop at the limit.
- **Use the search index.** On the 92k-item test inbox:

  | Filter | Time |
  | --- | --- |
  | `"urn:schemas:httpmail:subject" LIKE '%invoice%' OR ...textdescription LIKE ...` | **111 s** |
  | `"urn:schemas:httpmail:subject" LIKE '%invoice%'` (subject only) | 1.2 s |
  | `... ci_phrasematch 'invoice' OR ... ci_phrasematch 'invoice'` (subject + body) | **0.2 s** |

  `ci_phrasematch` uses Windows Search and only works when
  `Store.IsInstantSearchEnabled` is true. `Mailbox` checks that per folder and
  falls back to `LIKE`. `ci_phrasematch` matches words, not substrings
  ("voice" won't find "invoice"); `--substring` forces `LIKE`.
- **Jet vs DASL filters can't be mixed.** This package uses DASL (`@SQL=`) only.
- **Dates: Jet is local, DASL is UTC.** Verified: for the same wall-clock
  value, `[ReceivedTime] >= '09/21/2024 06:22 PM'` matched 1 item and
  `"urn:schemas:httpmail:datereceived" >= '09/21/2024 18:22'` matched 14 (EST is
  UTC-5). This is the "Restrict is off by my UTC offset" bug noted in
  `ost-analysis`. `query.to_utc` converts local datetimes before formatting.
  Jet date strings are also locale-parsed (`mm/dd` vs `dd/mm`), another reason to
  prefer DASL with ISO-style dates.
- **Quote literals** by doubling `'`.
- **`Items.Count` after `IncludeRecurrences = True`** is meaningless (int max).

## Dates coming back

pywin32 ≥ 300 returns COM `DATE`s as `pywintypes.datetime` with
`tzinfo=UTC`, but Outlook's `ReceivedTime`, `Start`, etc. are **local**
times. Verified: `ReceivedTime` = `18:22:46+00:00` while the UTC MAPI property
`PR_MESSAGE_DELIVERY_TIME` = `22:22:46+00:00` (machine on EST). Treating the
label as real shifts every time by the UTC offset. `_com.to_datetime` drops the
bogus tzinfo and maps Outlook's "none" date (1/1/4501) to `None`.

## Calendar

To expand recurring meetings: `Items.Sort("[Start]")`, then
`Items.IncludeRecurrences = True`, then `Restrict(...)`, all on the
**unrestricted** collection, in that order. Occurrences share the series'
`EntryID`; use start time to tell them apart.

## Addresses

Exchange senders/recipients have `X.500` DNs
(`/o=ExchangeLabs/ou=.../cn=Recipients/cn=...`) in `SenderEmailAddress` /
`Recipient.Address`. Resolve via `AddressEntry.GetExchangeUser().PrimarySmtpAddress`
(or `GetExchangeDistributionList()`), falling back to the `PR_SMTP_ADDRESS`
(`0x39FE001F`) property. `ost-analysis` needed a six-strategy offline
normalizer because it stored raw DNs at extraction time: resolve while the item
is open.

## Creating items

- `Application.CreateItem(olMailItem)` + `Save()` → the **default store's
  Drafts**. Even `Folder.Items.Add(olMailItem)` on a folder in another store
  saves to the default Drafts (verified, and it surprised us: early live tests
  leaked seeded messages into the real Drafts folder).
- A new `MailItem` is an unsent draft: no `ReceivedTime`, and `MarkAsTask`
  fails with *"Draft items cannot be marked..."*.
- To fabricate a received-looking message for tests inside a scratch PST:
  `Items.Add(olPostItem)` (saved in place), set `MessageClass = "IPM.Note"` and
  `PR_MESSAGE_DELIVERY_TIME`, then `Save()`. See `tests/live/test_live_mail.py`.
- `Attachment.Size` includes MAPI overhead (a 33-byte file reported 3,684 B).
- `Reply()`/`Forward()` return unsaved drafts with the quoted original; to add
  text in an HTML message, insert after the `<body>` tag rather than replacing
  `HTMLBody`.
- `Send()` moves the item to Outbox: its `EntryID` stops being valid. If the
  account isn't syncing in classic, mail sits in Outbox.

## Stores and PSTs (from `ost-analysis`)

- `AddStoreEx(path, olStoreUnicode=3)` creates/attaches a PST;
  `RemoveStore(store.GetRootFolder())` detaches it. A new PST's display name is
  "Outlook Data File" until you rename its root folder.
- Match stores by `FilePath`, but mapped drives are recorded as **UNC** paths
  (`\\?\UNC\server\share\...`): compare the path tail.
- **MAPI resource exhaustion**: after ~80 GB of PSTs opened in one session,
  `AddStore` fails ("failed to load for this session"). Process one PST per
  subprocess, `RemoveStore` after each, restart Outlook between batches.
- PSTs on read-only media can't be opened; copy them locally first.

## IDs

- `EntryID` is stable for an item's lifetime in a store, but **changes when an
  item moves** between stores (and for some store types, between folders).
  `move` returns the new ID.
- `GetItemFromID(entryId)` without `StoreID` only looks in the default store;
  `Mailbox.get` falls back to each store.
- pywin32 COM objects define `__call__`, so `callable(obj)` is always true. Don't
  use it to tell methods from objects (this caused an empty `folders` listing
  during development).
