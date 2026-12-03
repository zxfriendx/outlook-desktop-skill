# Backlog

Work items, roughly in priority order. Status: ☐ todo · ◐ in progress · ☑ done.
Each item lists the user problem it solves and what "done" means.

## 0. Foundations ☑
*Everything below builds on these.*
- `doctor`: classic vs. new Outlook detection (COM registration, MSIX package,
  toggle/migration policy, Object Model Guard policy, running processes), profile
  and store listing.
- App-agnostic COM layer (`_com.py`): attach-or-launch, busy retry, HRESULT
  messages, date normalisation.
- Folder addressing by keyword / store path / EntryID; folder tree.
- Offline unit tests with COM-shaped fakes (Linux + Windows CI).
- Live suite (`OUTLOOK_LIVE=1`) in a throwaway PST that is detached afterwards.

## 1. Find and search email ☑ (key feature)
*"Find the invoice Acme sent last month."*
- `search` / `list` with text, sender, recipient, date range, unread, flagged,
  attachments and category filters; multiple folders; newest first; limit.
- Uses the Windows Search index (`ci_phrasematch`) when the store is indexed,
  `LIKE` otherwise or with `--substring`. Dates converted to UTC for DASL.
- `read` (Markdown/JSON/HTML, body truncation), `thread`, `attachments` list/save.
- Done: unit tests for filter building and ordering; live tests for search,
  date filters and attachment save; measured 0.2 s on a 92k-item inbox.

## 2. Create and send a message with an attachment ◐ (key feature)
*"Email the report to Jane."*
- ☑ `draft` with To/Cc/Bcc, plain or HTML body, multiple attachments, send-from
  account; `reply`/`reply --all`/`forward` drafts; `send` an existing draft,
  refusing unresolved recipients or already-sent items.
- ☑ Live test: draft with attachment → read back → save attachment.
- ☐ Live test that really sends (`OUTLOOK_LIVE_SEND_TO`) **run on a profile with
  a syncing account** and confirm delivery (check Sent Items, then the
  recipient's inbox). *Needs a human to pick the recipient address.*
- ☐ `send` reports where the message went (Outbox vs. Sent Items) after a short
  wait, and warns when the account is offline.
- ☐ Markdown bodies: `--markdown` converts to HTML (reuse the dialect from the
  OneNote skill) so agents can write formatted mail.
- ☐ `draft --send` one-shot for scripted use, hidden behind an explicit flag
  and still documented as "ask first" in SKILL.md.
- ☐ Signatures: optionally append the account's default signature (it's only
  inserted automatically when an Inspector is displayed).
- Done when: the real-send live test passes and the agent flow in SKILL.md
  (draft → show → confirm → send) has been exercised end to end.

## 3. Safer automation ☐
*An agent should never surprise the user.*
- `--dry-run` on `move`, `mark`, `delete`, `send`: print what would change.
- Bulk operations (`move`/`mark`/`delete` on a search) with a required
  `--confirm N` that must equal the number of matched items.
- Audit log of write operations (local JSONL) the user can review.
- Done when: unit tests cover dry-run output; live test for a bulk move.

## 4. Faster bulk reads with `Table` ☐
*Summarising hundreds of messages shouldn't take minutes.*
- `Folder.GetTable(filter)` with chosen columns returns rows without opening
  items; use it for `list`/`search` when no per-item fields are needed.
- `export FOLDER -o DIR` to `.md`/`.eml`/JSON with an incremental manifest (same
  design as the OneNote exporter).
- Done when: `list -n 1000` is at least 5× faster than today on a large folder (measured).

## 5. Cross-store search with `AdvancedSearch` ☐
*"Search everywhere" without naming folders.*
- `search --everywhere` using `Application.AdvancedSearch` (async; wait on
  `AdvancedSearchComplete` or poll `Search.Results`) across all stores/subfolders.
- Done when: live test finds items in a nested folder of the scratch PST.

## 6. MCP server ☐
*Claude Desktop and other MCP clients have no shell.*
- `outlook-desktop mcp` (optional `[mcp]` extra) exposing search, read, list,
  events, draft and reply, with `send`/`delete`/`move` marked destructive.
- Done when: an MCP client lists tools and runs search → draft; README has the config snippet.

## 7. Calendar and tasks depth ☐
- Respond to meeting requests (accept/tentative/decline, optional message).
- Free/busy lookup for attendees (`Recipient.FreeBusy`).
- Tasks: list open tasks, create, complete. To-Do flagged mail as tasks.
- Distinguish recurring occurrences (series ID + occurrence start).

## 8. Rules, categories and folders ☐
- `create-folder`, `rename-folder`, list/create categories with colours.
- Read-only listing of Outlook rules.

## 9. PST/OST utilities ☐
*Lessons from the email-archive project.*
- `attach-pst PATH` / `detach-pst NAME` (`AddStoreEx`/`RemoveStore`), matching
  stores by path tail (mapped drives are recorded as UNC paths).
- Batch mode guidance and a helper for one-subprocess-per-PST work to avoid
  MAPI resource exhaustion.

## 10. Easier install and packaging ☐
- Claude Code plugin + marketplace manifests (`/plugin install`).
- SKILL.md fallback to `python -m outlook_desktop` when Scripts isn't on PATH.
- PowerShell-only fallback snippets for machines without Python.

## 11. Public-repo polish ☐
- CHANGELOG, CONTRIBUTING, issue/PR templates, tagged release.
- Screenshot/GIF in the README: **needs a human** (recording the real app).
- Verify on Exchange/Microsoft 365 work mailboxes (X.500 sender resolution, GAL
  `resolve`, Object Model Guard under corporate policy): **needs a work profile**.
- Verify on non-English Outlook (folder keywords use default-folder IDs, so they
  should already be language-independent).
