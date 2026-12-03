# The desktop-COM skill pattern

This repo and [onenote-desktop-skill](https://github.com/zxfriendx/onenote-desktop-skill)
follow one recipe for "let an AI agent drive a Windows Office app on this PC,
with no cloud API, no app registration and no sign-in". It should carry over
to Word, Excel, PowerPoint, Visio or any other app with a COM automation server.

## Layers

```text
SKILL.md              <- what the agent reads: when to use it, commands, safety rules
cli.py                <- stable command surface; JSON out, "error: ..." + exit 1 on failure
mailbox.py            <- task-level operations returning plain dicts (find, read, draft, send...)
items.py / query.py   <- pure logic: serialisers, filter builders. Unit-tested without the app
client.py             <- the app's object model: connect, resolve paths/IDs, wrap errors
_com.py               <- app-agnostic COM plumbing (copy as-is into the next skill)
variant.py            <- "is the automatable app actually here?" detection + doctor
tests/                <- fakes shaped like COM objects; tests/live/ opt-in against the real app
```

## Rules that made both skills work

1. **Detect before you connect.** Office has non-COM variants (new Outlook,
   "OneNote for Windows 10"). A `doctor` command should say which one is
   installed and why automation will or won't work, before the agent gets a
   confusing COM error.
2. **Pick the binding per app.** Outlook: `IDispatch` late binding via pywin32.
   OneNote: vtable-only, so `comtypes` + type library + `QueryInterface`. Try
   `Dispatch` first; if methods fail with "member not found", go early-bound.
3. **Attach, then launch.** `GetActiveObject` before `Dispatch`: single-instance
   apps and the user's open session.
4. **Wrap every call.** One `call(fn, action)` helper retries busy errors and turns
   `com_error` into `"<action> failed (HRESULT 0x...): <server text>"`. Agents
   recover far better from that than from a traceback.
5. **Human addresses in, IDs out.** Accept paths like `Notebook/Section/Page` or
   `store/Inbox/Sub`, case-insensitive. Every result includes the app's stable
   ID so follow-ups don't re-resolve (or hit duplicate names).
6. **Plain data at the boundary.** Operations return dicts/lists of JSON-able
   values; never hand COM objects to the CLI or the agent.
7. **Pure logic stays pure.** Filters, converters and serialisers take values or
   duck-typed objects, so CI runs on Linux with fakes.
8. **Fakes mimic COM's shape:** 1-based `Count`/`Item(i)`, cursors, methods that
   record their arguments, so tests can assert call *order* (e.g. Outlook's
   Sort → IncludeRecurrences → Restrict).
9. **A live suite that can't hurt the user.** Opt-in env var; work in a
   throwaway container (temp notebook, temp PST) and remove it afterwards. Check
   where the app really puts things: Outlook saves new mail to the *default*
   Drafts, whichever folder you created it from.
10. **Safety in the API, not just in the prompt.** Composing never sends; deleting
    goes to the recycle bin / Deleted Items; destructive operations are separate
    commands the skill tells the agent to confirm with the user first.
11. **Measure the slow paths.** COM is cross-process; one round trip per item
    hurts. Use the app's bulk/query APIs (Outlook `Restrict` + search index,
    OneNote `GetHierarchy`/`FindPages`) and stop at a limit.
12. **Write gotchas down** (`docs/research/`), with what was measured and how.

## Starting a new skill from this template

1. Copy `_com.py`, `tests/fake_*` scaffolding, `tests/live/conftest.py`,
   `pyproject.toml`, CI workflow and `.gitattributes`.
2. Write `variant.py` for the app: COM CLSID → `LocalServer32` path, Click-to-Run
   version, any non-COM sibling app.
3. Write `client.py`: connect, resolve addresses, list containers.
4. Write the task operations and a CLI with `doctor` first.
5. Write `SKILL.md`: frontmatter `name` + `description` (what it does and when to
   use it), check-it's-available, addressing, read commands, write commands,
   rules for writing, troubleshooting.
6. Add live tests in a throwaway container before adding any write command.
