# outlook-desktop-skill

Python package + CLI + Agent Skill that drives **classic Outlook** via COM (pywin32).
Sibling of `../onenote-extractor` (onenote-desktop-skill); shared layout in `docs/framework.md`.

- `src/outlook_desktop/`: `_com.py` (app-agnostic COM helpers), `variant.py` (classic vs new
  detection), `client.py` (connect, stores, folder paths), `query.py` (DASL filters),
  `items.py` (COM item -> dict), `mailbox.py` (operations), `cli.py`.
- Tests: `pytest` (fakes in `tests/fake_outlook.py`); live: `OUTLOOK_LIVE=1 pytest tests/live`
  (throwaway PST). Real send only with `OUTLOOK_LIVE_SEND_TO`.
- Gotchas live in `docs/research/outlook-com-object-model.md`. Key ones: DASL dates are UTC,
  pywin32 mislabels local times as UTC, `Items.Add(olMailItem)` saves to the DEFAULT Drafts
  (never seed test mail that way), COM objects are always `callable()`.
- Never send real mail or touch the user's folders while testing without asking.
