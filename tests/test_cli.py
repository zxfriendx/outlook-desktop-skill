import json

import pytest

from outlook_desktop import cli


@pytest.fixture
def wired(monkeypatch, client):
    """Point every CLI command at the fake session."""
    from outlook_desktop import mailbox as mb_mod

    monkeypatch.setattr(cli, "OutlookClient", lambda: client)
    monkeypatch.setattr(cli, "Mailbox", lambda: mb_mod.Mailbox(client))
    return client


def run(capsys, *argv):
    code = cli.main(list(argv))
    out, err = capsys.readouterr()
    return code, out, err


def test_version(capsys):
    with pytest.raises(SystemExit):
        cli.main(["--version"])
    assert "outlook-desktop" in capsys.readouterr().out


def test_search_json(wired, session, capsys):
    session.inbox.Items.predicate = lambda i: "Invoice" in i.Subject
    code, out, _ = run(capsys, "search", "invoice", "--in", "inbox", "--json", "--since", "2026-01-01")
    assert code == 0
    rows = json.loads(out)
    assert rows[0]["subject"] == "Invoice 42" and rows[0]["entry_id"]
    flt = session.inbox.Items.log[0][1]
    assert "datereceived" in flt and "ci_phrasematch 'invoice'" in flt


def test_search_substring_flag(wired, session, capsys):
    run(capsys, "search", "voic", "--in", "inbox", "--substring")
    assert "LIKE '%voic%'" in session.inbox.Items.log[0][1]


def test_list_human_output(wired, capsys):
    code, out, _ = run(capsys, "list", "inbox", "-n", "1")
    assert code == 0 and "Lunch?" in out and "id: " in out


def test_draft_then_send(wired, session, capsys, tmp_path):
    f = tmp_path / "a.txt"
    f.write_text("x")
    code, out, _ = run(capsys, "draft", "--to", "a@x.com", "-s", "Hello", "--text", "Hi\\nthere",
                       "--attach", str(f))
    assert code == 0
    res = json.loads(out)
    item = session.Application.created[-1]
    assert item.Body == "Hi\nthere" and item.Attachments.Count == 1 and not item.sent_called
    code, out, _ = run(capsys, "send", res["entry_id"])
    assert code == 0 and json.loads(out)["sent"] and item.sent_called


def test_errors_go_to_stderr(wired, capsys):
    code, out, err = run(capsys, "list", "inbox/Nope")
    assert code == 1 and out == "" and err.startswith("error: No folder 'Nope'")


def test_bad_date(wired, capsys):
    code, _, err = run(capsys, "list", "--since", "whenever")
    assert code == 1 and "Unrecognised date" in err
