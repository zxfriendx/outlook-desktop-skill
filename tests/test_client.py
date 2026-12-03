import pytest

from outlook_desktop import NotFound
from outlook_desktop.client import folder_display_path, is_entry_id, split_path


def test_split_path_accepts_both_separators():
    assert split_path(r"\\me@example.com\Inbox\Receipts") == ["me@example.com", "Inbox", "Receipts"]
    assert split_path("me@example.com/Inbox/Receipts/") == ["me@example.com", "Inbox", "Receipts"]


def test_is_entry_id():
    assert is_entry_id("00" * 30)
    assert not is_entry_id("inbox")


@pytest.mark.parametrize("ref", ["inbox/receipts", "INBOX\\Receipts", "me@example.com/Inbox/Receipts",
                                 r"\\me@example.com\Inbox\Receipts"])
def test_folder_resolution(client, session, ref):
    assert client.folder(ref) is session.receipts


def test_default_keyword_in_other_store(client, session):
    assert client.folder("Archive/inbox") is session.archive_inbox


def test_store_root(client, session):
    assert client.folder("Archive") is session.Stores.Item(2).root


def test_missing_folder_lists_siblings(client):
    with pytest.raises(NotFound) as e:
        client.folder("inbox/Nope")
    assert "Receipts" in str(e.value)


def test_missing_store(client):
    with pytest.raises(NotFound):
        client.folder("nobody@example.com/Inbox")


def test_walk_all_stores(client):
    paths = [f.path for f in client.walk(max_depth=1)]
    assert "me@example.com/Inbox" in paths and "Archive/Inbox" in paths
    assert "me@example.com/Inbox/Receipts" not in paths


def test_walk_from_root(client, session):
    rows = list(client.walk(session.inbox))
    assert [r.depth for r in rows] == [0, 1]
    assert rows[0].item_count == 3


def test_stores(client):
    s = client.stores()
    assert [x.name for x in s] == ["me@example.com", "Archive"]
    assert s[0].is_default and not s[1].is_default
    assert s[1].file_path == r"C:\mail\archive.pst"


def test_display_path(session):
    assert folder_display_path(session.receipts) == "me@example.com/Inbox/Receipts"
