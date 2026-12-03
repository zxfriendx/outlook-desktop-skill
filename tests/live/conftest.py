"""Fixtures for live tests against the real classic Outlook desktop app.

Opt-in: set OUTLOOK_LIVE=1 (Windows with classic Outlook only).

Isolation: each session attaches a throwaway Unicode PST from a temp folder to the
profile (``AddStoreEx``). Test mail is created in that store, and anything that
has to be created in the default store (new drafts) is moved into it before
assertions finish. At the end the store is removed from the profile and the file
deleted, so your real folders are left as they were.

Sending real mail is a separate opt-in: OUTLOOK_LIVE_SEND_TO=<address you own>.
"""

import os
import shutil
import sys
import tempfile
import time
import uuid

import pytest

LIVE = os.environ.get("OUTLOOK_LIVE") == "1" and sys.platform == "win32"
OL_STORE_UNICODE = 3


def pytest_collection_modifyitems(config, items):
    if LIVE:
        return
    skip = pytest.mark.skip(reason="live Outlook tests: set OUTLOOK_LIVE=1 on Windows")
    for item in items:
        if "tests" + os.sep + "live" in str(item.fspath):
            item.add_marker(skip)


@pytest.fixture(scope="session")
def client():
    from outlook_desktop import OutlookClient

    return OutlookClient()


@pytest.fixture(scope="session")
def mailbox(client):
    from outlook_desktop import Mailbox

    return Mailbox(client)


@pytest.fixture(scope="session")
def scratch_store(client):
    """(store, root_folder, store_name) of a throwaway PST attached to the profile."""
    folder = tempfile.mkdtemp(prefix="outlook-live-")
    name = "odt-live-" + uuid.uuid4().hex[:8]
    path = os.path.join(folder, name + ".pst")
    ns = client.session
    ns.AddStoreEx(path, OL_STORE_UNICODE)
    store = next(s for s in client.iter_stores()
                 if (s.FilePath or "").lower() == path.lower())
    root = store.GetRootFolder()
    root.Name = name  # display name of the store == root folder name
    yield store, root, name
    try:
        ns.RemoveStore(root)
    finally:
        time.sleep(1)  # let Outlook release the PST file handle
        shutil.rmtree(folder, ignore_errors=True)


@pytest.fixture
def scratch_folder(scratch_store):
    """A fresh empty mail folder in the throwaway store: (folder, path)."""
    _, root, name = scratch_store
    sub = "t-" + uuid.uuid4().hex[:6]
    f = root.Folders.Add(sub)
    return f, f"{name}/{sub}"
