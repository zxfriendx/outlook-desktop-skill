"""Connection to classic Outlook (``Outlook.Application``) plus store/folder lookup.

Unlike OneNote, Outlook's object model is a normal ``IDispatch`` automation
server, so pywin32 late binding (``win32com.client.Dispatch``) works and no
type library has to be generated. Everything here goes through a ``session``
object (``Application.Session`` == ``GetNamespace("MAPI")``), which the tests
replace with fakes.

Folder addressing
-----------------
A folder reference may be:

* a default-folder keyword: ``inbox``, ``sent``, ``drafts``, ``calendar``... (the
  default store), optionally followed by subfolders: ``inbox/Receipts/2026``;
* a store-qualified path: ``me@example.com/Inbox/Receipts`` or Outlook's own
  ``\\\\me@example.com\\Inbox\\Receipts`` (``Folder.FolderPath``);
* a folder ``EntryID`` (long hex string).

Names are matched case-insensitively. Either ``/`` or ``\\`` separates levels.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any, Iterator, List, Optional

from . import _com
from .constants import DEFAULT_FOLDERS, PROG_ID, STORE_TYPES


class OutlookError(_com.ComError):
    """Outlook could not be reached, or an Outlook call failed."""


class NotFound(OutlookError):
    """A folder, store or item reference did not resolve."""


_HEX_ID = re.compile(r"^[0-9A-Fa-f]{40,}$")


def is_entry_id(ref: str) -> bool:
    return bool(_HEX_ID.match(ref or ""))


def split_path(path: str) -> List[str]:
    """``\\\\store\\a\\b`` / ``store/a/b`` -> ``['store', 'a', 'b']``."""
    return [p for p in re.split(r"[\\/]+", path.strip()) if p]


@dataclass
class StoreInfo:
    name: str
    store_id: str
    kind: str
    file_path: Optional[str]
    is_default: bool

    def to_dict(self) -> dict:
        return self.__dict__.copy()


@dataclass
class FolderInfo:
    path: str            # "store/Inbox/Sub" (slash form, display)
    entry_id: str
    store_id: str
    name: str
    item_count: Optional[int]
    unread: Optional[int]
    default_item_type: Optional[int]
    depth: int

    def to_dict(self) -> dict:
        return self.__dict__.copy()


def folder_display_path(folder: Any) -> str:
    """Outlook ``FolderPath`` (``\\\\store\\Inbox``) -> ``store/Inbox``."""
    return "/".join(split_path(_com.get(folder, "FolderPath", "") or ""))


class OutlookClient:
    """Live connection to classic Outlook. Pass ``session`` to use a fake."""

    def __init__(self, app: Any = None, session: Any = None):
        self._app = app
        self._session = session

    # -- connection --------------------------------------------------------------

    @property
    def app(self) -> Any:
        if self._app is None:
            if self._session is not None:
                self._app = _com.get(self._session, "Application")
            else:
                self._app = _com.attach_or_launch(PROG_ID, OutlookError)
        return self._app

    @property
    def session(self) -> Any:
        if self._session is None:
            self._session = _com.call(lambda: self.app.Session, "Getting the MAPI session",
                                      cls=OutlookError)
        return self._session

    def call(self, fn, action: str):
        return _com.call(fn, action, cls=OutlookError)

    def version(self) -> Optional[str]:
        return _com.get(self.app, "Version") if self.app is not None else None

    def info(self) -> dict:
        s = self.session
        return {
            "version": self.version(),
            "profile": _com.get(s, "CurrentProfileName"),
            "user": _com.get(_com.get(s, "CurrentUser"), "Name"),
            "exchange_connection_mode": _com.get(s, "ExchangeConnectionMode"),
            "accounts": [
                {"name": _com.get(a, "DisplayName"), "smtp": _com.get(a, "SmtpAddress"),
                 "type": _com.get(a, "AccountType")}
                for a in _com.items(s.Accounts)
            ] if _com.get(s, "Accounts") is not None else [],
            "trusted": _com.get(self.app, "IsTrusted"),
        }

    # -- stores ------------------------------------------------------------------

    def default_store(self) -> Any:
        return self.call(lambda: self.session.DefaultStore, "Getting the default store")

    def iter_stores(self) -> Iterator[Any]:
        return _com.items(self.session.Stores)

    def stores(self) -> List[StoreInfo]:
        default_id = _com.get(self.default_store(), "StoreID")
        out = []
        for s in self.iter_stores():
            sid = _com.get(s, "StoreID", "")
            out.append(StoreInfo(
                name=_com.get(s, "DisplayName", ""),
                store_id=sid,
                kind=STORE_TYPES.get(_com.get(s, "ExchangeStoreType"), "unknown"),
                file_path=_com.get(s, "FilePath") or None,
                is_default=sid == default_id,
            ))
        return out

    def find_store(self, name: str) -> Optional[Any]:
        want = name.lower()
        for s in self.iter_stores():
            if (_com.get(s, "DisplayName", "") or "").lower() == want:
                return s
        return None

    # -- folders -----------------------------------------------------------------

    def default_folder(self, keyword: str, store: Any = None) -> Any:
        kind = DEFAULT_FOLDERS[keyword.lower()]
        if store is not None:
            return self.call(lambda: store.GetDefaultFolder(kind), f"GetDefaultFolder({keyword})")
        return self.call(lambda: self.session.GetDefaultFolder(kind), f"GetDefaultFolder({keyword})")

    def folder(self, ref: str) -> Any:
        """Resolve a folder reference (see module docstring). Raises :class:`NotFound`."""
        ref = (ref or "").strip()
        if not ref:
            raise NotFound("Empty folder reference")
        if is_entry_id(ref):
            try:
                return self.session.GetFolderFromID(ref)
            except Exception as exc:
                raise NotFound(f"No folder with EntryID {ref[:16]}...") from exc
        parts = split_path(ref)
        head, rest = parts[0], parts[1:]
        if head.lower() in DEFAULT_FOLDERS:
            current = self.default_folder(head)
        else:
            store = self.find_store(head)
            if store is None:
                raise NotFound(f"No store or default folder named {head!r}. "
                               "Run 'outlook-desktop folders' to list them.")
            current = self.call(store.GetRootFolder, f"GetRootFolder({head})")
            # "store/inbox" also accepts default-folder keywords at the first level.
            if rest and rest[0].lower() in DEFAULT_FOLDERS and not _child(current, rest[0]):
                current = self.default_folder(rest[0], store)
                rest = rest[1:]
        for name in rest:
            child = _child(current, name)
            if child is None:
                have = ", ".join(_com.get(f, "Name", "?") for f in _com.items(current.Folders))
                raise NotFound(f"No folder {name!r} under {folder_display_path(current)!r}"
                               + (f" (subfolders: {have})" if have else ""))
            current = child
        return current

    def walk(self, root: Any = None, max_depth: int = 99, counts: bool = True) -> Iterator[FolderInfo]:
        """Depth-first folder listing, from ``root`` or from every store."""
        # Note: never use callable() to test COM objects - pywin32 dispatch
        # objects define __call__ (the default member), so they are all "callable".
        if root is not None:
            roots = [root]
        else:
            roots = []
            for s in self.iter_stores():
                try:
                    roots.append(s.GetRootFolder())
                except Exception:
                    continue  # e.g. a disconnected or password-protected store
        for r in roots:
            yield from self._walk(r, 0, max_depth, counts)

    def _walk(self, folder: Any, depth: int, max_depth: int, counts: bool) -> Iterator[FolderInfo]:
        items = _com.get(folder, "Items") if counts else None
        yield FolderInfo(
            path=folder_display_path(folder),
            entry_id=_com.get(folder, "EntryID", ""),
            store_id=_com.get(folder, "StoreID", ""),
            name=_com.get(folder, "Name", ""),
            item_count=_com.get(items, "Count") if items is not None else None,
            unread=_com.get(folder, "UnReadItemCount") if counts else None,
            default_item_type=_com.get(folder, "DefaultItemType"),
            depth=depth,
        )
        if depth >= max_depth:
            return
        subs = _com.get(folder, "Folders")
        if subs is None:
            return
        for child in _com.items(subs):
            yield from self._walk(child, depth + 1, max_depth, counts)

    # -- items -------------------------------------------------------------------

    def item(self, entry_id: str, store_id: Optional[str] = None) -> Any:
        try:
            if store_id:
                return self.session.GetItemFromID(entry_id, store_id)
            return self.session.GetItemFromID(entry_id)
        except Exception as exc:
            raise NotFound(f"No item with EntryID {entry_id[:16]}... "
                           "(it may have been moved: EntryIDs can change on move "
                           "for some store types)") from exc


def _child(folder: Any, name: str) -> Optional[Any]:
    want = name.lower()
    subs = _com.get(folder, "Folders")
    if subs is None:
        return None
    for f in _com.items(subs):
        if (_com.get(f, "Name", "") or "").lower() == want:
            return f
    return None


def connect() -> OutlookClient:
    """Create a client and connect immediately (raises :class:`OutlookError`)."""
    c = OutlookClient()
    _ = c.session
    return c
