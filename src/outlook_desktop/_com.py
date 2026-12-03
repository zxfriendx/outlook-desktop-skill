"""App-agnostic helpers for driving an Office COM server from Python.

This is the reusable layer of the "desktop COM skill" pattern (see
``docs/framework.md``). Nothing here knows about Outlook: the same helpers apply
to OneNote, Word, Excel, etc. Keep it that way.

What it handles:

* apartment initialisation (``CoInitialize``) per thread;
* attaching to a running server before launching a new one;
* turning ``pywintypes.com_error`` into a readable error with the HRESULT;
* retrying calls the server rejects because it's busy (a modal dialog is open,
  or it's still starting up);
* 1-based COM collections;
* COM dates, which pywin32 returns with a misleading UTC ``tzinfo``.
"""

from __future__ import annotations

import datetime as _dt
import time
from typing import Any, Callable, Iterator, Optional, TypeVar

T = TypeVar("T")

# HRESULTs worth knowing about.
RPC_E_CALL_REJECTED = 0x80010001       # server busy (modal dialog, startup)
RPC_E_SERVERCALL_RETRYLATER = 0x8001010A
RPC_E_DISCONNECTED = 0x80010108        # server process went away
CO_E_SERVER_EXEC_FAILURE = 0x80080005  # server failed to start (often elevation mismatch)
MK_E_UNAVAILABLE = 0x800401E3          # GetActiveObject: not running
E_ABORT = 0x80004004                   # user clicked "Deny" on a security prompt
BUSY = {RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER}

# A COM DATE of 1/1/4501 means "none" in Outlook (e.g. no due date).
_NONE_DATE_YEAR = 4501


class ComError(RuntimeError):
    """A COM call failed. ``hresult`` is the unsigned HRESULT, when known."""

    def __init__(self, message: str, hresult: Optional[int] = None):
        super().__init__(message)
        self.hresult = hresult


def hresult_of(exc: BaseException) -> Optional[int]:
    """Best-effort extraction of the (most specific) HRESULT from a COM error.

    ``pywintypes.com_error.args`` is ``(hresult, text, excepinfo, argerr)``;
    for DISP_E_EXCEPTION the real code is ``excepinfo[5]`` (scode)."""
    args = getattr(exc, "args", ())
    code = getattr(exc, "hresult", None)
    if code is None and args and isinstance(args[0], int):
        code = args[0]
    if len(args) > 2 and isinstance(args[2], tuple) and len(args[2]) > 5:
        scode = args[2][5]
        if isinstance(scode, int) and scode:
            code = scode
    return code & 0xFFFFFFFF if isinstance(code, int) else None


def describe(exc: BaseException) -> str:
    """Human-readable message from a COM error (prefers the server's own text)."""
    args = getattr(exc, "args", ())
    if len(args) > 2 and isinstance(args[2], tuple) and len(args[2]) > 2 and args[2][2]:
        return str(args[2][2]).strip()
    if len(args) > 1 and isinstance(args[1], str):
        return args[1]
    return str(exc)


def wrap(action: str, exc: BaseException, cls: type = ComError) -> ComError:
    code = hresult_of(exc)
    suffix = f" (HRESULT 0x{code:08X})" if code is not None else ""
    return cls(f"{action} failed{suffix}: {describe(exc)}", code)


def call(fn: Callable[[], T], action: str, *, retries: int = 5, delay: float = 0.5,
         cls: type = ComError) -> T:
    """Run ``fn`` and retry while the server reports it is busy.

    Any other failure is re-raised as ``cls`` (a :class:`ComError` subclass)."""
    for attempt in range(retries + 1):
        try:
            return fn()
        except ComError:
            raise
        except Exception as exc:  # pywintypes.com_error, AttributeError from late binding...
            if hresult_of(exc) in BUSY and attempt < retries:
                time.sleep(delay * (attempt + 1))
                continue
            raise wrap(action, exc, cls) from exc
    raise AssertionError("unreachable")  # pragma: no cover


def co_initialize() -> None:
    """Initialise COM for the current thread (safe to call repeatedly)."""
    try:
        import pythoncom  # noqa: WPS433 (Windows-only)
    except ImportError:  # pragma: no cover - platform specific
        return
    pythoncom.CoInitialize()


def attach_or_launch(prog_id: str, cls: type = ComError) -> Any:
    """Return the running instance of ``prog_id``, starting one if needed.

    Attaching first matters for single-instance apps such as Outlook: it avoids a
    second startup path and keeps us on the user's already-open profile."""
    try:
        import win32com.client  # noqa: WPS433 (Windows-only)
    except ImportError as exc:  # pragma: no cover - platform specific
        raise cls("pywin32 is not installed or this is not Windows; "
                  f"{prog_id} is only available on Windows.") from exc
    co_initialize()
    try:
        return win32com.client.GetActiveObject(prog_id)
    except Exception:
        pass
    try:
        return call(lambda: win32com.client.Dispatch(prog_id), f"Starting {prog_id}", cls=cls)
    except ComError as err:
        if err.hresult == CO_E_SERVER_EXEC_FAILURE:
            raise cls(
                f"{prog_id} could not be started (CO_E_SERVER_EXEC_FAILURE). This usually "
                "means it is already running at a different privilege level: run this "
                "tool from a non-elevated shell, or close the app and retry.",
                err.hresult,
            ) from err
        raise


def items(collection: Any) -> Iterator[Any]:
    """Iterate a 1-based COM collection by index (``Count`` / ``Item(i)``).

    Indexing is used rather than ``for x in coll`` because it works uniformly for
    every Office collection and for the fakes in the tests."""
    count = collection.Count
    for i in range(1, count + 1):
        yield collection.Item(i)


def get(obj: Any, attr: str, default: Any = None) -> Any:
    """``getattr`` that also swallows COM errors (property not supported on this
    item type, blocked by the security guard, not downloaded yet...)."""
    try:
        value = getattr(obj, attr)
    except Exception:
        return default
    return default if value is None else value


def to_datetime(value: Any) -> Optional[_dt.datetime]:
    """Normalise a COM DATE to a naive *local* ``datetime`` (or ``None``).

    Office object models return local wall-clock times. pywin32 (>= 300) hands
    them back as ``pywintypes.datetime`` with ``tzinfo=UTC``, which is wrong: the
    value is local time mislabelled as UTC. We drop the tzinfo. Outlook's
    "no date" sentinel (1/1/4501) becomes ``None``."""
    if value is None or not isinstance(value, _dt.datetime):
        return None
    if value.year >= _NONE_DATE_YEAR:
        return None
    return _dt.datetime(value.year, value.month, value.day,
                        value.hour, value.minute, value.second)


def iso(value: Any) -> Optional[str]:
    d = to_datetime(value)
    return d.isoformat(timespec="seconds") if d else None
