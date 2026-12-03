import datetime as dt

import pytest

from outlook_desktop import _com


class FakeComError(Exception):
    pass


def com_error(hr, text="boom", scode=None, desc=None):
    excep = (0, "Outlook", desc, None, 0, scode) if (scode or desc) else None
    return FakeComError(hr, text, excep, None)


def test_hresult_prefers_scode_from_excepinfo():
    e = com_error(-2147352567, scode=-2147467260)  # DISP_E_EXCEPTION wrapping E_ABORT
    assert _com.hresult_of(e) == 0x80004004


def test_hresult_plain():
    assert _com.hresult_of(com_error(-2147418111)) == _com.RPC_E_CALL_REJECTED


def test_wrap_uses_server_description():
    err = _com.wrap("Send", com_error(-2147352567, scode=-2147467260, desc="Denied by user"))
    assert str(err) == "Send failed (HRESULT 0x80004004): Denied by user"
    assert err.hresult == _com.E_ABORT


def test_call_retries_when_busy(monkeypatch):
    monkeypatch.setattr(_com.time, "sleep", lambda s: None)
    calls = []

    def fn():
        calls.append(1)
        if len(calls) < 3:
            raise com_error(-2147418111)
        return "ok"

    assert _com.call(fn, "x") == "ok"
    assert len(calls) == 3


def test_call_does_not_retry_other_errors():
    calls = []

    def fn():
        calls.append(1)
        raise com_error(-2147467259)

    with pytest.raises(_com.ComError):
        _com.call(fn, "x")
    assert len(calls) == 1


def test_to_datetime_drops_bogus_utc_label():
    v = dt.datetime(2024, 9, 21, 18, 22, 46, tzinfo=dt.timezone.utc)  # pywin32 style
    assert _com.to_datetime(v) == dt.datetime(2024, 9, 21, 18, 22, 46)


def test_to_datetime_none_sentinel():
    assert _com.to_datetime(dt.datetime(4501, 1, 1)) is None
    assert _com.to_datetime("not a date") is None


def test_get_swallows_errors():
    class Boom:
        @property
        def X(self):
            raise RuntimeError("guard")

    assert _com.get(Boom(), "X", "d") == "d"
