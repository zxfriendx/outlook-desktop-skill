import datetime as dt

import pytest

from outlook_desktop.query import (
    MailQuery, calendar_filter, like, parse_future, parse_when, phrase, quote, to_utc,
)

EST = dt.timezone(dt.timedelta(hours=-5))
NOW = dt.datetime(2026, 12, 3, 15, 30)


def test_quote_doubles_apostrophes():
    assert quote("O'Brien") == "'O''Brien'"


def test_like_strips_user_wildcards():
    assert like("p", "50%_off") == "\"p\" LIKE '%50 off%'"


def test_phrase():
    assert phrase("p", "it's") == "\"p\" ci_phrasematch 'it''s'"


def test_to_utc_converts_aware_local_time():
    assert to_utc(dt.datetime(2026, 12, 3, 9, 0, tzinfo=EST)) == dt.datetime(2026, 12, 3, 14, 0)


def test_to_utc_naive_is_treated_as_machine_local():
    naive = dt.datetime(2026, 6, 1, 12, 0)
    expected = naive.astimezone().astimezone(dt.timezone.utc).replace(tzinfo=None)
    assert to_utc(naive) == expected


@pytest.mark.parametrize("value,expected", [
    ("7d", NOW - dt.timedelta(days=7)),
    ("12h", NOW - dt.timedelta(hours=12)),
    ("2w", NOW - dt.timedelta(weeks=2)),
    ("today", dt.datetime(2026, 12, 3)),
    ("yesterday", dt.datetime(2026, 12, 2)),
    ("2026-11-01", dt.datetime(2026, 11, 1)),
    ("2026-11-01T08:15", dt.datetime(2026, 11, 1, 8, 15)),
])
def test_parse_when(value, expected):
    assert parse_when(value, NOW) == expected


def test_parse_future_offsets_go_forward():
    assert parse_future("7d", NOW) == NOW + dt.timedelta(days=7)
    assert parse_future("2026-12-25", NOW) == dt.datetime(2026, 12, 25)


def test_parse_when_rejects_garbage():
    with pytest.raises(ValueError):
        parse_when("next tuesday-ish", NOW)


def test_empty_query_has_no_filter():
    assert MailQuery().to_filter() is None


def test_query_combines_with_and_and_uses_utc_dates():
    q = MailQuery(text="invoice", sender="bob", since=dt.datetime(2026, 11, 1, 0, 0, tzinfo=EST),
                  unread=True, has_attachments=True, indexed=False)
    f = q.to_filter()
    assert f.startswith("@SQL=")
    assert "\"urn:schemas:httpmail:subject\" LIKE '%invoice%'" in f
    assert "\"urn:schemas:httpmail:textdescription\" LIKE '%invoice%'" in f
    assert "\"urn:schemas:httpmail:datereceived\" >= '2026-11-01 05:00'" in f
    assert "\"urn:schemas:httpmail:read\" = 0" in f
    assert "\"urn:schemas:httpmail:hasattachment\" = 1" in f
    assert f.count(" AND ") == 4


def test_text_matching_follows_folder_index_when_unset():
    q = MailQuery(subject="budget")
    assert "ci_phrasematch" in q.to_filter(indexed=True)
    assert "LIKE" in q.to_filter(indexed=False)
    # sender matching always uses LIKE (addresses aren't usefully word-indexed)
    assert "LIKE" in MailQuery(sender="x").to_filter(indexed=True)


def test_explicit_substring_overrides_index():
    assert "LIKE" in MailQuery(subject="bud", indexed=False).to_filter(indexed=True)


def test_calendar_filter_is_overlap():
    f = calendar_filter(dt.datetime(2026, 12, 1, tzinfo=EST), dt.datetime(2026, 12, 8, tzinfo=EST))
    assert f == ("@SQL=\"urn:schemas:calendar:dtstart\" < '2026-12-08 05:00' "
                 "AND \"urn:schemas:calendar:dtend\" > '2026-12-01 05:00'")
