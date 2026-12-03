import datetime as dt

import pytest

from fake_outlook import FakeMail, FakeSession


@pytest.fixture
def session():
    s = FakeSession()
    s.inbox.Items.append(FakeMail("Invoice 42", "Please pay", sender="Billing",
                                  sender_addr="billing@shop.com",
                                  received=dt.datetime(2026, 11, 20, 8, 0), unread=True,
                                  folder=s.inbox))
    s.inbox.Items.append(FakeMail("Lunch?", "Tacos", received=dt.datetime(2026, 11, 25, 12, 0),
                                  folder=s.inbox))
    s.inbox.Items.append(FakeMail("Old news", "...", received=dt.datetime(2025, 1, 1, 9, 0),
                                  folder=s.inbox))
    s.sent.Items.append(FakeMail("Re: Invoice 42", "Paid", sender="Me", sender_addr="me@example.com",
                                 received=dt.datetime(2026, 11, 21, 9, 0), folder=s.sent))
    return s


@pytest.fixture
def client(session):
    from outlook_desktop import OutlookClient
    return OutlookClient(session=session)


@pytest.fixture
def mailbox(client):
    from outlook_desktop import Mailbox
    return Mailbox(client)
