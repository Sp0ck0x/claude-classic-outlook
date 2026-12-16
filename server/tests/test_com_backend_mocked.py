"""Exercise com_backend's logic against mock COM objects (real COM needs Windows + Outlook)."""

from datetime import datetime
from types import SimpleNamespace as NS

import pytest

from outlook_mcp import com_backend as cb
from outlook_mcp.config import Settings


class ComError(Exception):
    pass


class Row:
    def __init__(self, values):
        self.values = values

    def GetValues(self):
        return self.values


class Table:
    def __init__(self, items, reject_filter=False):
        self.items, self.reject = items, reject_filter
        self.cols, self.pos, self.filter = [], 0, ""
        self.Columns = NS(RemoveAll=self.cols.clear, Add=self._add)

    def _add(self, c):
        if c == "CC":
            raise ComError("unsupported column")  # simulate a store that lacks a property
        self.cols.append(c)

    def Sort(self, prop, desc):
        self.items.sort(key=lambda i: i["ReceivedTime"], reverse=desc)

    @property
    def EndOfTable(self):
        return self.pos >= len(self.items)

    def GetNextRow(self):
        item = self.items[self.pos]
        self.pos += 1
        return Row([item.get(c) for c in self.cols])


class Coll(list):
    @property
    def Count(self):
        return len(self)


class Folder:
    def __init__(self, name, path, items=(), subs=(), item_type=0, reject_filter=False):
        self.Name, self.FolderPath, self.EntryID, self.StoreID = name, path, "E-" + name, "S1"
        self.Folders, self.DefaultItemType = Coll(subs), item_type
        self._items, self.Items, self.reject = list(items), Coll(items), reject_filter
        self.filters = []

    def GetTable(self, flt=""):
        self.filters.append(flt)
        if flt and self.reject:
            raise ComError("filter not supported")
        return Table([dict(i) for i in self._items])


def mail(subject, received, sender="a@x.com", cls="IPM.Note", key=None):
    return {"EntryID": "ID-" + subject, "Subject": subject, "ReceivedTime": received, "SentOn": received,
            "SenderName": "A", cb.PR_SENDER_SMTP: sender, "SenderEmailAddress": sender, "To": "me",
            "MessageClass": cls, cb.PR_HASATTACH: False, cb.PR_INTERNET_MESSAGE_ID: key or f"<{subject}@x>"}


@pytest.fixture
def backend(monkeypatch):
    monkeypatch.setattr(cb, "pywintypes", NS(com_error=ComError))
    monkeypatch.setattr(cb, "win32com", NS())
    inbox = Folder("Inbox", r"\\me\Inbox", [
        mail("Order 1", datetime(2026, 11, 3)),
        mail("Lunch", datetime(2026, 11, 4)),
        mail("Order 0", datetime(2026, 1, 1)),
        mail("Accepted: Order call", datetime(2026, 11, 5), cls="IPM.Schedule.Meeting.Resp.Pos"),
        mail("Order mine", datetime(2026, 11, 6), sender="ME@corp.com"),
        mail("Order none-date", datetime(4501, 1, 1)),
    ], reject_filter=True)
    sent = Folder("Sent Items", r"\\me\Sent Items", [mail("PO to supplier", datetime(2026, 11, 7), sender="me@corp.com")])
    deleted = Folder("Deleted Items", r"\\me\Deleted Items", [mail("Order old", datetime(2026, 11, 1))])
    calendar = Folder("Calendar", r"\\me\Calendar", item_type=1)
    sync = Folder("Sync Issues (This computer only)", r"\\me\Sync Issues (This computer only)",
                  subs=[Folder("Local Failures (This computer only)", r"\\me\Sync Issues\Local Failures")])
    root = Folder("root", r"\\me", subs=[inbox, sent, deleted, calendar, sync])
    defaults = {cb.OL_FOLDER_SENT: sent, cb.OL_FOLDER_DELETED: deleted}

    def get_default(kind):
        if kind not in defaults:
            raise ComError("no such folder")
        return defaults[kind]

    store = NS(DisplayName="me@corp.com", GetRootFolder=lambda: root, GetDefaultFolder=get_default)
    ns = NS(Stores=[store], Accounts=[NS(SmtpAddress="me@corp.com")], CurrentUser=None)
    b = cb.ComBackend(Settings())
    b._ns = ns
    return b, inbox


def test_folder_walk(backend):
    b, _ = backend
    fs = {f.name: f for f in b.list_folders()}
    assert set(fs) == {"Inbox", "Sent Items", "Deleted Items", "Sync Issues (This computer only)",
                       "Local Failures (This computer only)"}  # calendar skipped
    assert fs["Sync Issues (This computer only)"].excluded and fs["Local Failures (This computer only)"].excluded
    assert fs["Sent Items"].is_sent and fs["Deleted Items"].excluded and not fs["Inbox"].excluded


def test_iter_messages_filters_and_direction(backend):
    b, inbox = backend
    fs = {f.name: f for f in b.list_folders()}
    got = list(b.iter_messages(fs["Inbox"], datetime(2026, 2, 1), None, ["order"], True))
    # store rejected the body filter -> fell back to subject matching in Python; stops at `since`
    assert [m.subject for m in got] == ["Order none-date", "Order mine", "Order 1"]
    assert got[0].date is None  # Outlook's 4501-01-01 "no date" becomes None
    got = got[1:]
    assert inbox.filters[0].startswith("@SQL=") and "textdescription" in inbox.filters[0]
    assert got[0].direction == "outgoing" and got[1].direction == "incoming"
    assert got[1].cc == "" and got[1].message_key == "<Order 1@x>"
    sent = list(b.iter_messages(fs["Sent Items"], None, None, [], True))
    assert sent[0].direction == "outgoing"
