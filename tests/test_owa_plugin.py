"""OWA plugin watchers (mail/calendar) and the event builders: baseline-then-emit,
created/updated/deleted detection, and the Graph-identical event shape. No
network — fake clients feed the watchers."""
from __future__ import annotations

import threading

from m365_mcp.config import Config
from m365_mcp.owa_calendar import event_change
from m365_mcp.owa_mail import mail_event
from m365_mcp.owa_plugin import CalendarWatcher, MailWatcher


# --- event builders: same shape as the Graph ones ------------------------

def test_mail_event_shape_matches_graph():
    s = {"id": "M1", "message_id": "<abc@x>", "subject": "Hi", "from": "Bob <b@x.com>",
         "to": ["me@x.com"], "cc": [], "received": "2026-12-11T09:00:00Z",
         "has_attachments": False, "preview": "hello there", "web_link": None}
    ev = mail_event(s, "Inbox")
    assert ev["type"] == "mail.received"
    assert ev["dedupe_key"] == "mail:<abc@x>"
    assert ev["subject"] == "Hi"
    assert "From: Bob <b@x.com>" in ev["text"] and "hello there" in ev["text"]
    assert ev["data"]["folder"] == "Inbox" and ev["data"]["id"] == "M1"
    assert ev["occurred_at"] == "2026-12-11T09:00:00Z"
    # full body (from GetItem) overrides the preview when supplied
    assert "full body" in mail_event(s, "Inbox", "full body text")["text"]


def test_calendar_event_change_shape():
    s = {"id": "E1", "change_key": "CK2", "subject": "Standup",
         "start": "2026-12-14T09:00:00Z", "end": "2026-12-14T09:15:00Z",
         "location": "Room 1", "organizer": "Ann", "attendees": []}
    ev = event_change(s, "updated")
    assert ev["type"] == "calendar.event.updated"
    assert ev["dedupe_key"] == "cal:E1:updated:CK2"
    assert ev["data"]["change"] == "updated" and ev["data"]["start"] == "2026-12-14T09:00:00Z"
    # a deletion keys on the id only (no change key)
    assert event_change(s, "deleted")["dedupe_key"] == "cal:E1:deleted:"


# --- fakes ----------------------------------------------------------------

class FakeMail:
    def __init__(self, rows):
        self.rows = rows  # list used for each search() call
    def search(self, folder="Inbox", limit=20, **kw):
        return list(self.rows)
    def get(self, mid, mark_read=False):
        return {"id": mid, "body": f"body of {mid}"}


class FakeCal:
    def __init__(self, rows):
        self.rows = rows
    def list_events(self, start, end, limit=50):
        return list(self.rows)


class Sink:
    def __init__(self, ok=True):
        self.ok = ok
        self.batches = []
    def __call__(self, events):
        self.batches.append(events)
        return self.ok


def _cfg():
    return Config(backend="owa", plugin_mail_folders=("Inbox",),
                  plugin_calendar_past_days=1, plugin_calendar_future_days=30)


# --- mail watcher ---------------------------------------------------------

def test_mail_watcher_baselines_then_emits_new():
    mail = FakeMail([{"id": "M1", "subject": "old", "from": "a@x", "received": "t1", "preview": "p"}])
    sink = Sink()
    w = MailWatcher(_cfg(), mail, None, sink, threading.Event())
    w.poll()                      # baseline: emits nothing
    assert sink.batches == []
    # a newer message appears at the top
    mail.rows.insert(0, {"id": "M2", "subject": "new", "from": "b@x",
                         "received": "t2", "preview": "p2"})
    w.poll()
    assert len(sink.batches) == 1
    evs = sink.batches[0]
    assert [e["data"]["id"] for e in evs] == ["M2"]
    assert evs[0]["type"] == "mail.received"
    assert "body of M2" in evs[0]["text"]   # enriched via get()


def test_mail_watcher_holds_cursor_when_emit_fails():
    mail = FakeMail([{"id": "M1", "subject": "x", "from": "a", "received": "t", "preview": "p"}])
    sink = Sink(ok=False)
    w = MailWatcher(_cfg(), mail, None, sink, threading.Event())
    w.poll()  # baseline
    mail.rows.insert(0, {"id": "M2", "subject": "y", "from": "a", "received": "t", "preview": "p"})
    w.poll()  # emit fails
    w.poll()  # must re-emit M2, not drop it
    assert all(b[0]["data"]["id"] == "M2" for b in sink.batches)
    assert len(sink.batches) == 2


# --- calendar watcher -----------------------------------------------------

def test_calendar_watcher_created_updated_deleted():
    e1 = {"id": "E1", "change_key": "K1", "subject": "A", "start": "s", "end": "e"}
    e2 = {"id": "E2", "change_key": "K1", "subject": "B", "start": "s", "end": "e"}
    cal = FakeCal([e1, e2])
    sink = Sink()
    w = CalendarWatcher(_cfg(), None, cal, sink, threading.Event())
    w.poll()  # baseline E1,E2
    assert sink.batches == []
    # E1 edited (new change key), E2 deleted, E3 created
    cal.rows = [{"id": "E1", "change_key": "K2", "subject": "A", "start": "s", "end": "e"},
                {"id": "E3", "change_key": "K1", "subject": "C", "start": "s", "end": "e"}]
    w.poll()
    kinds = {e["data"]["id"]: e["type"] for e in sink.batches[0]}
    assert kinds == {"E1": "calendar.event.updated", "E3": "calendar.event.created",
                     "E2": "calendar.event.deleted"}
