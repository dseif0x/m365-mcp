"""Watcher behaviour against a fake Graph: baseline poll emits nothing, later
polls emit, and a failed emit keeps the cursor for a resend."""
from m365_mcp.config import Config
from m365_mcp.plugin import CalendarWatcher, MailWatcher, TeamsChatWatcher


class FakeGraph:
    def __init__(self):
        self.delta_queue = []    # list of (items, new_link)
        self.getall_queue = []   # list of list-of-items

    def delta(self, path, params=None, max_items=500):
        return self.delta_queue.pop(0)

    def get_all(self, path, params=None, max_items=1000):
        return self.getall_queue.pop(0)


def collector(ok=True):
    got = []

    def emit(events):
        got.append(events)
        return ok
    return emit, got


CFG = Config(plugin_mail_folders=("Inbox",))


def _msg(mid, internet):
    return {"id": mid, "internetMessageId": internet, "subject": "s",
            "from": {"emailAddress": {"address": "a@b.com"}}, "toRecipients": [],
            "ccRecipients": [], "receivedDateTime": "2026-12-11T08:00:00Z",
            "body": {"contentType": "text", "content": "hi"}}


def test_mail_watcher_baseline_then_new():
    g = FakeGraph()
    emit, got = collector()
    w = MailWatcher(CFG, g, emit, me_id="")
    # baseline: one existing message, nothing emitted
    g.delta_queue.append(([_msg("1", "<a@x>")], "link1"))
    w.poll()
    assert got == [] and w._delta["Inbox"] == "link1"
    # next poll: one new message is emitted, cursor advances
    g.delta_queue.append(([_msg("2", "<b@x>")], "link2"))
    w.poll()
    assert len(got) == 1 and got[0][0]["dedupe_key"] == "mail:<b@x>"
    assert w._delta["Inbox"] == "link2"


def test_mail_watcher_keeps_cursor_when_emit_fails():
    g = FakeGraph()
    emit, got = collector(ok=False)
    w = MailWatcher(CFG, g, emit, me_id="")
    g.delta_queue.append(([], "link1"))
    w.poll()  # baseline
    g.delta_queue.append(([_msg("2", "<b@x>")], "link2"))
    w.poll()
    assert len(got) == 1               # tried to emit
    assert w._delta["Inbox"] == "link1"  # but kept the old link for a resend


def test_mail_watcher_skips_drafts_and_removed():
    g = FakeGraph()
    emit, got = collector()
    w = MailWatcher(CFG, g, emit, me_id="")
    g.delta_queue.append(([], "l0"))
    w.poll()
    draft = {**_msg("3", "<c@x>"), "isDraft": True}
    removed = {"id": "4", "@removed": {"reason": "deleted"}}
    g.delta_queue.append(([draft, removed], "l1"))
    w.poll()
    assert got == []


def _ev(eid, ck, removed=False):
    e = {"id": eid, "subject": "E", "changeKey": ck,
         "start": {"dateTime": "2026-12-14T09:00:00Z"}, "end": {"dateTime": "2026-12-14T09:15:00Z"}}
    if removed:
        e["@removed"] = {"reason": "deleted"}
    return e


def test_calendar_watcher_created_updated_deleted():
    g = FakeGraph()
    emit, got = collector()
    w = CalendarWatcher(CFG, g, emit, me_id="")
    g.delta_queue.append(([_ev("E1", "k1")], "d1"))
    w.poll()  # baseline: E1 known, nothing emitted
    assert got == [] and "E1" in w._seen
    # E1 edited (update), E2 added (created), then E1 removed (delete)
    g.delta_queue.append(([_ev("E1", "k2"), _ev("E2", "k1")], "d2"))
    w.poll()
    kinds = {e["type"] for e in got[0]}
    assert kinds == {"calendar.event.updated", "calendar.event.created"}
    g.delta_queue.append(([_ev("E2", "k1", removed=True)], "d3"))
    w.poll()
    assert got[1][0]["type"] == "calendar.event.deleted"
    assert "E2" not in w._seen


def _chat(cid, mid, text, uid="other"):
    return {"id": cid, "topic": "T", "chatType": "group",
            "lastMessagePreview": {"id": mid, "createdDateTime": "2026-12-11T08:00:00Z",
                                   "from": {"user": {"id": uid, "displayName": "Alex"}},
                                   "body": {"contentType": "text", "content": text}}}


def test_teams_chat_watcher_baseline_new_and_filters():
    g = FakeGraph()
    emit, got = collector()
    w = TeamsChatWatcher(CFG, g, emit, me_id="me")
    g.getall_queue.append([_chat("c1", "m1", "hello")])
    w.poll()  # baseline
    assert got == []
    # a new message in c1, a self-message in c2 (skipped), a system msg c3 (skipped)
    g.getall_queue.append([
        _chat("c1", "m2", "new one"),
        _chat("c2", "m3", "mine", uid="me"),
        _chat("c3", "m4", "   "),
    ])
    w.poll()
    assert len(got) == 1 and len(got[0]) == 1
    assert got[0][0]["data"]["chat_id"] == "c1"
