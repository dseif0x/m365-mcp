from m365_mcp.calendar import event_change, summary as cal_summary
from m365_mcp.mail import event_from_message, summary as mail_summary
from m365_mcp.teams import chat_message_event, channel_message_event, chat_name
from m365_mcp.util import body_text, dedupe_key, html_to_text, rfc3339, trim


def test_html_to_text():
    assert html_to_text("<p>Hello</p><p>World</p>") == "Hello\n\nWorld"
    assert "ignore" not in html_to_text("<style>x{}</style><script>ignore()</script><p>ok</p>")


def test_body_text_picks_contenttype():
    assert body_text({"contentType": "html", "content": "<b>Hi</b>"}) == "Hi"
    assert body_text({"contentType": "text", "content": "  plain  "}) == "plain"
    assert body_text(None) == ""


def test_dedupe_key_hashes_long_values():
    short = dedupe_key("mail:", "abc")
    assert short == "mail:abc"
    long = dedupe_key("mail:", "x" * 500)
    assert long.startswith("mail:sha256:") and len(long) <= 200


def test_rfc3339_and_trim():
    assert rfc3339("2026-12-10T09:12:00Z") == "2026-12-10T09:12:00Z"
    assert rfc3339("2026-12-10T10:12:00+01:00") == "2026-12-10T09:12:00Z"
    assert rfc3339("not-a-date") == "not-a-date"
    assert trim("abcdef", 4) == "abc…"
    assert trim("ab", 4) == "ab"


MSG = {
    "id": "AAA", "subject": "Invoice", "internetMessageId": "<m1@contoso.com>",
    "from": {"emailAddress": {"name": "Shop", "address": "shop@contoso.com"}},
    "toRecipients": [{"emailAddress": {"address": "me@contoso.com"}}],
    "ccRecipients": [], "receivedDateTime": "2026-12-10T09:12:00Z",
    "isRead": False, "hasAttachments": True,
    "body": {"contentType": "text", "content": "Your invoice is attached."},
    "bodyPreview": "Your invoice is attached.", "webLink": "https://outlook/x",
}


def test_mail_summary_and_event():
    s = mail_summary(MSG)
    assert s["from"] == "Shop <shop@contoso.com>"
    assert s["to"] == ["me@contoso.com"]
    ev = event_from_message(MSG, "Inbox")
    assert ev["type"] == "mail.received"
    assert ev["dedupe_key"] == "mail:<m1@contoso.com>"
    assert ev["subject"] == "Invoice"
    assert "From: Shop <shop@contoso.com>" in ev["text"]
    assert ev["data"]["folder"] == "Inbox"
    assert ev["occurred_at"] == "2026-12-10T09:12:00Z"


def test_mail_event_falls_back_to_message_id_when_no_internet_id():
    m = dict(MSG)
    m.pop("internetMessageId")
    ev = event_from_message(m, "Inbox")
    assert ev["dedupe_key"] == "mail:AAA"


EVENT = {
    "id": "EV1", "subject": "Standup", "changeKey": "ck1",
    "start": {"dateTime": "2026-12-14T09:00:00.0000000", "timeZone": "UTC"},
    "end": {"dateTime": "2026-12-14T09:15:00.0000000", "timeZone": "UTC"},
    "location": {"displayName": "Room 1"},
    "organizer": {"emailAddress": {"name": "Alex", "address": "alex@contoso.com"}},
    "attendees": [{"emailAddress": {"name": "Sam"}}], "bodyPreview": "daily sync",
}


def test_calendar_event_change_keys_differ_per_change_and_version():
    created = event_change(EVENT, "created")
    assert created["type"] == "calendar.event.created"
    assert created["data"]["change"] == "created"
    assert "ck1" in created["dedupe_key"]
    updated_v2 = event_change({**EVENT, "changeKey": "ck2"}, "updated")
    assert updated_v2["dedupe_key"] != created["dedupe_key"]
    # a deletion keys on the id alone (no changeKey)
    deleted = event_change(EVENT, "deleted")
    assert deleted["dedupe_key"] == "cal:EV1:deleted:"
    assert cal_summary(EVENT)["organizer"] == "Alex"


CHAT = {"id": "19:abc", "topic": "Project X", "chatType": "group"}
CHAT_MSG = {"id": "m9", "createdDateTime": "2026-12-11T08:00:00Z",
            "from": {"user": {"id": "u1", "displayName": "Alex Weber"}},
            "body": {"contentType": "text", "content": "review the PR please"}}


def test_chat_name_and_event():
    assert chat_name(CHAT) == "Project X"
    assert chat_name({"chatType": "oneOnOne"}) == "1:1 chat"
    ev = chat_message_event(CHAT, CHAT_MSG)
    assert ev["type"] == "teams.message"
    assert ev["dedupe_key"] == "teams:19:abc:m9"
    assert ev["subject"] == "Alex Weber in Project X"
    assert "review the PR" in ev["text"]
    assert ev["data"]["chat_id"] == "19:abc"


def test_channel_event():
    team = {"id": "t1", "name": "Engineering"}
    channel = {"id": "c1", "name": "General"}
    ev = channel_message_event(team, channel, CHAT_MSG)
    assert ev["type"] == "teams.channel.message"
    assert ev["dedupe_key"] == "teamschan:c1:m9"
    assert ev["data"]["team_name"] == "Engineering"
    assert "Channel: General" in ev["text"]


def test_manifest_name_title_configurable():
    from m365_mcp.config import Config
    from m365_mcp.plugin import manifest
    m = manifest(Config(plugin_name="microsoft365-tu", plugin_title="Microsoft 365 (TU)",
                        plugin_events=("mail", "teams", "calendar")))
    assert m["name"] == "microsoft365-tu"
    assert m["title"] == "Microsoft 365 (TU)"
    types = {e["type"] for e in m["events"]}
    assert "mail.received" in types and "teams.message" in types
    assert "teams.channel.message" not in types  # channels off by default
