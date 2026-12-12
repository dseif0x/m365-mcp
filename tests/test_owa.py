"""OWA backend: session capture, transport (canary/headers/service.svc), and the
EWS-JSON request/response mapping for mail, calendar and contacts. No network —
the requests.Session is faked and records what the client would send."""
from __future__ import annotations

import json

import pytest

from m365_mcp.config import Config
from m365_mcp.owa import OwaAuthExpired, OwaClient, OwaError, envelope
from m365_mcp.owa_calendar import OwaCalendarClient
from m365_mcp.owa_contacts import OwaContactsClient
from m365_mcp.owa_mail import OwaMailClient
from m365_mcp.owa_session import (
    OwaCaptureError, OwaSession, capture_from_text, decode_jwt, parse_curl,
)


from m365_mcp.server import build


def _fake_jwt(claims: dict) -> str:
    import base64 as _b64

    def seg(obj) -> str:
        raw = json.dumps(obj).encode()
        return _b64.urlsafe_b64encode(raw).rstrip(b"=").decode()
    return f"{seg({'alg': 'RS256'})}.{seg(claims)}.{'sig' * 3}"


TOKEN = _fake_jwt({"aud": "https://outlook.office.com", "upn": "student@uni.edu", "exp": 1800000000})
CURL = f"""curl 'https://outlook.office.com/owa/service.svc?action=FindItem&app=Mail' \\
  -H 'authorization: Bearer {TOKEN}' \\
  -H 'x-owa-canary: CANARY-123' \\
  -H 'x-anchormailbox: student@uni.edu' \\
  -H 'user-agent: Mozilla/5.0 (X11; Linux x86_64) Chrome/131' \\
  -H 'cookie: X-OWA-CANARY=CANARY-123; OpenIdConnect.token=aa.bb=cc; ClientId=XYZ' \\
  --data-raw '{{"Body":{{}}}}'"""


# --------------------------------------------------------------------------
# Capture
# --------------------------------------------------------------------------

def test_parse_curl_extracts_everything():
    s = parse_curl(CURL)
    assert s.bearer == TOKEN
    assert s.canary == "CANARY-123"
    assert s.anchor_mailbox == "student@uni.edu"
    assert s.user_agent.endswith("Chrome/131")
    assert s.base == "https://outlook.office.com"
    # cookie values with '=' inside survive (split on first '=' only)
    assert s.cookies["OpenIdConnect.token"] == "aa.bb=cc"
    assert s.cookies["X-OWA-CANARY"] == "CANARY-123"
    assert s.usable


def test_capture_from_headers_block():
    block = f""":authority: outlook.office.com
authorization: Bearer {TOKEN}
x-owa-canary: CN
x-anchormailbox: a@b.com
cookie: X-OWA-CANARY=CN; foo=bar"""
    s = capture_from_text(block)
    assert s.bearer == TOKEN and s.canary == "CN" and s.cookies["foo"] == "bar"


def test_capture_requires_something_usable():
    with pytest.raises(Exception):
        parse_curl("curl 'https://outlook.office.com/owa/' -H 'accept: text/html'")


def test_session_round_trips_through_file(tmp_path):
    s = parse_curl(CURL)
    p = str(tmp_path / "sess.json")
    s.save(p)
    import os
    assert oct(os.stat(p).st_mode)[-3:] == "600"
    again = OwaSession.load(p)
    assert again.bearer == s.bearer and again.canary == s.canary


def test_canary_falls_back_to_cookie():
    s = OwaSession(cookies={"X-OWA-CANARY": "FROM-COOKIE"})
    assert s.canary == "FROM-COOKIE"


# --- token decoding & truncation guard ------------------------------------

def test_decode_jwt_reads_claims():
    tok = _fake_jwt({"aud": "https://outlook.office.com", "upn": "s@uni.edu", "exp": 1800000000})
    claims = decode_jwt(tok)
    assert claims["aud"] == "https://outlook.office.com"
    assert decode_jwt("not.a.jwt") is None
    assert decode_jwt("onlyonesegment") is None


def test_capture_rejects_truncated_bearer():
    """A terminal-chopped token (no closing quote, runs into the next -H) must be
    rejected with the fix, not saved as a corrupt session."""
    truncated = ("curl 'https://outlook.office.com/owa/service.svc?action=FindItem' \\\n"
                 "  -H 'authorization: Bearer eyJhbGc.eyJaud\n"
                 "  -H 'x-anchormailbox: s@uni.edu'")
    with pytest.raises(OwaCaptureError) as ei:
        parse_curl(truncated)
    assert "truncated" in str(ei.value).lower()


def test_capture_accepts_full_jwt_and_summarizes():
    tok = _fake_jwt({"aud": "https://outlook.cloud.microsoft", "upn": "s@uni.edu",
                     "appid": "9199bf20", "exp": 1800000000})
    curl = (f"curl 'https://outlook.cloud.microsoft/owa/service.svc?action=FindItem' "
            f"-H 'authorization: Bearer {tok}' "
            f"-H 'x-anchormailbox: s@uni.edu' "
            f"-H 'cookie: foo=bar'")
    s = parse_curl(curl)
    assert s.bearer == tok and s.base == "https://outlook.cloud.microsoft"
    red = s.redacted()
    assert red["bearer_is_jwt"] is True
    assert red["token"]["aud"] == "https://outlook.cloud.microsoft"
    assert red["token"]["user"] == "s@uni.edu"


def test_bearer_whitespace_is_stripped_in_headers():
    s = OwaSession(bearer="eyJ\n  abc", cookies={"X-OWA-CANARY": "K"})
    c = OwaClient(s)
    c._http = FakeHTTP([find_item_response([])])
    c._booted = True
    OwaMailClient(c).search()
    assert c._http.posts[0]["headers"]["Authorization"] == "Bearer eyJabc"


# --------------------------------------------------------------------------
# Fake transport
# --------------------------------------------------------------------------

class FakeResp:
    def __init__(self, status=200, body=None, text="", headers=None):
        self.status_code = status
        self._body = body
        self.text = text or (json.dumps(body) if body is not None else "")
        self.headers = headers or {}
        self.reason = "x"

    @property
    def ok(self):
        return self.status_code < 400

    def json(self):
        if self._body is None:
            raise ValueError("no json")
        return self._body


class FakeHTTP:
    """Stands in for requests.Session: records posts, returns queued responses."""
    def __init__(self, responses):
        self._responses = list(responses)
        self.posts = []
        self.gets = []
        from requests.cookies import RequestsCookieJar
        self.cookies = RequestsCookieJar()

    def get(self, url, **kw):
        self.gets.append((url, kw))
        return FakeResp(200, text="<html>owa</html>")

    def post(self, url, params=None, json=None, headers=None, timeout=None):
        self.posts.append({"url": url, "params": params, "json": json, "headers": headers})
        resp = self._responses.pop(0)
        return resp if isinstance(resp, FakeResp) else FakeResp(200, body=resp)


def make_client(responses):
    s = parse_curl(CURL)
    c = OwaClient(s)
    c._http = FakeHTTP(responses)
    c._booted = True  # skip the network bootstrap in unit tests
    return c


def find_item_response(items):
    return {"Body": {"ResponseMessages": {"Items": [
        {"ResponseClass": "Success", "ResponseCode": "NoError",
         "RootFolder": {"Items": items}}]}}}


def get_item_response(item):
    return {"Body": {"ResponseMessages": {"Items": [
        {"ResponseClass": "Success", "ResponseCode": "NoError", "Items": [item]}]}}}


def find_folder_response(folders):
    return {"Body": {"ResponseMessages": {"Items": [
        {"ResponseClass": "Success", "ResponseCode": "NoError",
         "RootFolder": {"Folders": folders}}]}}}


def find_conversation_response(convs):
    # FindConversation returns Conversations directly on Body (no ResponseMessages)
    return {"Body": {"ResponseCode": "NoError", "ResponseClass": "Success",
                     "Conversations": convs}}


# --------------------------------------------------------------------------
# Transport behaviour
# --------------------------------------------------------------------------

def test_headers_carry_canary_bearer_anchor_and_action():
    c = make_client([find_folder_response([])])
    c._booted = True
    OwaMailClient(c).list_folders()
    post = c._http.posts[0]
    h = post["headers"]
    assert h["X-OWA-CANARY"] == "CANARY-123"
    assert h["Authorization"] == "Bearer " + TOKEN
    assert h["X-AnchorMailbox"] == "student@uni.edu"
    assert h["Action"] == "FindFolder"
    assert h["X-Requested-With"] == "XMLHttpRequest"
    assert post["params"] == {"action": "FindFolder", "app": "Mail"}
    assert post["url"].endswith("/owa/service.svc")


def test_ews_error_in_200_body_raises():
    body = {"Body": {"ResponseMessages": {"Items": [
        {"ResponseClass": "Error", "ResponseCode": "ErrorItemNotFound",
         "MessageText": "nope"}]}}}
    c = make_client([body])
    with pytest.raises(OwaError) as ei:
        OwaMailClient(c).search()
    assert ei.value.code == "ErrorItemNotFound"


def test_expired_session_raises_auth_expired():
    c = make_client([FakeResp(401, text="unauthorized")])
    c._booted = True
    # One re-bootstrap then a second 401 -> OwaAuthExpired
    c._http._responses = [FakeResp(401), FakeResp(401)]
    with pytest.raises(OwaAuthExpired):
        OwaMailClient(c).list_folders()


def test_envelope_shape():
    env = envelope("FindItemRequest", {"Traversal": "Shallow"})
    assert env["__type"] == "FindItemJsonRequest:#Exchange"
    assert env["Body"]["__type"] == "FindItemRequest:#Exchange"
    assert env["Header"]["RequestServerVersion"] == "V2018_01_08"  # new-Outlook version
    assert env["Body"]["Traversal"] == "Shallow"


def test_envelope_can_omit_body_type():
    env = envelope("FindConversationRequest", {"ViewFilter": "All"}, include_body_type=False)
    assert env["__type"] == "FindConversationJsonRequest:#Exchange"
    assert "__type" not in env["Body"]  # FindConversation Body carries none
    assert env["Body"]["ViewFilter"] == "All"


# --- FindFolder (capture-verified shape) ----------------------------------

def test_list_folders_findfolder_shape_and_mapping():
    folders = [
        {"FolderId": {"Id": "F1"}, "DisplayName": "Inbox", "TotalCount": 42,
         "UnreadCount": 3, "FolderClass": "IPF.Note"},
        {"FolderId": {"Id": "F2"}, "DisplayName": "Calendar", "FolderClass": "IPF.Appointment"},
    ]
    c = make_client([find_folder_response(folders)])
    out = OwaMailClient(c).list_folders()
    body = c._http.posts[0]["json"]["Body"]
    uris = [p["FieldURI"] for p in body["FolderShape"]["AdditionalProperties"]]
    assert "FolderDisplayName" in uris and "TotalCount" in uris and "UnreadCount" in uris
    assert body["FolderShape"]["BaseShape"] == "IdOnly"
    assert body["Paging"]["__type"] == "IndexedPageView:#Exchange"
    assert body["Traversal"] == "Deep" and body["ShapeName"] == "Folder"
    assert body["ParentFolderIds"][0]["Id"] == "msgfolderroot"
    # mail folders only; Calendar (IPF.Appointment) filtered out
    assert out == [{"id": "F1", "name": "Inbox", "total": 42, "unread": 3}]


# --- FindConversation (capture-verified message list) ---------------------

def test_search_uses_findconversation_and_maps():
    conv = {
        "ConversationId": {"Id": "C1"},
        "ConversationTopic": "Seminar",
        "LastSender": {"Mailbox": {"Name": "Maria", "EmailAddress": "maria@uni.edu"}},
        "LastDeliveryTime": "2026-11-19T04:39:11+01:00",
        "UnreadCount": 0, "MessageCount": 2, "HasAttachments": False,
        "Preview": "Dear ...",
        "ItemIds": [{"Id": "M1", "ChangeKey": "K1"}, {"Id": "M2", "ChangeKey": "K2"}],
    }
    c = make_client([find_conversation_response([conv])])
    out = OwaMailClient(c).search(folder="Inbox", limit=10)
    post = c._http.posts[0]
    assert post["params"]["action"] == "FindConversation"
    body = post["json"]["Body"]
    assert "__type" not in body  # FindConversation omits Body __type
    assert body["ParentFolderId"]["BaseFolderId"]["Id"] == "inbox"
    assert body["ViewFilter"] == "All"
    s = out[0]
    assert s["id"] == "M2"  # most-recent message's ItemId, so mail_get works
    assert s["item_ids"] == ["M1", "M2"]
    assert s["subject"] == "Seminar" and s["from"] == "Maria <maria@uni.edu>"
    assert s["is_read"] is True and s["message_count"] == 2


def test_search_unread_sets_viewfilter():
    c = make_client([find_conversation_response([])])
    OwaMailClient(c).search(folder="Inbox", unread=True)
    assert c._http.posts[0]["json"]["Body"]["ViewFilter"] == "Unread"


def test_search_with_filters_falls_back_to_finditem():
    c = make_client([find_item_response([])])
    OwaMailClient(c).search(folder="Inbox", from_="bob@x.com", limit=5)
    post = c._http.posts[0]
    assert post["params"]["action"] == "FindItem"
    assert post["json"]["Body"]["QueryString"] == "from:bob@x.com"


# --------------------------------------------------------------------------
# Mail mapping
# --------------------------------------------------------------------------

def test_mail_search_builds_kql_and_maps_items():
    item = {
        "ItemId": {"Id": "AAA", "ChangeKey": "CK"},
        "Subject": "Hello", "DateTimeReceived": "2026-12-11T09:00:00Z",
        "From": {"Mailbox": {"Name": "Bob", "EmailAddress": "bob@x.com"}},
        "ToRecipients": [{"Mailbox": {"EmailAddress": "me@x.com"}}],
        "IsRead": False, "HasAttachments": True,
    }
    c = make_client([find_item_response([item])])
    out = OwaMailClient(c).search(folder="Inbox", unread=True, from_="bob@x.com", limit=5)
    body = c._http.posts[0]["json"]["Body"]
    assert body["QueryString"] == "isread:no from:bob@x.com"
    assert body["ParentFolderIds"][0]["Id"] == "inbox"
    assert body["Paging"]["MaxEntriesReturned"] == 5
    assert out[0]["id"] == "AAA"
    assert out[0]["from"] == "Bob <bob@x.com>"
    assert out[0]["is_read"] is False and out[0]["has_attachments"] is True


def test_mail_get_returns_body_text_and_attachments():
    item = {
        "ItemId": {"Id": "AAA"}, "Subject": "S",
        "Body": {"BodyType": "HTML", "Value": "<p>hi <b>there</b></p>"},
        "HasAttachments": True,
        "Attachments": [{"AttachmentId": {"Id": "att1"}, "Name": "f.pdf",
                         "ContentType": "application/pdf", "Size": 10}],
        "IsRead": True,
    }
    c = make_client([get_item_response(item)])
    out = OwaMailClient(c).get("AAA")
    assert "hi there" in out["body"]
    assert out["attachments"][0]["name"] == "f.pdf"


def test_mail_send_builds_createitem():
    c = make_client([{"Body": {"ResponseMessages": {"Items": [
        {"ResponseClass": "Success", "ResponseCode": "NoError"}]}}}])
    OwaMailClient(c).send(to=["a@x.com"], subject="Hi", body="Body", cc=["c@x.com"])
    sent = c._http.posts[0]["json"]
    assert sent["Body"]["MessageDisposition"] == "SendAndSaveCopy"
    msg = sent["Body"]["Items"][0]
    assert msg["__type"] == "Message:#Exchange"
    assert msg["ToRecipients"][0]["EmailAddress"] == "a@x.com"
    assert msg["CcRecipients"][0]["EmailAddress"] == "c@x.com"


def test_mail_set_read_fetches_change_key_then_updates():
    # 1st call: GetItem IdOnly -> ChangeKey; 2nd: UpdateItem
    c = make_client([
        get_item_response({"ItemId": {"Id": "AAA", "ChangeKey": "CK9"}}),
        {"Body": {"ResponseMessages": {"Items": [
            {"ResponseClass": "Success", "ResponseCode": "NoError"}]}}},
    ])
    OwaMailClient(c).set_read("AAA", True)
    upd = c._http.posts[1]["json"]["Body"]["ItemChanges"][0]
    assert upd["ItemId"]["Id"] == "AAA" and upd["ItemId"]["ChangeKey"] == "CK9"
    assert upd["Updates"][0]["Item"]["IsRead"] is True


# --------------------------------------------------------------------------
# Calendar mapping
# --------------------------------------------------------------------------

def get_calendar_view_response(items):
    # GetCalendarView returns Items directly on Body (like FindConversation)
    return {"Body": {"ResponseCode": "NoError", "ResponseClass": "Success", "Items": items}}


def test_calendar_list_uses_getcalendarview():
    ev = {"ItemId": {"Id": "E1"}, "Subject": "Standup",
          "Start": "2026-12-11T09:00:00Z", "End": "2026-12-11T09:15:00Z",
          "Location": "Room 1", "IsAllDayEvent": False,
          "Organizer": {"Mailbox": {"Name": "Ann", "EmailAddress": "ann@x.com"}}}
    c = make_client([get_calendar_view_response([ev])])
    out = OwaCalendarClient(c).list_events("2026-12-11T00:00:00Z", "2026-12-12T00:00:00Z")
    post = c._http.posts[0]
    assert post["params"]["action"] == "GetCalendarView"
    body = post["json"]["Body"]
    # Dedicated GetCalendarView action: CalendarId + RangeStart/RangeEnd (naive,
    # UTC, ".000"), result in Body.Items — not FindItem/CalendarView.
    assert body["CalendarId"]["BaseFolderId"]["Id"] == "calendar"
    assert body["RangeStart"] == "2026-12-11T00:00:00.000"
    assert body["RangeEnd"] == "2026-12-12T00:00:00.000"
    assert "CalendarView" not in body and "ItemShape" not in body
    assert out[0]["organizer"] == "Ann <ann@x.com>"
    assert out[0]["location"] == "Room 1"


def test_calendar_create_sets_invitations_when_attendees():
    c = make_client([get_item_response({"ItemId": {"Id": "E2"}, "Subject": "Sync"})])
    OwaCalendarClient(c).create_event("Sync", "2026-12-11T10:00:00", attendees=["x@y.com"])
    body = c._http.posts[0]["json"]["Body"]
    assert body["SendMeetingInvitations"] == "SendToAllAndSaveCopy"
    assert body["Items"][0]["RequiredAttendees"][0]["Mailbox"]["EmailAddress"] == "x@y.com"


# --------------------------------------------------------------------------
# Contacts mapping
# --------------------------------------------------------------------------

def test_contacts_parses_dictionary_fields():
    c = make_client([find_item_response([{
        "ItemId": {"Id": "C1"}, "DisplayName": "Jane Roe",
        "EmailAddresses": {"Entries": [{"Key": "EmailAddress1", "Value": "jane@x.com"}]},
        "PhoneNumbers": {"Entries": [{"Key": "MobilePhone", "Value": "+100"}]},
        "CompanyName": "Acme", "JobTitle": "Eng",
    }])])
    out = OwaContactsClient(c).search_contacts("jane")
    assert out[0]["display_name"] == "Jane Roe"
    assert out[0]["emails"] == ["jane@x.com"]
    assert out[0]["phones"] == ["+100"]
    assert c._http.posts[0]["json"]["Body"]["QueryString"] == "jane"


# --------------------------------------------------------------------------
# Server wiring
# --------------------------------------------------------------------------

def test_owa_backend_builds_without_session(tmp_path):
    """Server starts on the OWA backend even with no captured session: mail/cal/
    contacts tools present, Teams absent (not an OWA surface)."""
    cfg = Config(backend="owa", owa_session_path=str(tmp_path / "none.json"))
    mcp = build(cfg)
    import asyncio
    names = {t.name for t in asyncio.get_event_loop().run_until_complete(mcp.list_tools())}
    assert {"mail_search", "cal_list_events", "contacts_list", "contacts_search"} <= names
    assert not any(n.startswith("teams_") for n in names)
    assert mcp._m365_backend.kind == "owa"
