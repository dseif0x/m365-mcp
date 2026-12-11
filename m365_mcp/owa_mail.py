"""Outlook mail over the OWA ``service.svc`` gateway (EWS-JSON).

Mirrors :class:`m365_mcp.mail.MailClient` and returns the same summary dicts, so
the MCP mail tools work unchanged when ``M365_BACKEND=owa``.

Wire shapes here were taken from a real new-Outlook (outlook.cloud.microsoft)
HAR capture:
  * folders  -> ``FindFolder`` (IdOnly + enum FieldURIs + IndexedPageView),
  * messages -> ``FindConversation`` (the list view the new client uses; returns
    ``Body.Conversations[]`` with per-message ``ItemIds``),
  * one message/body -> ``GetItem`` on an ItemId.
Note OWA's JSON FieldURIs are enum names WITHOUT the ``item:``/``folder:`` prefix
(e.g. ``Subject``, ``FolderDisplayName``), unlike SOAP EWS.
"""
from __future__ import annotations

from .owa import (
    OwaClient, OwaError, distinguished_folder, envelope, folder_id, item_id, prop, t,
)
from .util import html_to_text

# Per-message summary fields (enum FieldURIs; no "item:"/"message:" prefix).
SUMMARY_PROPS = [
    "Subject", "DateTimeReceived", "From", "ToRecipients", "CcRecipients",
    "IsRead", "HasAttachments", "InternetMessageId",
]
FIND_ITEM_SHAPE = {
    "__type": t("ItemResponseShape"),
    "BaseShape": "IdOnly",
    "AdditionalProperties": [prop(p) for p in SUMMARY_PROPS],
}
# Folder list: exactly the FieldURIs the browser asks for.
FOLDER_PROPS = ["FolderDisplayName", "FolderClass", "TotalCount", "UnreadCount",
                "ChildFolderCount", "ParentFolderId"]
FOLDER_SHAPE = {
    "__type": t("FolderResponseShape"),
    "BaseShape": "IdOnly",
    "AdditionalProperties": [prop(p) for p in FOLDER_PROPS],
}


def _mailbox(mb: dict | None) -> str:
    mb = (mb or {}).get("Mailbox", mb) or {}
    name, addr = mb.get("Name", ""), mb.get("EmailAddress", "")
    if name and addr and name != addr:
        return f"{name} <{addr}>"
    return addr or name


def _mailboxes(arr: list[dict] | None) -> list[str]:
    return [a for a in (_mailbox(x) for x in (arr or [])) if a]


def _body_text(body: dict | None) -> str:
    """Plain text of an EWS ``Body`` ({BodyType, Value})."""
    if not body:
        return ""
    value = body.get("Value", "") or ""
    if (body.get("BodyType") or "").lower() == "html":
        return html_to_text(value)
    return value.strip()


def summary(item: dict) -> dict:
    """Summary of a single EWS message item (GetItem / FindItem)."""
    iid = item.get("ItemId") or {}
    return {
        "id": iid.get("Id"),
        "change_key": iid.get("ChangeKey"),
        "subject": item.get("Subject") or "(no subject)",
        "from": _mailbox(item.get("From")),
        "to": _mailboxes(item.get("ToRecipients")),
        "cc": _mailboxes(item.get("CcRecipients")),
        "received": item.get("DateTimeReceived"),
        "is_read": item.get("IsRead"),
        "has_attachments": item.get("HasAttachments"),
        "preview": (item.get("Preview") or "").strip() or None,
        "web_link": None,
        "message_id": item.get("InternetMessageId"),
    }


def conversation_summary(conv: dict) -> dict:
    """Summary of a FindConversation row. ``id`` is the most-recent message's
    ItemId (so mail_get works on it); the conversation is kept for reference."""
    item_ids = conv.get("ItemIds") or []
    latest = item_ids[-1] if item_ids else {}
    return {
        "id": latest.get("Id") or (conv.get("ConversationId") or {}).get("Id"),
        "change_key": latest.get("ChangeKey"),
        "conversation_id": (conv.get("ConversationId") or {}).get("Id"),
        "item_ids": [i.get("Id") for i in item_ids],
        "subject": conv.get("ConversationTopic") or "(no subject)",
        "from": _mailbox(conv.get("LastSender")),
        "to": [],
        "cc": [],
        "received": conv.get("LastDeliveryTime"),
        "is_read": (conv.get("UnreadCount") or 0) == 0,
        "has_attachments": conv.get("HasAttachments"),
        "preview": (conv.get("Preview") or "").strip() or None,
        "message_count": conv.get("MessageCount"),
        "web_link": None,
        "message_id": None,
    }


class OwaMailClient:
    def __init__(self, owa: OwaClient):
        self._o = owa

    # ---- folders (FindFolder — capture-verified) -----------------------
    def list_folders(self) -> list[dict]:
        req = envelope("FindFolderRequest", {
            "FolderShape": FOLDER_SHAPE,
            "Paging": {"__type": t("IndexedPageView"), "BasePoint": "Beginning",
                       "Offset": 0, "MaxEntriesReturned": 1000},
            "ParentFolderIds": [distinguished_folder("msgfolderroot")],
            "ShapeName": "Folder",
            "Traversal": "Deep",
        })
        body = self._o.action("FindFolder", req)
        msgs = OwaClient.response_messages(body)
        folders = (((msgs[0] if msgs else {}).get("RootFolder") or {}).get("Folders")) or []
        out = []
        for f in folders:
            cls = f.get("FolderClass") or ""
            if cls and not cls.startswith("IPF.Note"):
                continue  # mail folders only
            out.append({
                "id": (f.get("FolderId") or {}).get("Id"),
                "name": f.get("DisplayName"),
                "total": f.get("TotalCount"),
                "unread": f.get("UnreadCount"),
            })
        return out

    # ---- message list (FindConversation — capture-verified) ------------
    def search(self, folder: str = "Inbox", unread: bool = False, from_: str | None = None,
               subject: str | None = None, query: str | None = None, limit: int = 20) -> list[dict]:
        limit = min(max(limit, 1), 100)
        # Text filters go through classic FindItem + KQL; a plain/unread listing
        # uses FindConversation, which is what the new Outlook itself issues.
        if query or from_ or subject:
            return self._find_item(folder, unread, from_, subject, query, limit)
        return self._find_conversation(folder, unread, limit)

    def _find_conversation(self, folder: str, unread: bool, limit: int) -> list[dict]:
        body = {
            "ParentFolderId": {"__type": t("TargetFolderId"), "BaseFolderId": folder_id(folder)},
            "ConversationShape": {"__type": t("ConversationResponseShape"), "BaseShape": "IdOnly"},
            "ShapeName": "ReactConversationListView",
            "Paging": {"__type": t("IndexedPageView"), "BasePoint": "Beginning",
                       "Offset": 0, "MaxEntriesReturned": limit},
            "ViewFilter": "Unread" if unread else "All",
            "SortOrder": [{"__type": t("SortResults"), "Order": "Descending",
                           "Path": prop("ConversationLastDeliveryTime")}],
        }
        resp = self._o.action("FindConversation",
                              envelope("FindConversationRequest", body, include_body_type=False))
        convs = (resp.get("Body") or {}).get("Conversations") or []
        return [conversation_summary(c) for c in convs[:limit]]

    def _find_item(self, folder: str, unread: bool, from_: str | None,
                   subject: str | None, query: str | None, limit: int) -> list[dict]:
        body: dict = {
            "ItemShape": FIND_ITEM_SHAPE,
            "ParentFolderIds": [folder_id(folder)],
            "Traversal": "Shallow",
            "Paging": {"__type": t("IndexedPageView"), "BasePoint": "Beginning",
                       "Offset": 0, "MaxEntriesReturned": limit},
            "SortOrder": [{"__type": t("SortResults"), "Order": "Descending",
                           "Path": prop("DateTimeReceived")}],
        }
        kql = query or _kql(unread=unread, from_=from_, subject=subject)
        if kql:
            body["QueryString"] = kql
        resp = self._o.action("FindItem", envelope("FindItemRequest", body))
        msgs = OwaClient.response_messages(resp)
        items = (((msgs[0] if msgs else {}).get("RootFolder") or {}).get("Items")) or []
        return [summary(m) for m in items[:limit]]

    # ---- one message (GetItem) -----------------------------------------
    def get(self, message_id: str, mark_read: bool = False) -> dict:
        shape = {
            "__type": t("ItemResponseShape"),
            "BaseShape": "IdOnly",
            "BodyType": "Text",
            "AdditionalProperties": [prop(p) for p in SUMMARY_PROPS]
                                    + [prop("Body"), prop("Attachments")],
        }
        req = envelope("GetItemRequest", {"ItemShape": shape, "ItemIds": [item_id(message_id)]})
        body = self._o.action("GetItem", req)
        item = _first_item(body)
        if not item:
            raise OwaError(200, "ErrorItemNotFound", f"no message {message_id}")
        out = summary(item)
        out["body"] = _body_text(item.get("Body"))
        atts = item.get("Attachments") or []
        if atts:
            out["attachments"] = [{
                "id": (a.get("AttachmentId") or {}).get("Id"),
                "name": a.get("Name"), "content_type": a.get("ContentType"), "size": a.get("Size"),
            } for a in atts]
        if mark_read and item.get("IsRead") is False:
            self._set_read(item.get("ItemId") or {}, True)
            out["is_read"] = True
        return out

    # ---- send / reply --------------------------------------------------
    def send(self, to: list[str], subject: str, body: str, cc: list[str] | None = None,
             html: bool = False) -> dict:
        message = {
            "__type": t("Message"),
            "Subject": subject,
            "Body": {"__type": t("Body"), "BodyType": "HTML" if html else "Text", "Value": body},
            "ToRecipients": [{"__type": t("Mailbox"), "EmailAddress": a} for a in to],
        }
        if cc:
            message["CcRecipients"] = [{"__type": t("Mailbox"), "EmailAddress": a} for a in cc]
        req = envelope("CreateItemRequest", {
            "MessageDisposition": "SendAndSaveCopy",
            "Items": [message],
        })
        self._o.action("CreateItem", req)
        return {"sent": True, "to": to, "subject": subject}

    def reply(self, message_id: str, body: str, reply_all: bool = False) -> dict:
        kind = "ReplyAllToItem" if reply_all else "ReplyToItem"
        reply = {
            "__type": t(kind),
            "ReferenceItemId": item_id(message_id),
            "NewBodyContent": {"__type": t("Body"), "BodyType": "Text", "Value": body},
        }
        req = envelope("CreateItemRequest", {
            "MessageDisposition": "SendAndSaveCopy",
            "Items": [reply],
        })
        self._o.action("CreateItem", req)
        return {"replied": True, "reply_all": reply_all}

    # ---- move / flag ---------------------------------------------------
    def move(self, message_id: str, folder: str) -> dict:
        req = envelope("MoveItemRequest", {
            "ToFolderId": {"__type": t("TargetFolderId"), "BaseFolderId": folder_id(folder)},
            "ItemIds": [item_id(message_id)],
        })
        body = self._o.action("MoveItem", req)
        new = _first_item(body)
        new_id = (new.get("ItemId") or {}).get("Id") if new else message_id
        return {"moved": True, "folder": folder, "id": new_id or message_id}

    def set_read(self, message_id: str, read: bool = True) -> dict:
        self._set_read({"Id": message_id}, read)
        return {"id": message_id, "is_read": read}

    # ---- internals -----------------------------------------------------
    def _set_read(self, iid: dict, read: bool) -> None:
        change_key = iid.get("ChangeKey")
        if not change_key:
            shape = {"__type": t("ItemResponseShape"), "BaseShape": "IdOnly"}
            got = _first_item(self._o.action("GetItem", envelope(
                "GetItemRequest", {"ItemShape": shape, "ItemIds": [item_id(iid["Id"])]})))
            change_key = ((got or {}).get("ItemId") or {}).get("ChangeKey")
        req = envelope("UpdateItemRequest", {
            "ConflictResolution": "AlwaysOverwrite",
            "MessageDisposition": "SaveOnly",
            "ItemChanges": [{
                "__type": t("ItemChange"),
                "ItemId": item_id(iid["Id"], change_key),
                "Updates": [{
                    "__type": t("SetItemField"),
                    "Path": prop("IsRead"),
                    "Item": {"__type": t("Message"), "IsRead": bool(read)},
                }],
            }],
        })
        self._o.action("UpdateItem", req)


def _kql(*, unread: bool, from_: str | None, subject: str | None) -> str:
    parts: list[str] = []
    if unread:
        parts.append("isread:no")
    if from_:
        parts.append(f"from:{from_}")
    if subject:
        parts.append(f'subject:"{subject}"')
    return " ".join(parts)


def _first_item(body: dict) -> dict | None:
    for msg in OwaClient.response_messages(body):
        items = msg.get("Items") or []
        if items:
            return items[0]
    return None


def mail_event(s: dict, folder: str, body: str | None = None) -> dict:
    """A `mail.received` plugin event from an OWA summary — identical shape to
    :func:`m365_mcp.mail.event_from_message`, so the hub/agents can't tell the
    backends apart. `body` (full text, from GetItem) is used when available;
    otherwise the conversation preview."""
    from .util import dedupe_key, rfc3339, trim

    mid = s.get("message_id") or s["id"]
    head = f"From: {s.get('from')}\nTo: {', '.join(s.get('to') or [])}\n"
    if s.get("cc"):
        head += f"Cc: {', '.join(s['cc'])}\n"
    head += f"Subject: {s.get('subject')}\nDate: {s.get('received')}\n\n"
    text = head + trim((body if body is not None else (s.get("preview") or "")), 4000)
    return {
        "type": "mail.received",
        "dedupe_key": dedupe_key("mail:", mid),
        "subject": s.get("subject"),
        "text": text,
        "data": {"folder": folder, "id": s["id"], "message_id": s.get("message_id"),
                 "from": s.get("from"), "to": s.get("to") or [], "cc": s.get("cc") or [],
                 "subject": s.get("subject"), "has_attachments": s.get("has_attachments"),
                 "web_link": s.get("web_link")},
        "occurred_at": rfc3339(s.get("received") or ""),
    }
