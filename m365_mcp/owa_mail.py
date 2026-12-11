"""Outlook mail over the OWA ``service.svc`` gateway (EWS-JSON).

Mirrors :class:`m365_mcp.mail.MailClient` method-for-method and returns the same
summary dicts, so the MCP mail tools work unchanged when ``M365_BACKEND=owa``.

Where the Graph client used ``$filter``/``$search``, this uses EWS: ``FindFolder``
and ``FindItem`` with a KQL ``QueryString`` (``from:``, ``subject:``, ``isread:no``)
— far more robust than hand-built EWS ``Restriction`` JSON — ``GetItem`` for a
full message, and ``CreateItem``/``MoveItem``/``UpdateItem`` for send/move/flag.
"""
from __future__ import annotations

from .owa import OwaClient, OwaError, distinguished_folder, envelope, folder_id, item_id, prop, t
from .util import html_to_text

# Fields asked for in a message summary (cheap: no body).
SUMMARY_PROPS = [
    "item:Subject", "item:DateTimeReceived", "message:From", "message:ToRecipients",
    "message:CcRecipients", "message:IsRead", "item:HasAttachments",
    "message:InternetMessageId",
]
# A message id is only useful downstream with its ChangeKey for edits; IdOnly
# plus these additional props is what FindItem returns per row.
FIND_ITEM_SHAPE = {
    "__type": t("ItemResponseShape"),
    "BaseShape": "IdOnly",
    "AdditionalProperties": [prop(p) for p in SUMMARY_PROPS],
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
    """Same keys as :func:`m365_mcp.mail.summary`, from an EWS item."""
    iid = (item.get("ItemId") or {})
    return {
        "id": iid.get("Id"),
        "change_key": iid.get("ChangeKey"),  # extra; harmless to the tools
        "subject": item.get("Subject") or "(no subject)",
        "from": _mailbox(item.get("From")),
        "to": _mailboxes(item.get("ToRecipients")),
        "cc": _mailboxes(item.get("CcRecipients")),
        "received": item.get("DateTimeReceived"),
        "is_read": item.get("IsRead"),
        "has_attachments": item.get("HasAttachments"),
        "preview": (item.get("Preview") or "").strip() or None,
        "web_link": None,  # EWS has no webLink; OWA deep-links aren't stable
        "message_id": item.get("InternetMessageId"),
    }


class OwaMailClient:
    def __init__(self, owa: OwaClient):
        self._o = owa

    # ---- folders -------------------------------------------------------
    def list_folders(self) -> list[dict]:
        req = envelope("FindFolderRequest", {
            "FolderShape": {"__type": t("FolderResponseShape"), "BaseShape": "Default"},
            "ParentFolderIds": [distinguished_folder("msgfolderroot")],
            "Traversal": "Deep",
        })
        body = self._o.action("FindFolder", req)
        msgs = OwaClient.response_messages(body)
        folders = (((msgs[0] if msgs else {}).get("RootFolder") or {}).get("Folders")) or []
        out = []
        for f in folders:
            if f.get("FolderClass") and not str(f["FolderClass"]).startswith("IPF.Note"):
                continue  # mail folders only (skip calendar/contacts/task folders)
            out.append({
                "id": (f.get("FolderId") or {}).get("Id"),
                "name": f.get("DisplayName"),
                "total": f.get("TotalCount"),
                "unread": f.get("UnreadCount"),
            })
        return out

    # ---- search --------------------------------------------------------
    def search(self, folder: str = "Inbox", unread: bool = False, from_: str | None = None,
               subject: str | None = None, query: str | None = None, limit: int = 20) -> list[dict]:
        limit = min(max(limit, 1), 100)
        body: dict = {
            "ItemShape": FIND_ITEM_SHAPE,
            "ParentFolderIds": [folder_id(folder)],
            "Traversal": "Shallow",
            "Paging": {"__type": t("IndexedPageView"), "BasePoint": "Beginning",
                       "Offset": 0, "MaxEntriesReturned": limit},
            "SortOrder": [{"__type": t("SortResults"), "Order": "Descending",
                           "Path": prop("item:DateTimeReceived")}],
        }
        kql = query or _kql(unread=unread, from_=from_, subject=subject)
        if kql:
            # EWS QueryString serializes as a plain string in OWA's JSON.
            body["QueryString"] = kql
        resp = self._o.action("FindItem", envelope("FindItemRequest", body))
        msgs = OwaClient.response_messages(resp)
        items = (((msgs[0] if msgs else {}).get("RootFolder") or {}).get("Items")) or []
        return [summary(m) for m in items[:limit]]

    # ---- one message ---------------------------------------------------
    def get(self, message_id: str, mark_read: bool = False) -> dict:
        shape = {
            "__type": t("ItemResponseShape"),
            "BaseShape": "IdOnly",
            "BodyType": "Text",
            "AdditionalProperties": [prop(p) for p in SUMMARY_PROPS]
                                    + [prop("item:Body"), prop("item:Attachments")],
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
        """UpdateItem message:IsRead. Fetches the current ChangeKey first when we
        only have the Id (EWS wants it for optimistic concurrency)."""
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
                    "Path": prop("message:IsRead"),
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
    """The first item out of a GetItem/CreateItem/MoveItem response."""
    for msg in OwaClient.response_messages(body):
        items = msg.get("Items") or []
        if items:
            return items[0]
    return None
