"""Outlook mail over Microsoft Graph (/me/messages, /me/mailFolders)."""
from __future__ import annotations

from typing import Any

from .graph import GraphClient
from .util import body_text, trim

# Fields fetched for a message summary (cheap: no body).
SUMMARY_SELECT = "id,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,hasAttachments,bodyPreview,webLink,internetMessageId"


def _addr(recipient: dict | None) -> str:
    ea = (recipient or {}).get("emailAddress", {}) or {}
    name, addr = ea.get("name", ""), ea.get("address", "")
    if name and addr and name != addr:
        return f"{name} <{addr}>"
    return addr or name


def _addrs(recipients: list[dict] | None) -> list[str]:
    return [_addr(r) for r in (recipients or [])]


def summary(msg: dict) -> dict:
    return {
        "id": msg.get("id"),
        "subject": msg.get("subject") or "(no subject)",
        "from": _addr(msg.get("from")),
        "to": _addrs(msg.get("toRecipients")),
        "cc": _addrs(msg.get("ccRecipients")),
        "received": msg.get("receivedDateTime"),
        "is_read": msg.get("isRead"),
        "has_attachments": msg.get("hasAttachments"),
        "preview": msg.get("bodyPreview"),
        "web_link": msg.get("webLink"),
        "message_id": msg.get("internetMessageId"),
    }


class MailClient:
    def __init__(self, graph: GraphClient):
        self._g = graph

    def list_folders(self) -> list[dict]:
        folders = self._g.get_all("/me/mailFolders", params={"$top": 100,
                                  "$select": "id,displayName,totalItemCount,unreadItemCount"})
        return [{"id": f.get("id"), "name": f.get("displayName"),
                 "total": f.get("totalItemCount"), "unread": f.get("unreadItemCount")}
                for f in folders]

    def search(self, folder: str = "Inbox", unread: bool = False, from_: str | None = None,
               subject: str | None = None, query: str | None = None, limit: int = 20) -> list[dict]:
        params: dict[str, Any] = {"$select": SUMMARY_SELECT, "$top": min(max(limit, 1), 100)}
        path = f"/me/mailFolders/{folder}/messages"
        if query:
            # $search can't be combined with $orderby/$filter in Graph.
            params["$search"] = f'"{query}"'
        else:
            filters = []
            if unread:
                filters.append("isRead eq false")
            if from_:
                filters.append(f"from/emailAddress/address eq '{from_}'")
            if subject:
                safe = subject.replace("'", "''")
                filters.append(f"contains(subject,'{safe}')")
            if filters:
                params["$filter"] = " and ".join(filters)
            params["$orderby"] = "receivedDateTime desc"
        return [summary(m) for m in self._g.get_all(path, params=params, max_items=limit)]

    def get(self, message_id: str, mark_read: bool = False) -> dict:
        msg = self._g.get(f"/me/messages/{message_id}",
                          params={"$select": SUMMARY_SELECT + ",body"})
        out = summary(msg)
        out["body"] = body_text(msg.get("body"))
        if msg.get("hasAttachments"):
            atts = self._g.get_all(f"/me/messages/{message_id}/attachments",
                                   params={"$select": "id,name,contentType,size"})
            out["attachments"] = [{"id": a.get("id"), "name": a.get("name"),
                                   "content_type": a.get("contentType"), "size": a.get("size")}
                                  for a in atts]
        if mark_read and not msg.get("isRead"):
            self._g.patch(f"/me/messages/{message_id}", {"isRead": True})
            out["is_read"] = True
        return out

    def send(self, to: list[str], subject: str, body: str, cc: list[str] | None = None,
             html: bool = False) -> dict:
        def rcpts(addrs: list[str] | None) -> list[dict]:
            return [{"emailAddress": {"address": a}} for a in (addrs or [])]

        message = {
            "subject": subject,
            "body": {"contentType": "HTML" if html else "Text", "content": body},
            "toRecipients": rcpts(to),
            "ccRecipients": rcpts(cc),
        }
        self._g.post("/me/sendMail", {"message": message, "saveToSentItems": True})
        return {"sent": True, "to": to, "subject": subject}

    def reply(self, message_id: str, body: str, reply_all: bool = False) -> dict:
        action = "replyAll" if reply_all else "reply"
        self._g.post(f"/me/messages/{message_id}/{action}", {"comment": body})
        return {"replied": True, "reply_all": reply_all}

    def move(self, message_id: str, folder: str) -> dict:
        msg = self._g.post(f"/me/messages/{message_id}/move", {"destinationId": folder})
        return {"moved": True, "folder": folder, "id": msg.get("id", message_id)}

    def set_read(self, message_id: str, read: bool = True) -> dict:
        self._g.patch(f"/me/messages/{message_id}", {"isRead": read})
        return {"id": message_id, "is_read": read}


def event_from_message(msg: dict, folder: str) -> dict:
    """A mail.received plugin event for a Graph message (with its body)."""
    from .util import dedupe_key, rfc3339  # local import to keep mail import-light

    s = summary(msg)
    mid = s.get("message_id") or s["id"]
    head = f"From: {s['from']}\nTo: {', '.join(s['to'])}\n"
    if s["cc"]:
        head += f"Cc: {', '.join(s['cc'])}\n"
    head += f"Subject: {s['subject']}\nDate: {s['received']}\n\n"
    text = head + trim(body_text(msg.get("body")) or (s.get("preview") or ""), 4000)
    return {
        "type": "mail.received",
        "dedupe_key": dedupe_key("mail:", mid),
        "subject": s["subject"],
        "text": text,
        "data": {"folder": folder, "id": s["id"], "message_id": mid, "from": s["from"],
                 "to": s["to"], "cc": s["cc"], "subject": s["subject"],
                 "has_attachments": s["has_attachments"], "web_link": s["web_link"]},
        "occurred_at": rfc3339(s.get("received") or ""),
    }
