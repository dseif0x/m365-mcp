"""Microsoft Teams over Graph: 1:1 and group chats (/me/chats) and, when the
tenant allows it, team channels (/teams/.../channels)."""
from __future__ import annotations

from .graph import GraphClient
from .util import body_text, dedupe_key, rfc3339, trim


def _sender(msg: dict) -> str:
    frm = (msg.get("from") or {})
    user = (frm.get("user") or {})
    app = (frm.get("application") or {})
    return user.get("displayName") or app.get("displayName") or "(unknown)"


def chat_name(chat: dict) -> str:
    if chat.get("topic"):
        return chat["topic"]
    kind = chat.get("chatType", "chat")
    return {"oneOnOne": "1:1 chat", "group": "group chat", "meeting": "meeting chat"}.get(kind, "chat")


def message_summary(msg: dict) -> dict:
    return {
        "id": msg.get("id"),
        "from": _sender(msg),
        "created": msg.get("createdDateTime"),
        "text": body_text(msg.get("body")),
        "importance": msg.get("importance"),
        "web_url": msg.get("webUrl"),
    }


class TeamsClient:
    def __init__(self, graph: GraphClient):
        self._g = graph

    # ---- chats ---------------------------------------------------------
    def list_chats(self, limit: int = 20) -> list[dict]:
        chats = self._g.get_all("/me/chats", params={
            "$expand": "lastMessagePreview", "$top": min(max(limit, 1), 50)}, max_items=limit)
        out = []
        for c in chats:
            prev = c.get("lastMessagePreview") or {}
            out.append({"id": c.get("id"), "name": chat_name(c), "type": c.get("chatType"),
                        "last_message_at": prev.get("createdDateTime"),
                        "last_message": trim(body_text(prev.get("body")), 200)})
        return out

    def list_messages(self, chat_id: str, limit: int = 20) -> list[dict]:
        msgs = self._g.get_all(f"/me/chats/{chat_id}/messages",
                               params={"$top": min(max(limit, 1), 50)}, max_items=limit)
        return [message_summary(m) for m in msgs if m.get("messageType", "message") == "message"]

    def send_message(self, chat_id: str, text: str, html: bool = False) -> dict:
        body = {"body": {"contentType": "html" if html else "text", "content": text}}
        msg = self._g.post(f"/me/chats/{chat_id}/messages", body)
        return {"sent": True, "chat_id": chat_id, "id": msg.get("id")}

    # ---- teams and channels (may need admin consent) -------------------
    def list_teams(self) -> list[dict]:
        teams = self._g.get_all("/me/joinedTeams", params={"$select": "id,displayName,description"})
        return [{"id": t.get("id"), "name": t.get("displayName"),
                 "description": t.get("description")} for t in teams]

    def list_channels(self, team_id: str) -> list[dict]:
        chans = self._g.get_all(f"/teams/{team_id}/channels",
                                params={"$select": "id,displayName,description"})
        return [{"id": c.get("id"), "name": c.get("displayName"),
                 "description": c.get("description")} for c in chans]

    def list_channel_messages(self, team_id: str, channel_id: str, limit: int = 20) -> list[dict]:
        msgs = self._g.get_all(f"/teams/{team_id}/channels/{channel_id}/messages",
                               params={"$top": min(max(limit, 1), 50)}, max_items=limit)
        return [message_summary(m) for m in msgs if m.get("messageType", "message") == "message"]

    def send_channel_message(self, team_id: str, channel_id: str, text: str, html: bool = False) -> dict:
        body = {"body": {"contentType": "html" if html else "text", "content": text}}
        msg = self._g.post(f"/teams/{team_id}/channels/{channel_id}/messages", body)
        return {"sent": True, "team_id": team_id, "channel_id": channel_id, "id": msg.get("id")}


def chat_message_event(chat: dict, msg: dict) -> dict:
    """A teams.message plugin event for a chat message (or its preview)."""
    s = message_summary(msg)
    name = chat_name(chat)
    subject = f"{s['from']} in {name}"
    text = f"From: {s['from']}\nChat: {name}\n\n{trim(s['text'], 4000)}"
    return {
        "type": "teams.message",
        "dedupe_key": dedupe_key("teams:", f"{chat.get('id')}:{s['id']}"),
        "subject": subject,
        "text": text,
        "data": {"chat_id": chat.get("id"), "chat_name": name, "chat_type": chat.get("chatType"),
                 "message_id": s["id"], "from": s["from"], "web_url": s["web_url"]},
        "occurred_at": rfc3339(s["created"] or ""),
    }


def channel_message_event(team: dict, channel: dict, msg: dict) -> dict:
    """A teams.channel.message plugin event for a channel message."""
    s = message_summary(msg)
    where = f"{team.get('name')} / {channel.get('name')}"
    subject = f"{s['from']} in {where}"
    text = f"From: {s['from']}\nTeam: {team.get('name')}\nChannel: {channel.get('name')}\n\n{trim(s['text'], 4000)}"
    return {
        "type": "teams.channel.message",
        "dedupe_key": dedupe_key("teamschan:", f"{channel.get('id')}:{s['id']}"),
        "subject": subject,
        "text": text,
        "data": {"team_id": team.get("id"), "team_name": team.get("name"),
                 "channel_id": channel.get("id"), "channel_name": channel.get("name"),
                 "message_id": s["id"], "from": s["from"], "web_url": s["web_url"]},
        "occurred_at": rfc3339(s["created"] or ""),
    }
