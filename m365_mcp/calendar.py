"""Outlook calendar over Microsoft Graph (/me/events, /me/calendarView)."""
from __future__ import annotations

import datetime as dt
from typing import Any

from .graph import GraphClient
from .util import body_text, dedupe_key, rfc3339, trim

EVENT_SELECT = "id,subject,start,end,location,organizer,attendees,isAllDay,isCancelled,webLink,seriesMasterId,type,bodyPreview,changeKey,lastModifiedDateTime"


def _when(slot: dict | None) -> str:
    slot = slot or {}
    return slot.get("dateTime", "") or ""


def _attendees(attendees: list[dict] | None) -> list[str]:
    out = []
    for a in attendees or []:
        ea = a.get("emailAddress", {}) or {}
        out.append(ea.get("name") or ea.get("address") or "")
    return [a for a in out if a]


def summary(ev: dict) -> dict:
    org = (ev.get("organizer") or {}).get("emailAddress", {}) or {}
    return {
        "id": ev.get("id"),
        "subject": ev.get("subject") or "(no title)",
        "start": _when(ev.get("start")),
        "end": _when(ev.get("end")),
        "all_day": ev.get("isAllDay"),
        "location": (ev.get("location") or {}).get("displayName", ""),
        "organizer": org.get("name") or org.get("address") or "",
        "attendees": _attendees(ev.get("attendees")),
        "cancelled": ev.get("isCancelled"),
        "web_link": ev.get("webLink"),
    }


class CalendarClient:
    def __init__(self, graph: GraphClient):
        self._g = graph

    def list_events(self, start: str, end: str, limit: int = 50) -> list[dict]:
        params = {"startDateTime": start, "endDateTime": end, "$select": EVENT_SELECT,
                  "$orderby": "start/dateTime", "$top": min(max(limit, 1), 100)}
        evs = self._g.get_all("/me/calendarView", params=params, max_items=limit)
        return [summary(e) for e in evs]

    def get_event(self, event_id: str) -> dict:
        ev = self._g.get(f"/me/events/{event_id}", params={"$select": EVENT_SELECT + ",body"})
        out = summary(ev)
        out["body"] = body_text(ev.get("body"))
        return out

    def create_event(self, subject: str, start: str, end: str | None = None,
                     all_day: bool = False, location: str = "", body: str = "",
                     attendees: list[str] | None = None, time_zone: str = "UTC") -> dict:
        def slot(value: str) -> dict:
            return {"dateTime": value, "timeZone": time_zone}

        if end is None:
            try:
                s = dt.datetime.fromisoformat(start.replace("Z", "+00:00"))
                end = (s + dt.timedelta(hours=1)).replace(tzinfo=None).isoformat()
            except ValueError:
                end = start
        payload: dict[str, Any] = {
            "subject": subject,
            "start": slot(start),
            "end": slot(end),
            "isAllDay": all_day,
        }
        if location:
            payload["location"] = {"displayName": location}
        if body:
            payload["body"] = {"contentType": "Text", "content": body}
        if attendees:
            payload["attendees"] = [{"emailAddress": {"address": a}, "type": "required"}
                                    for a in attendees]
        ev = self._g.post("/me/events", payload)
        return summary(ev)

    def update_event(self, event_id: str, subject: str | None = None, start: str | None = None,
                     end: str | None = None, location: str | None = None,
                     body: str | None = None, time_zone: str = "UTC") -> dict:
        payload: dict[str, Any] = {}
        if subject is not None:
            payload["subject"] = subject
        if start is not None:
            payload["start"] = {"dateTime": start, "timeZone": time_zone}
        if end is not None:
            payload["end"] = {"dateTime": end, "timeZone": time_zone}
        if location is not None:
            payload["location"] = {"displayName": location}
        if body is not None:
            payload["body"] = {"contentType": "Text", "content": body}
        if not payload:
            return self.get_event(event_id)
        ev = self._g.patch(f"/me/events/{event_id}", payload)
        return summary(ev)

    def delete_event(self, event_id: str) -> dict:
        self._g.delete(f"/me/events/{event_id}")
        return {"deleted": True, "id": event_id}


def event_change(ev: dict, change: str) -> dict:
    """A calendar.event.<change> plugin event for a Graph event resource."""
    s = summary(ev)
    title = s["subject"]
    lines = [f"Calendar event {change}: {title}", f"Start: {s['start']}", f"End: {s['end']}"]
    if s["location"]:
        lines.append(f"Location: {s['location']}")
    if s["organizer"]:
        lines.append(f"Organizer: {s['organizer']}")
    if ev.get("bodyPreview"):
        lines.append("")
        lines.append(trim(ev["bodyPreview"], 2000))
    # changeKey changes on every edit, so two distinct updates aren't deduped
    # as one; a deletion has no changeKey, so key on the id alone.
    version = "" if change == "deleted" else (ev.get("changeKey") or ev.get("lastModifiedDateTime") or "")
    key = dedupe_key("cal:", f"{s['id']}:{change}:{version}")
    return {
        "type": f"calendar.event.{change}",
        "dedupe_key": key,
        "subject": f"Event {change}: {title}",
        "text": "\n".join(lines),
        "data": {"id": s["id"], "subject": title, "start": s["start"], "end": s["end"],
                 "location": s["location"], "organizer": s["organizer"],
                 "attendees": s["attendees"], "change": change, "web_link": s["web_link"]},
        "occurred_at": rfc3339(s["start"]),
    }
