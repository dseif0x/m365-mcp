"""Outlook calendar over the OWA ``service.svc`` gateway (EWS-JSON).

Mirrors :class:`m365_mcp.calendar.CalendarClient` and returns the same summary
dicts, so the MCP ``cal_*`` tools work unchanged under ``M365_BACKEND=owa``.

Listing uses ``FindItem`` with a ``CalendarView`` (which expands recurrences the
way OWA's grid does); the rest are ``GetItem`` / ``CreateItem`` / ``UpdateItem`` /
``DeleteItem`` on the ``calendar`` distinguished folder.
"""
from __future__ import annotations

import datetime as dt

from .owa import OwaClient, OwaError, distinguished_folder, envelope, item_id, prop, t
from .owa_mail import _body_text, _first_item, _mailbox

# OWA JSON FieldURIs are enum names, no "item:"/"calendar:" prefix.
EVENT_PROPS = [
    "Subject", "Start", "End", "Location", "Organizer", "RequiredAttendees",
    "IsAllDayEvent", "IsCancelled",
]
EVENT_SHAPE = {
    "__type": t("ItemResponseShape"),
    "BaseShape": "IdOnly",
    "AdditionalProperties": [prop(p) for p in EVENT_PROPS],
}


def _attendees(arr: list[dict] | None) -> list[str]:
    out = []
    for a in arr or []:
        out.append(_mailbox(a.get("Mailbox", a)))
    return [a for a in out if a]


def summary(ev: dict) -> dict:
    """Same keys as :func:`m365_mcp.calendar.summary`, from an EWS CalendarItem."""
    loc = ev.get("Location")
    if isinstance(loc, dict):  # EnhancedLocation on newer builds
        loc = loc.get("DisplayName", "")
    return {
        "id": (ev.get("ItemId") or {}).get("Id"),
        "change_key": (ev.get("ItemId") or {}).get("ChangeKey"),
        "subject": ev.get("Subject") or "(no title)",
        "start": ev.get("Start", ""),
        "end": ev.get("End", ""),
        "all_day": ev.get("IsAllDayEvent"),
        "location": loc or "",
        "organizer": _mailbox(ev.get("Organizer")),
        "attendees": _attendees(ev.get("RequiredAttendees")) + _attendees(ev.get("OptionalAttendees")),
        "cancelled": ev.get("IsCancelled"),
        "web_link": None,
    }


class OwaCalendarClient:
    def __init__(self, owa: OwaClient):
        self._o = owa

    def list_events(self, start: str, end: str, limit: int = 50) -> list[dict]:
        """List events in [start, end]. The new Outlook uses the dedicated
        `GetCalendarView` action (expands recurrences) — NOT FindItem+CalendarView
        — with a `CalendarId`/`RangeStart`/`RangeEnd` body and the result in
        `Body.Items`. Captured from real traffic."""
        limit = min(max(limit, 1), 100)
        body = {
            "CalendarId": {"__type": t("TargetFolderId"),
                           "BaseFolderId": distinguished_folder("calendar")},
            "RangeStart": _range_time(start),
            "RangeEnd": _range_time(end),
            "ClientSupportsIrm": True,
            "OptimizeExtendedPropertyLoading": True,
        }
        resp = self._o.action("GetCalendarView",
                              envelope("GetCalendarViewRequest", body), app="Calendar")
        items = (resp.get("Body") or {}).get("Items") or []
        return [summary(e) for e in items[:limit]]

    def get_event(self, event_id: str) -> dict:
        shape = {
            "__type": t("ItemResponseShape"),
            "BaseShape": "IdOnly",
            "BodyType": "Text",
            "AdditionalProperties": [prop(p) for p in EVENT_PROPS] + [prop("Body")],
        }
        resp = self._o.action("GetItem", envelope(
            "GetItemRequest", {"ItemShape": shape, "ItemIds": [item_id(event_id)]}), app="Calendar")
        ev = _first_item(resp)
        if not ev:
            raise OwaError(200, "ErrorItemNotFound", f"no event {event_id}")
        out = summary(ev)
        out["body"] = _body_text(ev.get("Body"))
        return out

    def create_event(self, subject: str, start: str, end: str | None = None,
                     all_day: bool = False, location: str = "", body: str = "",
                     attendees: list[str] | None = None, time_zone: str = "UTC") -> dict:
        if end is None:
            try:
                s = dt.datetime.fromisoformat(start.replace("Z", "+00:00"))
                end = (s + dt.timedelta(hours=1)).replace(tzinfo=None).isoformat()
            except ValueError:
                end = start
        item: dict = {
            "__type": t("CalendarItem"),
            "Subject": subject,
            "Start": start,
            "End": end,
            "IsAllDayEvent": all_day,
            # Pin the wall-clock interpretation of Start/End to the caller's zone.
            "StartTimeZoneId": time_zone,
            "EndTimeZoneId": time_zone,
        }
        if location:
            item["Location"] = location
        if body:
            item["Body"] = {"__type": t("Body"), "BodyType": "Text", "Value": body}
        if attendees:
            item["RequiredAttendees"] = [
                {"__type": t("Attendee"), "Mailbox": {"__type": t("Mailbox"), "EmailAddress": a}}
                for a in attendees]
        req = envelope("CreateItemRequest", {
            "SendMeetingInvitations": "SendToAllAndSaveCopy" if attendees else "SendToNone",
            "SavedItemFolderId": {"__type": t("TargetFolderId"),
                                  "BaseFolderId": distinguished_folder("calendar")},
            "Items": [item],
        }, time_zone=time_zone)
        resp = self._o.action("CreateItem", req, app="Calendar")
        created = _first_item(resp)
        return summary(created) if created else {"created": True, "subject": subject}

    def update_event(self, event_id: str, subject: str | None = None, start: str | None = None,
                     end: str | None = None, location: str | None = None,
                     body: str | None = None, time_zone: str = "UTC") -> dict:
        updates = []

        def set_field(uri: str, value) -> None:
            updates.append({"__type": t("SetItemField"), "Path": prop(uri),
                            "Item": {"__type": t("CalendarItem"), _field_name(uri): value}})

        if subject is not None:
            set_field("Subject", subject)
        if start is not None:
            set_field("Start", start)
        if end is not None:
            set_field("End", end)
        if location is not None:
            set_field("Location", location)
        if body is not None:
            updates.append({"__type": t("SetItemField"), "Path": prop("Body"),
                            "Item": {"__type": t("CalendarItem"),
                                     "Body": {"__type": t("Body"), "BodyType": "Text", "Value": body}}})
        if not updates:
            return self.get_event(event_id)

        change_key = self._change_key(event_id)
        req = envelope("UpdateItemRequest", {
            "ConflictResolution": "AlwaysOverwrite",
            "SendMeetingInvitationsOrCancellations": "SendToNone",
            "ItemChanges": [{"__type": t("ItemChange"),
                             "ItemId": item_id(event_id, change_key), "Updates": updates}],
        }, time_zone=time_zone)
        resp = self._o.action("UpdateItem", req, app="Calendar")
        updated = _first_item(resp)
        return summary(updated) if updated else self.get_event(event_id)

    def delete_event(self, event_id: str) -> dict:
        req = envelope("DeleteItemRequest", {
            "DeleteType": "MoveToDeletedItems",
            "SendMeetingCancellations": "SendToAllAndSaveCopy",
            "ItemIds": [item_id(event_id)],
        }, time_zone="UTC")
        self._o.action("DeleteItem", req, app="Calendar")
        return {"deleted": True, "id": event_id}

    def _change_key(self, event_id: str) -> str | None:
        shape = {"__type": t("ItemResponseShape"), "BaseShape": "IdOnly"}
        got = _first_item(self._o.action("GetItem", envelope(
            "GetItemRequest", {"ItemShape": shape, "ItemIds": [item_id(event_id)]}), app="Calendar"))
        return ((got or {}).get("ItemId") or {}).get("ChangeKey")


def _range_time(value: str) -> str:
    """GetCalendarView wants a naive local datetime (no zone suffix), interpreted
    in the request's TimeZoneContext — which we send as UTC. Normalise an ISO
    input (with or without a trailing Z/offset) to `YYYY-MM-DDTHH:MM:SS.000` in
    UTC. Falls back to the raw value if it can't be parsed."""
    try:
        d = dt.datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return value
    if d.tzinfo is not None:
        d = d.astimezone(dt.timezone.utc).replace(tzinfo=None)
    return d.strftime("%Y-%m-%dT%H:%M:%S.000")


def _field_name(uri: str) -> str:
    """The item field name an (enum) FieldURI sets. Enum FieldURIs are already
    the bare name (``Start``); tolerate a legacy ``calendar:Start`` too."""
    return uri.split(":", 1)[1] if ":" in uri else uri


def event_change(s: dict, change: str) -> dict:
    """A `calendar.event.<change>` plugin event from an OWA summary — identical
    shape to :func:`m365_mcp.calendar.event_change`."""
    from .util import dedupe_key, rfc3339

    title = s.get("subject") or "(no title)"
    lines = [f"Calendar event {change}: {title}", f"Start: {s.get('start')}", f"End: {s.get('end')}"]
    if s.get("location"):
        lines.append(f"Location: {s['location']}")
    if s.get("organizer"):
        lines.append(f"Organizer: {s['organizer']}")
    version = "" if change == "deleted" else (s.get("change_key") or "")
    return {
        "type": f"calendar.event.{change}",
        "dedupe_key": dedupe_key("cal:", f"{s.get('id')}:{change}:{version}"),
        "subject": f"Event {change}: {title}",
        "text": "\n".join(lines),
        "data": {"id": s.get("id"), "subject": title, "start": s.get("start"),
                 "end": s.get("end"), "location": s.get("location", ""),
                 "organizer": s.get("organizer", ""), "attendees": s.get("attendees") or [],
                 "change": change, "web_link": s.get("web_link")},
        "occurred_at": rfc3339(s.get("start") or ""),
    }
