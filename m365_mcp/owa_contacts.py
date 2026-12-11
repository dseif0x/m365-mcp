"""Contacts over the OWA ``service.svc`` gateway (EWS-JSON).

``FindItem`` on the ``contacts`` distinguished folder, with a KQL ``QueryString``
for search. Returns the same summary dicts as :class:`m365_mcp.contacts.ContactsClient`
(the Graph one), so the ``contacts_*`` tools are backend-agnostic.
"""
from __future__ import annotations

from .owa import OwaClient, distinguished_folder, envelope, prop, t

# OWA JSON FieldURIs are enum names, no "contacts:" prefix. (Contacts aren't in
# the reference capture, so these are best-effort; adjust if GetItem/FindItem on
# the Contacts folder returns an argument error for a specific field.)
CONTACT_PROPS = [
    "DisplayName", "EmailAddresses", "CompanyName", "JobTitle", "PhoneNumbers",
]
CONTACT_SHAPE = {
    "__type": t("ItemResponseShape"),
    "BaseShape": "IdOnly",
    "AdditionalProperties": [prop(p) for p in CONTACT_PROPS],
}


def _dict_entries(value) -> list[str]:
    """EWS dictionary fields (EmailAddresses, PhoneNumbers) come as
    ``{"Entries": [{"Key": .., "Value": ..}]}`` or a plain mapping; collect the
    non-empty values either way."""
    if not value:
        return []
    entries = value.get("Entries") if isinstance(value, dict) else None
    if entries is None and isinstance(value, dict):
        entries = [{"Value": v} for v in value.values()]
    out = []
    for e in entries or []:
        v = (e.get("Value") if isinstance(e, dict) else e) or ""
        v = v.strip()
        if v and v not in out:
            out.append(v)
    return out


def summary(c: dict) -> dict:
    iid = c.get("ItemId") or {}
    return {
        "id": iid.get("Id"),
        "change_key": iid.get("ChangeKey"),
        "display_name": c.get("DisplayName") or c.get("Subject") or "",
        "emails": _dict_entries(c.get("EmailAddresses")),
        "company": c.get("CompanyName") or "",
        "job_title": c.get("JobTitle") or "",
        "phones": _dict_entries(c.get("PhoneNumbers")),
    }


class OwaContactsClient:
    def __init__(self, owa: OwaClient):
        self._o = owa

    def list_contacts(self, limit: int = 50) -> list[dict]:
        return self._find(None, limit)

    def search_contacts(self, query: str, limit: int = 50) -> list[dict]:
        return self._find(query, limit)

    def _find(self, query: str | None, limit: int) -> list[dict]:
        limit = min(max(limit, 1), 100)
        body: dict = {
            "ItemShape": CONTACT_SHAPE,
            "ParentFolderIds": [distinguished_folder("contacts")],
            "Traversal": "Shallow",
            "Paging": {"__type": t("IndexedPageView"), "BasePoint": "Beginning",
                       "Offset": 0, "MaxEntriesReturned": limit},
            "SortOrder": [{"__type": t("SortResults"), "Order": "Ascending",
                           "Path": prop("contacts:DisplayName")}],
        }
        if query:
            body["QueryString"] = query  # plain string, as OWA serializes it
        resp = self._o.action("FindItem", envelope("FindItemRequest", body), app="People")
        msgs = OwaClient.response_messages(resp)
        items = (((msgs[0] if msgs else {}).get("RootFolder") or {}).get("Items")) or []
        return [summary(c) for c in items[:limit]]
