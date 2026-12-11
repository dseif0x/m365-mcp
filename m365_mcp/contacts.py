"""Contacts over Microsoft Graph (/me/contacts).

The Graph counterpart to :mod:`owa_contacts`, returning the same summary dicts so
the ``contacts_*`` tools work the same under either backend."""
from __future__ import annotations

from typing import Any

from .graph import GraphClient

SELECT = "id,displayName,emailAddresses,companyName,jobTitle,mobilePhone,businessPhones,homePhones"


def summary(c: dict) -> dict:
    emails = [e.get("address", "") for e in (c.get("emailAddresses") or [])]
    phones = [p for p in [c.get("mobilePhone", "")]
              + list(c.get("businessPhones") or []) + list(c.get("homePhones") or []) if p]
    return {
        "id": c.get("id"),
        "display_name": c.get("displayName") or "",
        "emails": [e for e in emails if e],
        "company": c.get("companyName") or "",
        "job_title": c.get("jobTitle") or "",
        "phones": phones,
    }


class ContactsClient:
    def __init__(self, graph: GraphClient):
        self._g = graph

    def list_contacts(self, limit: int = 50) -> list[dict]:
        params: dict[str, Any] = {"$select": SELECT, "$top": min(max(limit, 1), 100),
                                  "$orderby": "displayName"}
        return [summary(c) for c in self._g.get_all("/me/contacts", params=params, max_items=limit)]

    def search_contacts(self, query: str, limit: int = 50) -> list[dict]:
        params: dict[str, Any] = {"$select": SELECT, "$top": min(max(limit, 1), 100),
                                  "$search": f'"{query}"'}
        return [summary(c) for c in self._g.get_all("/me/contacts", params=params, max_items=limit)]
