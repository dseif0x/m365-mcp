"""The OWA transport: drive ``outlook.office.com``'s own ``service.svc`` gateway.

This is the reverse-engineered core. OWA is a single-page app; every action it
takes (list a folder, open a message, send mail, add an event) is:

    POST https://outlook.office.com/owa/service.svc?action=<Action>&app=<App>

with a JSON body. Those actions are Exchange Web Services (EWS) operations
rendered as JSON instead of SOAP/XML — ``FindItem``, ``GetItem``, ``CreateItem``,
``UpdateItem``, ``MoveItem``, ``FindFolder``, ``GetCalendarView``, ``FindPeople``
and friends — so EWS request/response *shapes* carry over; only the transport
and encoding differ.

What the server enforces beyond a valid session (see :mod:`owa_session`):

* **Canary.** The ``X-OWA-CANARY`` cookie value must be echoed in an
  ``X-OWA-CANARY`` *header* on every POST. Mismatch/absence → 440/401.
* **Anchor mailbox.** ``X-AnchorMailbox: <smtp>`` routes to the right backend.
* **XHR marker.** ``X-Requested-With: XMLHttpRequest`` and a duplicated
  ``Action`` header, which the browser always sends.

The exact ``__type`` strings and property URIs below follow the documented EWS
schema and observed OWA traffic, but — as the design doc stresses — a tenant's
build can differ. Each operation's shape is built in one small place
(:mod:`owa_mail` / :mod:`owa_calendar` / :mod:`owa_contacts`) so a live capture
can correct it with a one-line change. Use ``python -m m365_mcp owa-check`` to
confirm against the real mailbox.
"""
from __future__ import annotations

import logging
import os
import time
from typing import Any

import requests

from .owa_session import OwaSession

log = logging.getLogger("m365-mcp.owa")

MAX_RETRIES = 3
# The request schema version OWA negotiates. The new Outlook (outlook.cloud.
# microsoft) uses the date-based string "V2018_01_08" — captured from real
# traffic; the classic "Exchange2013_SP1" is rejected by that build. Override
# with OWA_REQUEST_VERSION if a tenant needs a different one.
REQUEST_SERVER_VERSION = os.environ.get("OWA_REQUEST_VERSION", "").strip() or "V2018_01_08"


class OwaError(RuntimeError):
    """An OWA/`service.svc` call failed. ``status`` is HTTP; ``code`` is the EWS
    ``ResponseCode`` (e.g. ``ErrorItemNotFound``) when the body carried one."""

    def __init__(self, status: int, code: str, message: str):
        super().__init__(f"OWA {status} {code}: {message}")
        self.status = status
        self.code = code
        self.owa_message = message


class OwaAuthExpired(OwaError):
    """The captured session no longer authenticates (token/cookies expired or
    the canary was rejected and could not be refreshed). Re-capture with
    ``python -m m365_mcp owa-capture``."""


# --------------------------------------------------------------------------
# EWS-JSON envelope helpers (shared by the feature clients)
# --------------------------------------------------------------------------

def t(name: str) -> str:
    """An EWS-JSON ``__type`` tag, e.g. ``t('FindItemRequest')`` ->
    ``'FindItemRequest:#Exchange'``."""
    return f"{name}:#Exchange"


def header(time_zone: str = "UTC") -> dict:
    """The ``Header`` block OWA sends on every request."""
    return {
        "__type": t("JsonRequestHeaders"),
        "RequestServerVersion": REQUEST_SERVER_VERSION,
        "TimeZoneContext": {
            "__type": t("TimeZoneContext"),
            "TimeZoneDefinition": {"__type": t("TimeZoneDefinitionType"), "Id": time_zone},
        },
    }


def envelope(request_type: str, body: dict, *, time_zone: str = "UTC",
             include_body_type: bool = True) -> dict:
    """Wrap an EWS request body in the ``{Header, Body}`` envelope with its outer
    ``__type`` (e.g. ``FindItemRequest`` -> ``FindItemJsonRequest:#Exchange``).

    Most requests also tag ``Body`` with ``<name>Request:#Exchange``; a few that
    OWA sends (FindConversation) omit the inner ``__type`` — pass
    ``include_body_type=False`` for those, matching the captured traffic."""
    outer = t(f"{request_type[:-7]}JsonRequest" if request_type.endswith("Request")
              else request_type)
    inner = {"__type": t(request_type), **body} if include_body_type else dict(body)
    return {"__type": outer, "Header": header(time_zone), "Body": inner}


def distinguished_folder(name: str) -> dict:
    """A well-known folder id (``inbox``, ``sentitems``, ``calendar``,
    ``contacts``, ``msgfolderroot`` ...)."""
    return {"__type": t("DistinguishedFolderId"), "Id": name.lower()}


def folder_id(fid: str) -> dict:
    """A folder reference: a distinguished name if well-known, else a FolderId."""
    well_known = {
        "inbox", "sentitems", "drafts", "deleteditems", "junkemail", "outbox",
        "archive", "calendar", "contacts", "tasks", "notes", "msgfolderroot",
        "root", "searchfolders", "recoverableitemsroot",
    }
    if fid.lower() in well_known:
        return distinguished_folder(fid)
    return {"__type": t("FolderId"), "Id": fid}


def item_id(iid: str, change_key: str | None = None) -> dict:
    out = {"__type": t("ItemId"), "Id": iid}
    if change_key:
        out["ChangeKey"] = change_key
    return out


def prop(field_uri: str) -> dict:
    """An ``AdditionalProperties`` entry for an unindexed field URI, e.g.
    ``"item:Subject"`` or ``"message:IsRead"``."""
    return {"__type": t("PropertyUri"), "FieldURI": field_uri}


# --------------------------------------------------------------------------
# Transport
# --------------------------------------------------------------------------

class OwaClient:
    """Thin client over ``requests`` that reproduces OWA's own calls. Feature
    clients (:mod:`owa_mail` etc.) call :meth:`action` with an EWS-JSON body."""

    def __init__(self, session: OwaSession, *, timeout: float = 30):
        self._s = session
        self._base = session.base.rstrip("/")
        self._timeout = timeout
        self._http = requests.Session()
        for name, val in session.cookies.items():
            self._http.cookies.set(name, val)
        self._booted = False

    # ---- headers -------------------------------------------------------
    def _headers(self, action: str) -> dict[str, str]:
        h = {
            "Accept": "application/json; charset=utf-8",
            "Content-Type": "application/json; charset=utf-8",
            "X-Requested-With": "XMLHttpRequest",
            "User-Agent": self._s.user_agent,
            "Action": action,
            "Origin": self._base,
            "Referer": self._base + "/owa/",
        }
        if self._s.canary:
            h["X-OWA-CANARY"] = self._s.canary.strip()
        if self._s.bearer:
            # A JWT carries no whitespace; strip any so a stray paste artifact
            # cannot make requests reject the header (InvalidHeader).
            h["Authorization"] = "Bearer " + "".join(self._s.bearer.split())
        if self._s.anchor_mailbox:
            h["X-AnchorMailbox"] = self._s.anchor_mailbox.strip()
            h["X-OWA-ActionName"] = action
        return h

    # ---- bootstrap -----------------------------------------------------
    def bootstrap(self, *, force: bool = False) -> dict:
        """Hit ``/owa/`` once so the server (re)issues the ``X-OWA-CANARY`` cookie
        and session cookies, and adopt a fresh canary if we got one. Best-effort:
        if it fails but we already captured a canary, we keep going on that.
        Returns a small dict of what we learned (never secrets)."""
        if self._booted and not force:
            return {"booted": True}
        learned: dict[str, Any] = {}
        try:
            auth = {"Authorization": "Bearer " + "".join(self._s.bearer.split())} if self._s.bearer else {}
            resp = self._http.get(
                self._base + "/owa/",
                headers={"User-Agent": self._s.user_agent, **auth},
                timeout=self._timeout, allow_redirects=True,
            )
            fresh = self._http.cookies.get("X-OWA-CANARY")
            if fresh:
                self._s.canary = fresh
                learned["canary_refreshed"] = True
            learned["status"] = resp.status_code
        except requests.RequestException as e:
            log.warning("OWA bootstrap could not reach /owa/ (%s); using captured canary", e)
            learned["bootstrap_error"] = str(e)
        self._booted = True
        return learned

    # ---- the one call every feature uses -------------------------------
    def action(self, name: str, request: dict, *, app: str = "Mail") -> dict:
        """POST an EWS-JSON ``request`` to ``service.svc?action=<name>`` and return
        the parsed ``Body``. Re-bootstraps once on a canary/401 rejection; retries
        on 429/5xx. Raises :class:`OwaError` / :class:`OwaAuthExpired`."""
        self.bootstrap()
        url = self._base + "/owa/service.svc"
        params = {"action": name, "app": app}
        delay, reauthed = 1.0, False

        for attempt in range(MAX_RETRIES + 1):
            resp = self._http.post(url, params=params, json=request,
                                   headers=self._headers(name), timeout=self._timeout)

            # Canary/auth rejection: refresh the canary once, then retry.
            if resp.status_code in (440, 401, 403) and not reauthed:
                reauthed = True
                self.bootstrap(force=True)
                continue
            if resp.status_code in (440, 401):
                raise OwaAuthExpired(resp.status_code, "ErrorSessionExpired",
                                     "captured OWA session expired — re-run owa-capture")
            if resp.status_code in (429, 503, 504) and attempt < MAX_RETRIES:
                wait = float(resp.headers.get("Retry-After", delay))
                log.warning("OWA %s -> %s, retrying in %.0fs", name, resp.status_code, wait)
                time.sleep(min(wait, 30))
                delay = min(delay * 2, 30)
                continue
            if not resp.ok:
                raise _http_error(resp)

            body = _json_body(resp)
            _raise_for_ews(body, resp.status_code)
            return body

        raise _http_error(resp)

    # ---- response navigation (EWS wraps everything deeply) -------------
    @staticmethod
    def response_messages(body: dict) -> list[dict]:
        """The ``ResponseMessages.Items`` list every EWS response carries, one
        entry per requested id/operation."""
        return (((body.get("Body") or {}).get("ResponseMessages") or {}).get("Items")) or []


def _json_body(resp: requests.Response) -> dict:
    try:
        data = resp.json()
    except ValueError:
        raise OwaError(resp.status_code, "ErrorNonJson",
                       (resp.text or "")[:300] or "empty/non-JSON response") from None
    return data if isinstance(data, dict) else {"Body": data}


def _raise_for_ews(body: dict, status: int) -> None:
    """EWS reports per-operation failure in the body with HTTP 200. Surface the
    first error as an :class:`OwaError`. Covers both the classic
    ``ResponseMessages.Items[]`` shape and the flatter ``Body``-level
    ResponseCode that FindConversation and a few others use."""
    candidates = list(OwaClient.response_messages(body))
    top = body.get("Body") or {}
    if "ResponseCode" in top or "ResponseClass" in top:
        candidates.append(top)
    for msg in candidates:
        rc = msg.get("ResponseCode") or ""
        cls = msg.get("ResponseClass") or ""
        if cls == "Error" or (rc and rc != "NoError"):
            text = msg.get("MessageText") or msg.get("FaultMessage") or rc or "EWS error"
            if rc in ("ErrorInvalidServerVersion", "ErrorAccessDenied",
                      "ErrorSessionExpired", "ErrorTokenExpired"):
                raise OwaAuthExpired(status, rc, text)
            raise OwaError(status, rc or "ErrorEws", text)


def _http_error(resp: requests.Response) -> OwaError:
    code, message = "", (resp.text or "")[:500]
    try:
        body = resp.json()
        fault = body.get("Body", body) if isinstance(body, dict) else {}
        code = fault.get("ResponseCode", "") or fault.get("FaultCode", "")
        message = fault.get("MessageText") or fault.get("Message") or message
    except ValueError:
        pass
    return OwaError(resp.status_code, code or "ErrorHttp", message or resp.reason)
