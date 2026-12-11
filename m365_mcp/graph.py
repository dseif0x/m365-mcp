"""A thin Microsoft Graph client over `requests` (a dependency of msal, so no
extra package): bearer auth from the TokenProvider, paging, delta queries and a
bounded retry on 429/5xx with the Retry-After header."""
from __future__ import annotations

import logging
import time
from typing import Any, Iterator

import requests

from .auth import TokenProvider
from .config import GRAPH_BASE

log = logging.getLogger("m365-mcp.graph")

MAX_RETRIES = 4


class GraphError(RuntimeError):
    """A Graph request failed. `status` is the HTTP status; `code` the Graph
    error code (e.g. "ErrorAccessDenied")."""

    def __init__(self, status: int, code: str, message: str):
        super().__init__(f"Graph {status} {code}: {message}")
        self.status = status
        self.code = code
        self.graph_message = message


class GraphClient:
    def __init__(self, auth: TokenProvider, base: str = GRAPH_BASE, timeout: float = 30):
        self._auth = auth
        self._base = base.rstrip("/")
        self._timeout = timeout
        self._session = requests.Session()

    def _url(self, path: str) -> str:
        if path.startswith("http"):
            return path
        return self._base + "/" + path.lstrip("/")

    def request(self, method: str, path: str, *, params: dict | None = None,
                json: Any = None, headers: dict | None = None) -> requests.Response:
        url = self._url(path)
        delay = 1.0
        for attempt in range(MAX_RETRIES + 1):
            h = {"Authorization": "Bearer " + self._auth.token(), "Accept": "application/json"}
            if headers:
                h.update(headers)
            resp = self._session.request(method, url, params=params, json=json,
                                         headers=h, timeout=self._timeout)
            if resp.status_code in (429, 503, 504) and attempt < MAX_RETRIES:
                wait = float(resp.headers.get("Retry-After", delay))
                log.warning("Graph %s %s -> %s, retrying in %.0fs", method, path, resp.status_code, wait)
                time.sleep(min(wait, 60))
                delay = min(delay * 2, 60)
                params = None  # the full URL already carries the query on a retry of a next/delta link
                continue
            if not resp.ok:
                raise _error(resp)
            return resp
        raise _error(resp)

    def get(self, path: str, *, params: dict | None = None) -> dict:
        return self.request("GET", path, params=params).json()

    def get_all(self, path: str, *, params: dict | None = None, max_items: int = 1000) -> list[dict]:
        """Follows @odata.nextLink, collecting up to max_items values."""
        out: list[dict] = []
        page = self.get(path, params=params)
        while True:
            out.extend(page.get("value", []))
            nxt = page.get("@odata.nextLink")
            if not nxt or len(out) >= max_items:
                break
            page = self.get(nxt)
        return out[:max_items]

    def delta(self, path: str, *, params: dict | None = None,
              max_items: int = 500) -> tuple[list[dict], str]:
        """Walks a delta query to its end. Returns (changed items, deltaLink).
        Pass the returned deltaLink as `path` next time (params=None) to get
        only what changed since."""
        out: list[dict] = []
        page = self.get(path, params=params)
        while True:
            out.extend(page.get("value", []))
            nxt = page.get("@odata.nextLink")
            delta_link = page.get("@odata.deltaLink")
            if delta_link or not nxt or len(out) >= max_items:
                return out[:max_items], delta_link or nxt or ""
            page = self.get(nxt)

    def post(self, path: str, json: Any = None, *, headers: dict | None = None) -> dict:
        resp = self.request("POST", path, json=json, headers=headers)
        if resp.status_code == 204 or not resp.content:
            return {}
        return resp.json()

    def patch(self, path: str, json: Any) -> dict:
        resp = self.request("PATCH", path, json=json)
        return resp.json() if resp.content else {}

    def delete(self, path: str) -> None:
        self.request("DELETE", path)

    def paged(self, path: str, *, params: dict | None = None) -> Iterator[dict]:
        page = self.get(path, params=params)
        while True:
            yield from page.get("value", [])
            nxt = page.get("@odata.nextLink")
            if not nxt:
                return
            page = self.get(nxt)


def _error(resp: requests.Response) -> GraphError:
    code, message = "", resp.text[:500]
    try:
        body = resp.json().get("error", {})
        code = body.get("code", "")
        message = body.get("message", message)
    except ValueError:
        pass
    return GraphError(resp.status_code, code, message)
