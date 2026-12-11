"""Client for the agents-operator plugin contract (version 1), see
https://github.com/dseif0x/agents-operator/blob/main/docs/PLUGINS.md

Standard library only and nothing specific to the service a plugin watches, so
the file can be copied unchanged into another plugin:

    client = PluginClient(os.environ["AGENTS_OPERATOR_URL"], os.environ["AGENTS_OPERATOR_PLUGIN_TOKEN"])
    client.start(manifest)            # PUT the manifest now and every 10 minutes (heartbeat)
    if client.emit({"type": "mail.received", "dedupe_key": "mail:<id>", "subject": "..."}):
        ...                           # settled: move the cursor past these events

Delivery is at least once: network errors and 5xx answers are retried with a
backoff; a 4xx is final (logged, not retried). emit() tells the caller whether
the events are settled, so it can keep its cursor and resend later otherwise;
the dedupe_key makes resending harmless.
"""
from __future__ import annotations

import http.client
import json
import logging
import threading
import urllib.error
import urllib.request
from typing import Any

log = logging.getLogger("agents-operator-plugin")

HEARTBEAT_SECONDS = 600   # the hub shows a plugin as offline after 30 minutes without a manifest
MAX_BATCH = 100           # events per POST /api/v1/plugin/events
MAX_SUBJECT = 200         # characters
MAX_TEXT = 64 * 1024      # bytes (UTF-8)


class PluginError(Exception):
    """A request the hub answered with a 4xx: final, retrying won't help."""

    def __init__(self, status: int, body: str):
        super().__init__(f"HTTP {status}: {body}")
        self.status = status
        self.body = body


class PluginClient:
    def __init__(self, url: str, token: str, *, timeout: float = 15, retries: int = 5,
                 backoff: float = 1.0, max_backoff: float = 60.0):
        """url: the hub's base URL (AGENTS_OPERATOR_URL); token: the plugin
        token (AGENTS_OPERATOR_PLUGIN_TOKEN). A failing request is tried
        `retries` more times, waiting backoff, 2*backoff, ... (at most
        max_backoff) in between."""
        self.url = url.rstrip("/")
        self._token = token
        self._timeout = timeout
        self._retries = retries
        self._backoff = backoff
        self._max_backoff = max_backoff
        self._manifest: dict[str, Any] | None = None
        self._stop = threading.Event()
        self._heartbeat: threading.Thread | None = None

    # ---- contract ------------------------------------------------------
    def register(self, manifest: dict[str, Any]) -> dict[str, Any] | None:
        """PUT /api/v1/plugin/manifest. Returns the hub's answer ({"id",
        "name", "owner"}), or None when it couldn't be delivered (logged)."""
        self._manifest = manifest
        try:
            out = self._request("PUT", "/api/v1/plugin/manifest", manifest)
        except PluginError as e:
            log.error("plugin manifest rejected (check the manifest and the token): %s", e)
            return None
        except OSError as e:
            log.warning("plugin manifest not delivered, will retry with the next heartbeat: %s", e)
            return None
        log.info("plugin registered: %s", out)
        return out

    def start(self, manifest: dict[str, Any], interval: float = HEARTBEAT_SECONDS) -> None:
        """Registers the manifest and keeps re-sending it every `interval`
        seconds (the heartbeat) from a daemon thread. Returns at once; the
        first registration happens in the thread, so a hub that is down
        doesn't hold up the caller."""
        self._manifest = manifest
        if self._heartbeat is not None:
            return

        def beat():
            while not self._stop.is_set():
                if self._manifest is not None:
                    self.register(self._manifest)
                self._stop.wait(interval)

        self._heartbeat = threading.Thread(target=beat, name="plugin-heartbeat", daemon=True)
        self._heartbeat.start()

    def stop(self) -> None:
        """Ends the heartbeat (and cuts short any retry wait)."""
        self._stop.set()
        if self._heartbeat is not None:
            self._heartbeat.join(timeout=5)
            self._heartbeat = None

    def emit(self, events: dict[str, Any] | list[dict[str, Any]]) -> bool:
        """POST /api/v1/plugin/events, in batches of up to 100. Each event
        needs "type" and "dedupe_key"; "subject"/"text" longer than the hub
        takes are cut. True: the hub has them (accepted or duplicates) or
        refused them for good (4xx, logged), so the caller can move on.
        False: not delivered (network or 5xx after the retries); keep them
        and emit again later."""
        if isinstance(events, dict):
            events = [events]
        batch = [_fit(e) for e in events]
        for i in range(0, len(batch), MAX_BATCH):
            chunk = batch[i:i + MAX_BATCH]
            try:
                out = self._request("POST", "/api/v1/plugin/events", {"events": chunk})
            except PluginError as e:
                log.error("plugin events rejected (%d events, types %s): %s", len(chunk),
                          ",".join(sorted({c["type"] for c in chunk})), e)
                continue
            except OSError as e:
                log.warning("plugin events not delivered (%d events): %s", len(batch) - i, e)
                return False
            log.info("plugin events sent: %d (accepted %s, duplicates %s)", len(chunk),
                     out.get("accepted"), out.get("duplicates"))
        return True

    def self_check(self) -> dict[str, Any]:
        """GET /api/v1/plugin/self: {"id", "name", "owner", "routines"}.
        Raises PluginError (4xx) or OSError (not reachable)."""
        return self._request("GET", "/api/v1/plugin/self", None)

    # ---- HTTP ----------------------------------------------------------
    def _request(self, method: str, path: str, body: Any) -> dict[str, Any]:
        """One request with retries on network errors and 5xx. Raises
        PluginError on a 4xx, OSError when the retries are used up."""
        data = None if body is None else json.dumps(body).encode()
        delay = self._backoff
        attempt = 0
        while True:
            req = urllib.request.Request(self.url + path, data=data, method=method, headers={
                "Authorization": f"Bearer {self._token}",
                "Content-Type": "application/json",
                "Accept": "application/json",
            })
            try:
                with urllib.request.urlopen(req, timeout=self._timeout) as resp:
                    raw = resp.read()
                try:
                    out = json.loads(raw) if raw.strip() else {}
                except ValueError:
                    out = {}  # delivered all the same
                return out if isinstance(out, dict) else {}
            except urllib.error.HTTPError as e:
                text = e.read().decode("utf-8", "replace")[:500]
                if 400 <= e.code < 500:
                    raise PluginError(e.code, text) from None
                err: OSError = OSError(f"{method} {path}: HTTP {e.code}: {text}")
            except (OSError, http.client.HTTPException) as e:  # URLError, timeouts, resets
                err = OSError(f"{method} {path}: {e}")
            if attempt >= self._retries or self._stop.is_set():
                raise err
            attempt += 1
            log.debug("plugin request failed (attempt %d), retrying in %.1fs: %s", attempt, delay, err)
            if self._stop.wait(delay):
                raise err
            delay = min(delay * 2, self._max_backoff)


def _fit(event: dict[str, Any]) -> dict[str, Any]:
    """A copy of the event with subject and text cut to the hub's limits."""
    if not event.get("type") or not event.get("dedupe_key"):
        raise ValueError("an event needs a type and a dedupe_key")
    out = dict(event)
    if isinstance(out.get("subject"), str) and len(out["subject"]) > MAX_SUBJECT:
        out["subject"] = out["subject"][:MAX_SUBJECT - 1] + "…"
    if isinstance(out.get("text"), str) and len(out["text"].encode()) > MAX_TEXT:
        out["text"] = out["text"].encode()[:MAX_TEXT - 3].decode("utf-8", "ignore") + "…"
    return out
