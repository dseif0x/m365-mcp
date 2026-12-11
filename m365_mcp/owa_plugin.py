"""agents-operator plugin mode for the OWA backend.

The Graph plugin (plugin.py) pushes mail/calendar events using Graph delta
queries; those don't exist on OWA. This module runs the equivalent watchers by
polling the OWA service.svc gateway, and emits the **same event shapes** via the
same PluginClient and manifest, so the hub and agents see no difference between
backends. Teams has no OWA surface, so only mail and calendar are supported.

Delivery is at least once: a watcher advances its cursor (the set of seen ids)
only after the hub accepts the events, and the dedupe_keys make a resend
harmless. Each watcher baselines on its first poll (emits nothing) so a restart
doesn't replay the existing mailbox."""
from __future__ import annotations

import datetime as dt
import logging
import threading
from typing import Any, Callable

from . import plugin as graph_plugin  # reuse manifest()
from .config import Config
from .owa import OwaClient, OwaError
from .owa_calendar import OwaCalendarClient, event_change
from .owa_mail import OwaMailClient, mail_event
from .owa_session import OwaSession
from .plugin_client import PluginClient

log = logging.getLogger("m365-mcp.owa-plugin")

Emit = Callable[[list[dict[str, Any]]], bool]


class _Watcher:
    name = "watcher"
    poll_seconds = 60
    initial_backoff = 15

    def __init__(self, cfg: Config, mail: OwaMailClient, cal: OwaCalendarClient,
                 emit: Emit, stop: threading.Event):
        self._cfg = cfg
        self._mail = mail
        self._cal = cal
        self._emit = emit
        self._stop = stop

    def poll(self) -> None:  # pragma: no cover - overridden
        raise NotImplementedError

    def run(self) -> None:
        backoff = self.initial_backoff
        while not self._stop.is_set():
            try:
                self.poll()
                backoff = self.initial_backoff
                self._stop.wait(self.poll_seconds)
            except OwaError as e:
                # A captured session can expire; keep the thread alive and retry.
                log.warning("%s: %s; retrying in %ds", self.name, e, backoff)
                self._stop.wait(backoff)
                backoff = min(backoff * 2, 300)
            except Exception as e:  # noqa: BLE001 - never let a watcher die
                log.warning("%s: %s; retrying in %ds", self.name, e, backoff)
                self._stop.wait(backoff)
                backoff = min(backoff * 2, 300)


class MailWatcher(_Watcher):
    """New mail per folder via FindConversation (newest first). First poll per
    folder baselines the currently-visible ids; later polls emit the new ones."""
    name = "owa mail watcher"

    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self.poll_seconds = self._cfg.plugin_mail_poll_seconds
        self._seen: dict[str, set[str]] = {}

    def poll(self) -> None:
        for folder in self._cfg.plugin_mail_folders:
            self._check(folder)

    def _check(self, folder: str) -> None:
        rows = self._mail.search(folder=folder, limit=25)
        ids = [r["id"] for r in rows if r.get("id")]
        if folder not in self._seen:
            self._seen[folder] = set(ids)
            log.info("owa mail watcher: baseline for %s (%d visible)", folder, len(ids))
            return
        seen = self._seen[folder]
        new = [r for r in rows if r.get("id") and r["id"] not in seen]
        events = []
        for r in reversed(new):  # oldest first, so delivery order is chronological
            body = None
            try:
                body = self._mail.get(r["id"]).get("body")
            except OwaError:
                pass  # fall back to the preview in the summary
            events.append(mail_event(r, folder, body))
        if events:
            log.info("owa mail watcher: %d new in %s", len(events), folder)
            if not self._emit(events):
                return  # keep the old seen set; re-detected next poll
        self._seen[folder] = seen | set(ids)


class CalendarWatcher(_Watcher):
    """Calendar changes by polling a CalendarView window. Tracks each event's
    change key to tell created from updated; an id that drops out is a deletion."""
    name = "owa calendar watcher"

    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self.poll_seconds = self._cfg.plugin_calendar_poll_seconds
        self._seen: dict[str, dict] = {}
        self._baselined = False

    def _window(self) -> tuple[str, str]:
        now = dt.datetime.now(dt.timezone.utc)
        fmt = "%Y-%m-%dT%H:%M:%SZ"
        return ((now - dt.timedelta(days=self._cfg.plugin_calendar_past_days)).strftime(fmt),
                (now + dt.timedelta(days=self._cfg.plugin_calendar_future_days)).strftime(fmt))

    def poll(self) -> None:
        start, end = self._window()
        rows = self._cal.list_events(start, end, limit=100)
        cur = {r["id"]: r for r in rows if r.get("id")}
        if not self._baselined:
            self._seen = cur
            self._baselined = True
            log.info("owa calendar watcher: baseline (%d events)", len(cur))
            return
        events = []
        for rid, r in cur.items():
            prev = self._seen.get(rid)
            if prev is None:
                events.append(event_change(r, "created"))
            elif prev.get("change_key") != r.get("change_key"):
                events.append(event_change(r, "updated"))
        for rid, prev in self._seen.items():
            if rid not in cur:
                events.append(event_change(prev, "deleted"))
        if events:
            log.info("owa calendar watcher: %d changes", len(events))
            if not self._emit(events):
                return  # keep the old seen map; re-detected next poll
        self._seen = cur


def start(cfg: Config, stop: threading.Event | None = None) -> PluginClient:
    """Register the plugin and start the OWA mail/calendar watchers."""
    unsupported = {"teams", "channels", "teams-channels"} & set(cfg.plugin_events)
    if unsupported:
        log.warning("OWA backend has no Teams surface; ignoring PLUGIN_EVENTS %s",
                    ", ".join(sorted(unsupported)))

    try:
        session = OwaSession.load(cfg.owa_session_path)
    except (FileNotFoundError, ValueError) as e:
        log.warning("OWA plugin: no session (%s); watchers will retry once captured", e)
        session = OwaSession()
    if cfg.owa_base:
        session.base = cfg.owa_base
    if cfg.owa_anchor_mailbox:
        session.anchor_mailbox = cfg.owa_anchor_mailbox
    owa = OwaClient(session)
    mail, cal = OwaMailClient(owa), OwaCalendarClient(owa)

    client = PluginClient(cfg.plugin_url, cfg.plugin_token)
    client.start(graph_plugin.manifest(cfg))

    stop = stop or threading.Event()
    watchers: list[_Watcher] = []
    if "mail" in cfg.plugin_events:
        watchers.append(MailWatcher(cfg, mail, cal, client.emit, stop))
    if "calendar" in cfg.plugin_events:
        watchers.append(CalendarWatcher(cfg, mail, cal, client.emit, stop))
    for w in watchers:
        threading.Thread(target=w.run, name=w.name.replace(" ", "-"), daemon=True).start()
    log.info("agents-operator plugin (OWA): %s, watchers: %s", cfg.plugin_url,
             ", ".join(w.name for w in watchers) or "none")
    return client
