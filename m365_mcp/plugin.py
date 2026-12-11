"""agents-operator plugin mode: with AGENTS_OPERATOR_URL and
AGENTS_OPERATOR_PLUGIN_TOKEN set, m365-mcp also pushes events to the hub - new
mail, new Teams chat messages, calendar changes and (when enabled) new Teams
channel messages - next to the MCP server, which stays as it is. Each watcher
runs in a daemon thread and never takes the server down: a failure is logged and
retried with a backoff.

Delivery is at least once: a watcher only advances its cursor (a Graph delta
link, or the last-seen timestamp per chat) once the hub has the events, and the
dedupe_keys make a resend harmless. The watchers start from "now" (a baseline
poll that emits nothing), so a restart doesn't replay old items."""
from __future__ import annotations

import datetime as dt
import logging
import threading
from typing import Any, Callable

from . import __version__
from .auth import AuthError, TokenProvider
from .calendar import event_change
from .config import Config
from .graph import GraphClient, GraphError
from .mail import SUMMARY_SELECT, event_from_message
from .plugin_client import PluginClient
from .teams import chat_message_event, channel_message_event, message_summary

log = logging.getLogger("m365-mcp.plugin")

Emit = Callable[[list[dict[str, Any]]], bool]
MAIL_DELTA_SELECT = SUMMARY_SELECT + ",body,isDraft"


# ---- Manifest -----------------------------------------------------------
def _mail_example() -> dict[str, Any]:
    return {"type": "mail.received", "dedupe_key": "mail:<AAMk...@example.com>",
            "subject": "Invoice 2026-12", "text": "From: Shop <shop@contoso.com>\n...",
            "data": {"folder": "Inbox", "id": "AAMk...", "from": "Shop <shop@contoso.com>",
                     "subject": "Invoice 2026-12", "has_attachments": True}}


def _teams_example() -> dict[str, Any]:
    return {"type": "teams.message", "dedupe_key": "teams:<chatid>:<msgid>",
            "subject": "Alex Weber in Project X", "text": "From: Alex Weber\nChat: Project X\n\nCan you review the PR?",
            "data": {"chat_id": "19:...", "chat_name": "Project X", "chat_type": "group",
                     "from": "Alex Weber"}}


def _calendar_example(change: str) -> dict[str, Any]:
    return {"type": f"calendar.event.{change}", "dedupe_key": f"cal:<id>:{change}:<changeKey>",
            "subject": f"Event {change}: Standup",
            "text": f"Calendar event {change}: Standup\nStart: 2026-12-14T09:00:00Z\nEnd: 2026-12-14T09:15:00Z",
            "data": {"id": "AAMk...", "subject": "Standup", "start": "2026-12-14T09:00:00Z",
                     "change": change}}


def _channel_example() -> dict[str, Any]:
    return {"type": "teams.channel.message", "dedupe_key": "teamschan:<channelid>:<msgid>",
            "subject": "Alex Weber in Engineering / General",
            "text": "From: Alex Weber\nTeam: Engineering\nChannel: General\n\nDeploy is out.",
            "data": {"team_name": "Engineering", "channel_name": "General", "from": "Alex Weber"}}


def manifest(cfg: Config) -> dict[str, Any]:
    events: list[dict[str, Any]] = []
    if "mail" in cfg.plugin_events:
        events.append({"type": "mail.received", "title": "New mail",
                       "description": "A new message arrived in a watched folder ("
                       + ", ".join(cfg.plugin_mail_folders) + ")", "example": _mail_example()})
    if "teams" in cfg.plugin_events:
        events.append({"type": "teams.message", "title": "New Teams message",
                       "description": "A new message in a Teams 1:1 or group chat",
                       "example": _teams_example()})
    if "calendar" in cfg.plugin_events:
        for change, title, desc in (
            ("created", "Calendar event created", "An event was added to the calendar"),
            ("updated", "Calendar event updated", "An event changed (time, title, place, ...)"),
            ("deleted", "Calendar event deleted", "An event was removed or cancelled"),
        ):
            events.append({"type": f"calendar.event.{change}", "title": title,
                           "description": desc, "example": _calendar_example(change)})
    if cfg.channels_enabled:
        events.append({"type": "teams.channel.message", "title": "New channel message",
                       "description": "A new message in a Teams team channel",
                       "example": _channel_example()})
    out: dict[str, Any] = {
        "name": cfg.plugin_name,
        "title": cfg.plugin_title,
        "description": "Outlook mail, Teams chats and calendar of a Microsoft 365 account",
        "version": __version__,
        "events": events,
    }
    if cfg.plugin_mcp_url:
        out["mcp"] = {"url": cfg.plugin_mcp_url}
        if cfg.bearer_token:
            out["mcp"]["token"] = cfg.bearer_token
    return out


def _me_id(graph: GraphClient) -> str:
    try:
        return graph.get("/me", params={"$select": "id"}).get("id", "")
    except (GraphError, AuthError) as e:
        log.warning("could not read the account id (self-messages won't be filtered): %s", e)
        return ""


class _BaseWatcher:
    """Common run loop: a backoff-reconnecting thread that calls poll()."""
    name = "watcher"
    poll_seconds = 60
    initial_backoff = 15

    def __init__(self, cfg: Config, graph: GraphClient, emit: Emit, me_id: str = "",
                 stop: threading.Event | None = None):
        self._cfg = cfg
        self._g = graph
        self._emit = emit
        self._me = me_id
        self._stop = stop or threading.Event()

    def _ensure_me(self) -> None:
        """Resolve the account id lazily: at startup nobody may be signed in
        yet, so it couldn't be read then."""
        if not self._me:
            self._me = _me_id(self._g)

    def poll(self) -> None:  # pragma: no cover - overridden
        raise NotImplementedError

    def run(self) -> None:
        backoff = self.initial_backoff
        while not self._stop.is_set():
            try:
                self.poll()
                backoff = self.initial_backoff
                self._stop.wait(self.poll_seconds)
            except AuthError as e:
                log.warning("%s: not signed in (%s); waiting", self.name, e)
                self._stop.wait(max(self.poll_seconds, 60))
            except Exception as e:  # noqa: BLE001 - never let a watcher die
                log.warning("%s: %s; retrying in %ds", self.name, e, backoff)
                self._stop.wait(backoff)
                backoff = min(backoff * 2, 300)

    def _by_me(self, msg: dict) -> bool:
        uid = ((msg.get("from") or {}).get("user") or {}).get("id") or ""
        return bool(self._me) and uid == self._me


class MailWatcher(_BaseWatcher):
    """New mail per folder via a Graph delta query. The first poll per folder
    only records the delta link (baseline); later polls emit new messages."""
    name = "mail watcher"

    def __init__(self, *args, **kw):
        super().__init__(*args, **kw)
        self.poll_seconds = self._cfg.plugin_mail_poll_seconds
        self._delta: dict[str, str] = {}

    def poll(self) -> None:
        for folder in self._cfg.plugin_mail_folders:
            self._check(folder)

    def _check(self, folder: str) -> None:
        link = self._delta.get(folder)
        if link:
            items, new_link = self._g.delta(link)
        else:
            items, new_link = self._g.delta(f"/me/mailFolders/{folder}/messages/delta",
                                            params={"$select": MAIL_DELTA_SELECT})
            self._delta[folder] = new_link
            log.info("mail watcher: baseline for %s (%d existing)", folder, len(items))
            return
        events = [event_from_message(m, folder) for m in items
                  if not m.get("@removed") and not m.get("isDraft") and m.get("receivedDateTime")]
        if events:
            log.info("mail watcher: %d new in %s", len(events), folder)
            if not self._emit(events):
                return  # keep the old delta link: resent next poll
        self._delta[folder] = new_link


class CalendarWatcher(_BaseWatcher):
    """Calendar changes via calendarView delta. Tracks which event ids it has
    seen to tell created from updated; @removed is a deletion."""
    name = "calendar watcher"

    def __init__(self, *args, **kw):
        super().__init__(*args, **kw)
        self.poll_seconds = self._cfg.plugin_calendar_poll_seconds
        self._delta = ""
        self._seen: set[str] = set()

    def _window(self) -> dict[str, str]:
        now = dt.datetime.now(dt.timezone.utc)
        start = now - dt.timedelta(days=self._cfg.plugin_calendar_past_days)
        end = now + dt.timedelta(days=self._cfg.plugin_calendar_future_days)
        fmt = "%Y-%m-%dT%H:%M:%SZ"
        return {"startDateTime": start.strftime(fmt), "endDateTime": end.strftime(fmt)}

    def poll(self) -> None:
        if self._delta:
            items, new_link = self._g.delta(self._delta)
        else:
            items, new_link = self._g.delta("/me/calendarView/delta", params=self._window())
            self._seen = {e.get("id") for e in items if e.get("id")}
            self._delta = new_link
            log.info("calendar watcher: baseline (%d events)", len(self._seen))
            return
        events = []
        for e in items:
            eid = e.get("id")
            if not eid:
                continue
            if e.get("@removed"):
                if eid in self._seen:
                    events.append(event_change(e, "deleted"))
                    self._seen.discard(eid)
                continue
            change = "updated" if eid in self._seen else "created"
            self._seen.add(eid)
            events.append(event_change(e, change))
        if events:
            log.info("calendar watcher: %d changes", len(events))
            if not self._emit(events):
                return
        self._delta = new_link


class TeamsChatWatcher(_BaseWatcher):
    """New messages in Teams 1:1 and group chats, from each chat's
    lastMessagePreview. The first poll records the current last-message times
    (baseline)."""
    name = "teams chat watcher"

    def __init__(self, *args, **kw):
        super().__init__(*args, **kw)
        self.poll_seconds = self._cfg.plugin_teams_poll_seconds
        self._last: dict[str, str] = {}
        self._baseline_done = False

    def poll(self) -> None:
        self._ensure_me()
        chats = self._g.get_all("/me/chats", params={"$expand": "lastMessagePreview", "$top": 50},
                                max_items=200)
        events = []
        for chat in chats:
            prev = chat.get("lastMessagePreview") or {}
            mid, created = prev.get("id"), prev.get("createdDateTime")
            cid = chat.get("id")
            if not mid or not created or not cid:
                continue
            if self._last.get(cid) == mid:
                continue
            is_new = self._baseline_done and self._last.get(cid) != mid
            self._last[cid] = mid
            if not is_new:
                continue
            if self._by_me(prev):
                continue
            s = message_summary(prev)
            if not s["text"].strip():
                continue  # system message (join/leave, call), no body
            events.append(chat_message_event(chat, prev))
        if not self._baseline_done:
            self._baseline_done = True
            log.info("teams chat watcher: baseline (%d chats)", len(self._last))
            return
        if events:
            log.info("teams chat watcher: %d new messages", len(events))
            self._emit(events)


class ChannelWatcher(_BaseWatcher):
    """New messages in team channels via per-channel delta. Needs channel
    scopes (admin consent); on 403 it logs once and stops."""
    name = "teams channel watcher"

    def __init__(self, *args, **kw):
        super().__init__(*args, **kw)
        self.poll_seconds = self._cfg.plugin_channels_poll_seconds
        self._delta: dict[str, str] = {}      # channel id -> delta link
        self._teams: list[dict] = []
        self._channels: dict[str, list[dict]] = {}
        self._denied = False

    def poll(self) -> None:
        if self._denied:
            return
        self._ensure_me()
        try:
            if not self._teams:
                self._teams = self._g.get_all("/me/joinedTeams", params={"$select": "id,displayName"})
                for t in self._teams:
                    self._channels[t["id"]] = self._g.get_all(
                        f"/teams/{t['id']}/channels", params={"$select": "id,displayName"})
            for t in self._teams:
                team = {"id": t["id"], "name": t.get("displayName")}
                for c in self._channels.get(t["id"], []):
                    self._check(team, {"id": c["id"], "name": c.get("displayName")})
        except GraphError as e:
            if e.status == 403:
                self._denied = True
                log.warning("teams channel watcher: access denied (%s). Channel scopes most likely "
                            "need admin consent; disable channels or get them approved.", e.code)
                return
            raise

    def _check(self, team: dict, channel: dict) -> None:
        key = channel["id"]
        link = self._delta.get(key)
        if link:
            items, new_link = self._g.delta(link)
        else:
            items, new_link = self._g.delta(
                f"/teams/{team['id']}/channels/{channel['id']}/messages/delta")
            self._delta[key] = new_link
            return
        events = []
        for m in items:
            if m.get("@removed") or m.get("messageType", "message") != "message":
                continue
            if not (m.get("body") or {}).get("content"):
                continue
            if self._by_me(m):
                continue
            events.append(channel_message_event(team, channel, m))
        if events:
            log.info("teams channel watcher: %d new in %s/%s", len(events),
                     team.get("name"), channel.get("name"))
            if not self._emit(events):
                return
        self._delta[key] = new_link


# ---- Wiring -------------------------------------------------------------
def start(cfg: Config, auth: TokenProvider) -> PluginClient:
    known = {"mail", "teams", "calendar", "channels", "teams-channels"}
    unknown = set(cfg.plugin_events) - known
    if unknown:
        log.warning("PLUGIN_EVENTS: ignoring unknown %s (known: %s)",
                    ", ".join(sorted(unknown)), ", ".join(sorted(known)))

    graph = GraphClient(auth)
    client = PluginClient(cfg.plugin_url, cfg.plugin_token)
    client.start(manifest(cfg))

    watchers: list[_BaseWatcher] = []
    if "mail" in cfg.plugin_events:
        watchers.append(MailWatcher(cfg, graph, client.emit))
    if "teams" in cfg.plugin_events:
        watchers.append(TeamsChatWatcher(cfg, graph, client.emit))
    if "calendar" in cfg.plugin_events:
        watchers.append(CalendarWatcher(cfg, graph, client.emit))
    if cfg.channels_enabled:
        watchers.append(ChannelWatcher(cfg, graph, client.emit))

    for w in watchers:
        threading.Thread(target=w.run, name=w.name.replace(" ", "-"), daemon=True).start()
    log.info("agents-operator plugin: %s, events: %s", cfg.plugin_url,
             ", ".join(e["type"] for e in manifest(cfg)["events"]) or "none")
    return client
