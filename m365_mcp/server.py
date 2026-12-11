"""Microsoft 365 MCP server: Outlook mail, Teams chats and calendar (and, when
enabled, Teams channels) over Streamable HTTP, guarded by a static bearer token.

Auth is delegated: a one-time `python -m m365_mcp login` stores a refresh token
in the cache file; the server refreshes access tokens silently. See auth.py."""
from __future__ import annotations

import logging

import uvicorn
from mcp.server.fastmcp import FastMCP
from starlette.middleware.base import BaseHTTPMiddleware
from starlette.requests import Request
from starlette.responses import JSONResponse, PlainTextResponse

from .auth import AuthError, TokenProvider
from .calendar import CalendarClient
from .config import Config
from .graph import GraphClient, GraphError
from .mail import MailClient
from .teams import TeamsClient

log = logging.getLogger("m365-mcp")


class BearerAuth(BaseHTTPMiddleware):
    """Rejects any request without `Authorization: Bearer <token>`, except the
    unauthenticated health check."""

    def __init__(self, app, token: str):
        super().__init__(app)
        self._expected = f"Bearer {token}"

    async def dispatch(self, request: Request, call_next):
        if request.url.path == "/healthz":
            return await call_next(request)
        if request.headers.get("authorization", "") != self._expected:
            return JSONResponse({"error": "unauthorized"}, status_code=401)
        return await call_next(request)


def _guard(fn):
    """Turns auth/Graph failures into clean MCP tool errors instead of stack
    traces, so the agent sees a readable message."""
    def wrapped(*args, **kwargs):
        try:
            return fn(*args, **kwargs)
        except AuthError as e:
            raise RuntimeError(f"not signed in to Microsoft 365: {e}") from None
        except GraphError as e:
            raise RuntimeError(str(e)) from None
    wrapped.__name__ = fn.__name__
    wrapped.__doc__ = fn.__doc__
    return wrapped


def build(cfg: Config, auth: TokenProvider | None = None) -> FastMCP:
    mcp = FastMCP("microsoft365", host=cfg.host, port=cfg.port)
    auth = auth or TokenProvider(cfg)
    graph = GraphClient(auth)
    mail = MailClient(graph)
    cal = CalendarClient(graph)
    teams = TeamsClient(graph)
    enabled = lambda name: name not in cfg.disabled_tools  # noqa: E731

    def tool(fn):
        if enabled(fn.__name__):
            mcp.tool()(_guard(fn))
        return fn

    # ---- account --------------------------------------------------------
    @tool
    def m365_whoami() -> dict:
        """Read-only: the signed-in Microsoft 365 account (or whether a one-time
        sign-in is still needed)."""
        return {"signed_in": auth.signed_in(), "username": auth.username(),
                "channels_enabled": cfg.channels_enabled}

    # ---- mail -----------------------------------------------------------
    @tool
    def mail_list_folders() -> list[dict]:
        """List mail folders (name, id, total and unread counts)."""
        return mail.list_folders()

    @tool
    def mail_search(folder: str = "Inbox", unread: bool = False, from_: str | None = None,
                    subject: str | None = None, query: str | None = None, limit: int = 20) -> list[dict]:
        """Search a mail folder (well-known names like Inbox, SentItems, or a
        folder id). Returns summaries (id, subject, from, received, preview).
        `query` is a free-text search (can't combine with the other filters);
        otherwise `unread`, `from_` and `subject` combine with AND."""
        return mail.search(folder=folder, unread=unread, from_=from_, subject=subject,
                           query=query, limit=limit)

    @tool
    def mail_get(message_id: str, mark_read: bool = False) -> dict:
        """Fetch a full message by id: headers, body text, attachment list."""
        return mail.get(message_id, mark_read=mark_read)

    @tool
    def mail_send(to: list[str], subject: str, body: str, cc: list[str] | None = None,
                  html: bool = False) -> dict:
        """Send a mail from the account (a copy is saved to Sent Items).
        `body` is plain text unless `html` is true."""
        return mail.send(to, subject, body, cc=cc, html=html)

    @tool
    def mail_reply(message_id: str, body: str, reply_all: bool = False) -> dict:
        """Reply to a message by id (reply_all includes everyone)."""
        return mail.reply(message_id, body, reply_all=reply_all)

    @tool
    def mail_move(message_id: str, folder: str) -> dict:
        """Move a message to another folder (a well-known name or folder id)."""
        return mail.move(message_id, folder)

    @tool
    def mail_mark_read(message_id: str, read: bool = True) -> dict:
        """Mark a message read (or unread with read=false)."""
        return mail.set_read(message_id, read=read)

    # ---- calendar -------------------------------------------------------
    @tool
    def cal_list_events(start: str, end: str, limit: int = 50) -> list[dict]:
        """List calendar events between `start` and `end` (ISO-8601, e.g.
        2026-12-14T00:00:00Z)."""
        return cal.list_events(start, end, limit=limit)

    @tool
    def cal_get_event(event_id: str) -> dict:
        """Read one event by id, with its body."""
        return cal.get_event(event_id)

    @tool
    def cal_create_event(subject: str, start: str, end: str | None = None, all_day: bool = False,
                         location: str = "", body: str = "", attendees: list[str] | None = None,
                         time_zone: str = "UTC") -> dict:
        """Create an event. `start`/`end` are ISO-8601 local date-times read in
        `time_zone` (e.g. "W. Europe Standard Time" or "UTC"); omit `end` for
        +1h. `attendees` are email addresses (Outlook sends the invitations)."""
        return cal.create_event(subject, start, end=end, all_day=all_day, location=location,
                               body=body, attendees=attendees, time_zone=time_zone)

    @tool
    def cal_update_event(event_id: str, subject: str | None = None, start: str | None = None,
                         end: str | None = None, location: str | None = None,
                         body: str | None = None, time_zone: str = "UTC") -> dict:
        """Change an event in place by id; only the fields you pass change, so
        attendees and everything else stay. Pass both `start` and `end` to move
        it (changing one does not move the other)."""
        return cal.update_event(event_id, subject=subject, start=start, end=end,
                               location=location, body=body, time_zone=time_zone)

    @tool
    def cal_delete_event(event_id: str) -> dict:
        """Delete (cancel) an event by id."""
        return cal.delete_event(event_id)

    # ---- Teams chats ----------------------------------------------------
    @tool
    def teams_list_chats(limit: int = 20) -> list[dict]:
        """List recent Teams chats (id, name, type, last message preview)."""
        return teams.list_chats(limit=limit)

    @tool
    def teams_list_messages(chat_id: str, limit: int = 20) -> list[dict]:
        """List recent messages in a chat (newest first)."""
        return teams.list_messages(chat_id, limit=limit)

    @tool
    def teams_send_message(chat_id: str, text: str, html: bool = False) -> dict:
        """Send a message to a Teams chat by id."""
        return teams.send_message(chat_id, text, html=html)

    # ---- Teams channels (only when enabled) -----------------------------
    if cfg.channels_enabled:
        @tool
        def teams_list_teams() -> list[dict]:
            """List the teams you are a member of (id, name)."""
            return teams.list_teams()

        @tool
        def teams_list_channels(team_id: str) -> list[dict]:
            """List the channels of a team by id."""
            return teams.list_channels(team_id)

        @tool
        def teams_list_channel_messages(team_id: str, channel_id: str, limit: int = 20) -> list[dict]:
            """List recent messages in a team channel."""
            return teams.list_channel_messages(team_id, channel_id, limit=limit)

        @tool
        def teams_send_channel_message(team_id: str, channel_id: str, text: str, html: bool = False) -> dict:
            """Post a message to a team channel."""
            return teams.send_channel_message(team_id, channel_id, text, html=html)

    mcp._m365_auth = auth
    return mcp


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s %(message)s")
    cfg = Config.from_env()
    auth = TokenProvider(cfg)
    if not auth.signed_in():
        log.warning("not signed in yet: run `kubectl exec ... -- python -m m365_mcp login` once. "
                    "The server will start and keep checking the token cache.")

    mcp = build(cfg, auth=auth)
    app = mcp.streamable_http_app()
    app.add_middleware(BearerAuth, token=cfg.bearer_token)

    async def healthz(_req: Request):
        return PlainTextResponse("ok")

    app.add_route("/healthz", healthz, methods=["GET"])

    if cfg.plugin_enabled:
        from . import plugin
        plugin.start(cfg, auth)
    elif cfg.plugin_url or cfg.plugin_token:
        log.warning("plugin mode off: needs both AGENTS_OPERATOR_URL and AGENTS_OPERATOR_PLUGIN_TOKEN")

    log.info("m365-mcp listening on %s:%s (mcp at /mcp); channels %s",
             cfg.host, cfg.port, "on" if cfg.channels_enabled else "off")
    uvicorn.run(app, host=cfg.host, port=cfg.port, log_level="info")


if __name__ == "__main__":
    main()
