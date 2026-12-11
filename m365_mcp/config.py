"""Configuration from the environment. No secrets are hard-coded: the bearer
token comes from a Kubernetes Secret, and the Microsoft refresh token lives in
the token-cache file (M365_TOKEN_CACHE) on a volume, written by `login`."""
from __future__ import annotations

import os
from dataclasses import dataclass

# Microsoft Graph Command Line Tools: a public (no-secret) first-party client
# that supports the device-code flow and dynamic user consent for delegated
# Graph scopes. Borrowing it means no Entra app registration is needed. Change
# it with M365_CLIENT_ID if you do register your own app.
DEFAULT_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"

# Delegated scopes requested at login. offline_access (a refresh token) and the
# OpenID scopes are added by MSAL. These are all user-consentable: a normal user
# can approve them at sign-in, so nothing goes to a tenant admin.
DEFAULT_SCOPES = (
    "User.Read",
    "Mail.ReadWrite",
    "Mail.Send",
    "Calendars.ReadWrite",
    "Chat.ReadWrite",
)

# Teams *channel* scopes. ChannelMessage.Read.All almost always needs
# tenant-admin consent, and asking for it at sign-in shows an "admin approval
# required" page that can notify the admin. So channels are OFF by default; set
# M365_ENABLE_CHANNELS=true (or put "channels" in PLUGIN_EVENTS) to add these,
# only once your IT is fine with it.
CHANNEL_SCOPES = (
    "Channel.ReadBasic.All",
    "ChannelMessage.Read.All",
    "ChannelMessage.Send",
    "Team.ReadBasic.All",
)

GRAPH_BASE = "https://graph.microsoft.com/v1.0"

# OWA backend: reach outlook.office.com's own service.svc gateway instead of
# Graph. For tenants that block Graph/IMAP/EWS but still allow webmail. Auth is a
# captured browser session (see owa_session.py), not MSAL. Select with
# M365_BACKEND=owa.
OWA_BASE = "https://outlook.office.com"


@dataclass(frozen=True)
class Config:
    bearer_token: str = ""              # guards the MCP endpoint (server mode)
    client_id: str = DEFAULT_CLIENT_ID
    tenant: str = "organizations"       # work/school; "common" or a tenant id/domain also work
    token_cache_path: str = "/data/token_cache.json"
    scopes: tuple[str, ...] = DEFAULT_SCOPES
    enable_channels: bool = False
    # Which backend the mail/calendar/contacts tools use: "graph" (default) or
    # "owa" (outlook.office.com service.svc, captured-session auth).
    backend: str = "graph"
    # Empty = use the host from the captured session (the browser's own host,
    # e.g. outlook.cloud.microsoft for the new Outlook). Set OWA_BASE only to
    # force a different host than the capture came from.
    owa_base: str = ""
    owa_session_path: str = "/data/owa_session.json"
    owa_anchor_mailbox: str = ""        # X-AnchorMailbox; defaults to the captured one
    # Comma-separated list of MCP tools to disable, e.g. "mail_send".
    disabled_tools: tuple[str, ...] = ()
    host: str = "0.0.0.0"
    port: int = 8080

    # agents-operator plugin mode (plugin.py): active only when both the hub
    # URL and a plugin token are set; otherwise this is a plain MCP server.
    plugin_url: str = ""
    plugin_token: str = ""
    plugin_events: tuple[str, ...] = ("mail", "teams", "calendar")
    plugin_mail_folders: tuple[str, ...] = ("Inbox",)
    plugin_mail_poll_seconds: int = 60
    plugin_teams_poll_seconds: int = 60
    plugin_channels_poll_seconds: int = 120
    plugin_calendar_poll_seconds: int = 300
    # How far back the calendar watcher looks (days) for its view window.
    plugin_calendar_past_days: int = 1
    plugin_calendar_future_days: int = 60
    # The URL agent sessions reach this server's /mcp at (sent in the manifest).
    plugin_mcp_url: str = ""
    # The plugin's machine name and display title in the manifest. Override when
    # running more than one instance (e.g. one per Microsoft account), so each
    # registers distinctly and gets its own "Plugin: <title>" MCP account.
    plugin_name: str = "microsoft365"
    plugin_title: str = "Microsoft 365"

    @property
    def authority(self) -> str:
        return f"https://login.microsoftonline.com/{self.tenant}"

    @property
    def use_owa(self) -> bool:
        return self.backend.lower() == "owa"

    @property
    def plugin_enabled(self) -> bool:
        return bool(self.plugin_url and self.plugin_token)

    @property
    def channels_enabled(self) -> bool:
        return (self.enable_channels or "channels" in self.plugin_events
                or "teams-channels" in self.plugin_events)

    @staticmethod
    def from_env(*, require_bearer: bool = True) -> "Config":
        def csv(name: str, default: str = "") -> tuple[str, ...]:
            return tuple(t.strip() for t in os.environ.get(name, default).split(",") if t.strip())

        bearer = os.environ.get("MCP_BEARER_TOKEN", "").strip()
        if require_bearer and not bearer:
            raise SystemExit("missing required env var MCP_BEARER_TOKEN")

        events = tuple(e.lower() for e in csv("PLUGIN_EVENTS", "mail,teams,calendar"))
        enable_channels = (os.environ.get("M365_ENABLE_CHANNELS", "").strip().lower()
                           in ("1", "true", "yes") or "channels" in events
                           or "teams-channels" in events)
        # M365_SCOPES overrides entirely; otherwise the user-consentable base,
        # plus the channel scopes only when channels are enabled.
        override = csv("M365_SCOPES")
        scopes = override or (DEFAULT_SCOPES + (CHANNEL_SCOPES if enable_channels else ()))
        return Config(
            bearer_token=bearer,
            client_id=os.environ.get("M365_CLIENT_ID", "").strip() or DEFAULT_CLIENT_ID,
            tenant=os.environ.get("M365_TENANT", "").strip() or "organizations",
            token_cache_path=os.environ.get("M365_TOKEN_CACHE", "").strip() or "/data/token_cache.json",
            scopes=tuple(scopes),
            enable_channels=enable_channels,
            backend=os.environ.get("M365_BACKEND", "").strip().lower() or "graph",
            owa_base=os.environ.get("OWA_BASE", "").strip(),
            owa_session_path=os.environ.get("OWA_SESSION", "").strip() or "/data/owa_session.json",
            owa_anchor_mailbox=os.environ.get("OWA_ANCHOR_MAILBOX", "").strip(),
            disabled_tools=csv("M365_MCP_DISABLED_TOOLS"),
            host=os.environ.get("HOST", "0.0.0.0"),
            port=int(os.environ.get("PORT", "8080")),
            plugin_url=os.environ.get("AGENTS_OPERATOR_URL", "").strip(),
            plugin_token=os.environ.get("AGENTS_OPERATOR_PLUGIN_TOKEN", "").strip(),
            plugin_events=events,
            plugin_mail_folders=csv("PLUGIN_MAIL_FOLDERS", "Inbox") or ("Inbox",),
            plugin_mail_poll_seconds=int(os.environ.get("PLUGIN_MAIL_POLL_SECONDS", "60")),
            plugin_teams_poll_seconds=int(os.environ.get("PLUGIN_TEAMS_POLL_SECONDS", "60")),
            plugin_channels_poll_seconds=int(os.environ.get("PLUGIN_CHANNELS_POLL_SECONDS", "120")),
            plugin_calendar_poll_seconds=int(os.environ.get("PLUGIN_CALENDAR_POLL_SECONDS", "300")),
            plugin_calendar_past_days=int(os.environ.get("PLUGIN_CALENDAR_PAST_DAYS", "1")),
            plugin_calendar_future_days=int(os.environ.get("PLUGIN_CALENDAR_FUTURE_DAYS", "60")),
            plugin_mcp_url=os.environ.get("PLUGIN_MCP_URL", "").strip(),
            plugin_name=os.environ.get("M365_PLUGIN_NAME", "").strip() or "microsoft365",
            plugin_title=os.environ.get("M365_PLUGIN_TITLE", "").strip() or "Microsoft 365",
        )
