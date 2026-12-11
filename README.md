# m365-mcp

A Microsoft 365 **MCP server** — Outlook mail, Teams chats and calendar (and,
when your tenant allows it, Teams channels) over the Microsoft Graph API — that
is also an **[agents-operator](https://github.com/dseif0x/agents-operator)
plugin**: it pushes new mail, new Teams messages and calendar changes to the hub
so routines can act on them. Without the plugin settings it is a plain MCP
server.

## Authentication: sign in once, no app registration

Microsoft turned off password login for mail and Graph, so this uses the
**device-code flow**: you open a URL, enter a code and sign in normally
(password, MFA, whatever your account asks). It borrows a Microsoft **public
first-party client** (Microsoft Graph Command Line Tools,
`14d82eec-204b-4c2f-b7e8-296a70dab67e`) that supports device code and
user consent, so **no Entra app registration or admin involvement is needed**.

The sign-in stores a **refresh token** in a cache file (`M365_TOKEN_CACHE`,
default `/data/token_cache.json`). The server reads it and refreshes access
tokens on its own — you don't sign in again unless the tenant forces it or the
token is revoked.

```
# one-time, interactively (locally or `kubectl exec -it` into the pod):
python -m m365_mcp login
# -> "To sign in, use a web browser to open https://microsoft.com/devicelogin
#     and enter the code ABCD-EFGH ..."
```

Only user-consentable scopes are requested by default: `User.Read`,
`Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`, `Chat.ReadWrite`.

### Teams channels (off by default)

Channel scopes (`ChannelMessage.Read.All`) almost always need **tenant-admin
consent**, and asking for them at sign-in shows an "admin approval required"
page that can notify your admin. So channels are **off by default**. Turn them
on only once IT is fine with it:

```
M365_ENABLE_CHANNELS=true        # (or put "channels" in PLUGIN_EVENTS)
```

The channel watcher also stops itself gracefully if Graph returns 403.

## OWA backend (outlook.office.com) — when Graph, IMAP, POP3 and EWS are all off

Some tenants disable every programmatic door (Graph app access, IMAP/SMTP, POP3,
EWS) but still let a human sign in to webmail. In that case the server can talk
to the same backend **Outlook on the web** uses: `outlook.office.com/owa/service.svc`,
an EWS-equivalent surface rendered as JSON. Select it with:

```
M365_BACKEND=owa
```

The **same** `mail_*`, `cal_*` and `contacts_*` tools then run over OWA instead
of Graph (Teams has no OWA surface, so those tools are hidden in this mode). This
is client emulation of one mailbox you are authorized to use: every call is the
signed-in user and returns only what that user already sees in OWA.

### Authentication: capture a browser session

OWA authenticates `service.svc` with a browser session (a bearer token for the
`outlook.office.com` audience, session cookies, and an anti-CSRF `X-OWA-CANARY`),
not with an app registration. So instead of minting a token, you **capture** one
real request the browser already made:

1. In a browser signed in to Outlook on the web — classic `outlook.office.com`
   **or** the new `outlook.cloud.microsoft` (same backend) — open DevTools →
   Network.
2. Do something that hits the backend (open the Inbox) and click a request to
   `/owa/service.svc`. Right-click → **Copy → Copy as cURL**, and save it to a file.
3. Pipe that file to the capturer, which extracts the token, cookies, canary and
   anchor mailbox and stores them (0600) at `OWA_SESSION` (default
   `/data/owa_session.json`):

```
# Pipe a file with NO tty (-i, not -it). The bearer token is multi-KB and a
# terminal paste into `exec -it` will truncate it — the capturer now rejects a
# truncated token with this same advice.
kubectl -n mcp exec -i deploy/m365-mcp-tu -- python -m m365_mcp owa-capture < request.curl
# verify it against the live mailbox (lists mail folders):
kubectl -n mcp exec -it deploy/m365-mcp-tu -- python -m m365_mcp owa-check
```

**Which host?** By default the backend talks to the **host your capture came
from** (so the session cookies apply) — for the new Outlook that is
`outlook.cloud.microsoft`, whose `service.svc` accepts a token whose audience is
`outlook.office.com` (the browser does exactly this; the client is bearer-only,
no `X-OWA-CANARY`). Set `OWA_BASE` only to force a different host. `owa-capture`
prints the decoded token `aud` for reference.

**Classic vs new Outlook actions.** The request shapes are taken from real
new-Outlook traffic: `RequestServerVersion` is `V2018_01_08` (override with
`OWA_REQUEST_VERSION`), FieldURIs are enum names (`Subject`, `FolderDisplayName`),
folders use `FindFolder`, and the message list uses `FindConversation` (what the
new client issues). Reading a message, send/reply, move and flag use
`GetItem`/`CreateItem`/`MoveItem`/`UpdateItem`; calendar and contacts use
`FindItem` on their folders. Run `owa-check` to confirm against the live mailbox.

Tokens last ~1 hour and cookies longer; when the session expires a tool returns a
clear "re-capture" error and you re-run `owa-capture`. (This is Strategy A — the
most faithful and Conditional-Access-friendly, at the cost of periodic re-capture.
A durable device-code/MSAL token for the `outlook.office.com` audience is the
other option; see `docs` / the design notes.)

> The exact EWS-JSON `__type` strings and field URIs the OWA client sends follow
> the documented EWS schema and observed OWA traffic, but a tenant's build can
> differ. Each operation is built in one place (`owa_mail.py`, `owa_calendar.py`,
> `owa_contacts.py`); `owa-check` is the quick way to confirm against the real
> mailbox and adjust if needed.

## Running

```
MCP_BEARER_TOKEN=<long-random>  python -m m365_mcp        # MCP server at :8080/mcp
```

Requests need `Authorization: Bearer <MCP_BEARER_TOKEN>`; `/healthz` is open.

### Environment

| Variable | Default | Meaning |
| --- | --- | --- |
| `MCP_BEARER_TOKEN` | — (required to serve) | guards the MCP endpoint |
| `M365_TENANT` | `organizations` | `organizations`, `common`, or a tenant id/domain |
| `M365_CLIENT_ID` | Graph CLI public client | your own app id, if you register one |
| `M365_TOKEN_CACHE` | `/data/token_cache.json` | where the refresh token is stored |
| `M365_SCOPES` | the base scopes | overrides the scope list entirely |
| `M365_ENABLE_CHANNELS` | `false` | add Teams-channel scopes, watcher and tools |
| `M365_MCP_DISABLED_TOOLS` | — | comma list of tools to hide, e.g. `mail_send` |
| `M365_BACKEND` | `graph` | `graph` or `owa` (outlook.office.com `service.svc`) |
| `OWA_SESSION` | `/data/owa_session.json` | captured OWA session file (OWA backend) |
| `OWA_ANCHOR_MAILBOX` | — | `X-AnchorMailbox` SMTP, if not captured (OWA backend) |
| `OWA_BASE` | captured host | force a `service.svc` host (else the capture's own host) |
| `OWA_REQUEST_VERSION` | `V2018_01_08` | EWS `RequestServerVersion` string (OWA backend) |

### MCP tools

Mail: `mail_list_folders`, `mail_search`, `mail_get`, `mail_send`, `mail_reply`,
`mail_move`, `mail_mark_read`. Calendar: `cal_list_events`, `cal_get_event`,
`cal_create_event`, `cal_update_event`, `cal_delete_event`. Contacts:
`contacts_list`, `contacts_search`. Teams (Graph backend only):
`teams_list_chats`, `teams_list_messages`, `teams_send_message` (and, with
channels on, `teams_list_teams`, `teams_list_channels`,
`teams_list_channel_messages`, `teams_send_channel_message`). `m365_whoami`
reports the signed-in account and the active backend.

The mail, calendar and contacts tools are identical across backends; set
`M365_BACKEND=owa` to serve them over OWA (see below). Teams is Graph-only.

## Plugin mode (agents-operator)

Set both and the server also registers as the plugin `microsoft365` and pushes
events:

| Variable | Meaning |
| --- | --- |
| `AGENTS_OPERATOR_URL` | the hub's base URL, e.g. `http://agents-operator.agents-operator.svc` |
| `AGENTS_OPERATOR_PLUGIN_TOKEN` | the plugin token (from the hub) |
| `PLUGIN_MCP_URL` | the URL agent sessions reach this server's `/mcp` at (announced so the hub keeps an MCP account "Plugin: Microsoft 365") |
| `PLUGIN_EVENTS` | `mail,teams,calendar` (add `channels` to include channel messages) |
| `PLUGIN_MAIL_FOLDERS` | `Inbox` |
| `PLUGIN_*_POLL_SECONDS` | poll intervals for mail (60), teams (60), channels (120), calendar (300) |

Event types: `mail.received`, `teams.message`, `calendar.event.created|updated|deleted`,
`teams.channel.message`. Delivery is at least once with stable `dedupe_key`s;
watchers start from "now", so a restart doesn't replay old items. See the
[plugin contract](https://github.com/dseif0x/agents-operator/blob/main/docs/PLUGINS.md).

## Deployment

Reference manifests are in `deploy/`. In a GitOps repo the image is pinned by
digest, the Secret is a SealedSecret, and `/data` is a small PersistentVolume so
the token cache survives restarts. Sign in once with
`kubectl -n <ns> exec -it deploy/m365-mcp -- python -m m365_mcp login`.

## Security

- Microsoft credentials never reach the server: only a refresh token, obtained
  by your own interactive sign-in, lives in the cache file.
- The MCP endpoint is guarded by the bearer token; keep it in a Secret.
- Event content from mail and messages is untrusted; the hub wraps it as quoted
  data for agents.
