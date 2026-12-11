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

### MCP tools

Mail: `mail_list_folders`, `mail_search`, `mail_get`, `mail_send`, `mail_reply`,
`mail_move`, `mail_mark_read`. Calendar: `cal_list_events`, `cal_get_event`,
`cal_create_event`, `cal_update_event`, `cal_delete_event`. Teams:
`teams_list_chats`, `teams_list_messages`, `teams_send_message` (and, with
channels on, `teams_list_teams`, `teams_list_channels`,
`teams_list_channel_messages`, `teams_send_channel_message`). `m365_whoami`
reports the signed-in account.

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
