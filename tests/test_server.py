"""The MCP server builds, and channel tools appear only when channels are on.
A fake TokenProvider avoids any network or real sign-in."""
from m365_mcp.config import Config
from m365_mcp.server import build


class FakeAuth:
    def __init__(self, signed_in=True):
        self._in = signed_in

    def signed_in(self):
        return self._in

    def username(self):
        return "me@contoso.com" if self._in else ""

    def token(self, scopes=None):
        return "fake-token"


def _tools(mcp):
    import asyncio
    return asyncio.get_event_loop().run_until_complete(mcp.list_tools())


def _tool_names(mcp):
    return {t.name for t in _tools(mcp)}


def test_tool_schemas_expose_real_params_not_args_kwargs():
    """Regression: the _guard wrapper must keep each tool's real signature
    (functools.wraps), or FastMCP exposes meaningless args/kwargs and every call
    fails with 'unexpected keyword argument args'."""
    tools = {t.name: t for t in _tools(build(Config(), auth=FakeAuth()))}
    props = tools["mail_search"].inputSchema.get("properties", {})
    assert "folder" in props and "limit" in props
    assert "args" not in props and "kwargs" not in props
    # a no-arg tool should expose no params (not args/kwargs either)
    assert "args" not in tools["m365_whoami"].inputSchema.get("properties", {})


def test_channel_tools_hidden_by_default():
    mcp = build(Config(), auth=FakeAuth())
    names = _tool_names(mcp)
    assert "mail_send" in names and "teams_send_message" in names and "cal_create_event" in names
    assert "teams_list_channels" not in names


def test_channel_tools_present_when_enabled():
    mcp = build(Config(enable_channels=True), auth=FakeAuth())
    names = _tool_names(mcp)
    assert "teams_list_channels" in names and "teams_send_channel_message" in names


def test_disabled_tools_are_dropped():
    mcp = build(Config(disabled_tools=("mail_send",)), auth=FakeAuth())
    assert "mail_send" not in _tool_names(mcp)
