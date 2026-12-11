import os
from contextlib import contextmanager

from m365_mcp.config import CHANNEL_SCOPES, DEFAULT_SCOPES, Config


@contextmanager
def env(**kw):
    old = {k: os.environ.get(k) for k in kw}
    try:
        for k, v in kw.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v
        yield
    finally:
        for k, v in old.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v


def test_default_scopes_have_no_channel_scopes():
    with env(MCP_BEARER_TOKEN="x", M365_ENABLE_CHANNELS=None, PLUGIN_EVENTS=None, M365_SCOPES=None):
        cfg = Config.from_env()
    assert set(cfg.scopes) == set(DEFAULT_SCOPES)
    assert not cfg.channels_enabled
    for s in CHANNEL_SCOPES:
        assert s not in cfg.scopes


def test_channels_flag_adds_channel_scopes():
    with env(MCP_BEARER_TOKEN="x", M365_ENABLE_CHANNELS="true", PLUGIN_EVENTS=None, M365_SCOPES=None):
        cfg = Config.from_env()
    assert cfg.channels_enabled
    for s in CHANNEL_SCOPES:
        assert s in cfg.scopes


def test_channels_in_plugin_events_enables_them():
    with env(MCP_BEARER_TOKEN="x", PLUGIN_EVENTS="mail,calendar,channels", M365_ENABLE_CHANNELS=None, M365_SCOPES=None):
        cfg = Config.from_env()
    assert cfg.channels_enabled
    assert "ChannelMessage.Read.All" in cfg.scopes


def test_explicit_scopes_override():
    with env(MCP_BEARER_TOKEN="x", M365_SCOPES="Mail.Read, Calendars.Read", M365_ENABLE_CHANNELS="true"):
        cfg = Config.from_env()
    assert cfg.scopes == ("Mail.Read", "Calendars.Read")


def test_bearer_required_for_server_not_for_login():
    with env(MCP_BEARER_TOKEN=None):
        try:
            Config.from_env()
            assert False, "expected SystemExit"
        except SystemExit:
            pass
        cfg = Config.from_env(require_bearer=False)
        assert cfg.bearer_token == ""


def test_authority_and_plugin_toggle():
    with env(MCP_BEARER_TOKEN="x", M365_TENANT="contoso.onmicrosoft.com",
             AGENTS_OPERATOR_URL="http://hub", AGENTS_OPERATOR_PLUGIN_TOKEN="tok"):
        cfg = Config.from_env()
    assert cfg.authority == "https://login.microsoftonline.com/contoso.onmicrosoft.com"
    assert cfg.plugin_enabled
