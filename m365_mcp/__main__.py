"""Entry point.

    python -m m365_mcp                 # run the MCP server (+ plugin if configured)
    python -m m365_mcp login           # one-time device-code sign-in, writes the token cache
    python -m m365_mcp login --browser # one-time browser (auth-code) sign-in, paste the URL back
    python -m m365_mcp whoami          # show the signed-in account (if any)
"""
from __future__ import annotations

import logging
import os
import sys


def _login() -> int:
    from .auth import AuthError, TokenProvider
    from .config import Config

    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    cfg = Config.from_env(require_bearer=False)
    auth = TokenProvider(cfg)
    browser = any(a in ("--browser", "--interactive", "--auth-code") for a in sys.argv[2:])
    print(f"Signing in to Microsoft 365 (tenant: {cfg.tenant}).")
    print(f"Scopes: {', '.join(cfg.scopes)}")
    print(f"Token cache: {cfg.token_cache_path}")
    print(f"Flow: {'browser (authorization code)' if browser else 'device code'}\n")
    try:
        auth.auth_code_login() if browser else auth.device_login()
    except AuthError as e:
        print(f"\nSign-in failed: {e}", file=sys.stderr)
        return 1
    print(f"\nSigned in as {auth.username()}. The token cache is saved; "
          "the server can now refresh tokens on its own.")
    return 0


def _whoami() -> int:
    from .auth import TokenProvider
    from .config import Config

    cfg = Config.from_env(require_bearer=False)
    auth = TokenProvider(cfg)
    if auth.signed_in():
        print(f"signed in as {auth.username()}")
        return 0
    print("not signed in: run `python -m m365_mcp login`")
    return 1


def _imap_check() -> int:
    """Probe whether IMAP-over-OAuth works for the signed-in account: get an
    Exchange access token and connect to Office 365 IMAP. Needs a sign-in with
    the Exchange scopes (M365_SCOPES=https://outlook.office.com/IMAP.AccessAsUser.All,...)."""
    import imaplib

    from .auth import AuthError, TokenProvider
    from .config import Config

    cfg = Config.from_env(require_bearer=False)
    auth = TokenProvider(cfg)
    if not auth.signed_in():
        print("not signed in: run `python -m m365_mcp login --browser` first", file=sys.stderr)
        return 1
    user = auth.username()
    host = os.environ.get("IMAP_HOST", "outlook.office365.com")
    try:
        token = auth.token(["https://outlook.office.com/IMAP.AccessAsUser.All"])
    except AuthError as e:
        print(f"could not get an Exchange token (scope not granted?): {e}", file=sys.stderr)
        return 1
    print(f"connecting to {host}:993 as {user} ...")
    try:
        M = imaplib.IMAP4_SSL(host, 993)
        auth_string = f"user={user}\x01auth=Bearer {token}\x01\x01"
        M.authenticate("XOAUTH2", lambda _: auth_string.encode())
        M.select("INBOX", readonly=True)
        typ, data = M.search(None, "ALL")
        M.logout()
    except Exception as e:  # noqa: BLE001 - report the IMAP failure plainly
        print(f"IMAP FAILED: {e}", file=sys.stderr)
        print("(if this is 'AUTHENTICATE failed', the tenant most likely disables IMAP.)", file=sys.stderr)
        return 1
    count = len(data[0].split()) if data and data[0] else 0
    print(f"IMAP OK — INBOX has {count} messages. IMAP-over-OAuth works for this account.")
    return 0


def main() -> None:
    cmd = sys.argv[1] if len(sys.argv) > 1 else "serve"
    if cmd == "login":
        sys.exit(_login())
    if cmd == "whoami":
        sys.exit(_whoami())
    if cmd == "imap-check":
        sys.exit(_imap_check())
    if cmd in ("serve", "server"):
        from .server import main as serve
        serve()
        return
    print(f"unknown command {cmd!r}; use: serve | login | whoami | imap-check", file=sys.stderr)
    sys.exit(2)


if __name__ == "__main__":
    main()
