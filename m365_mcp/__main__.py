"""Entry point.

    python -m m365_mcp                 # run the MCP server (+ plugin if configured)
    python -m m365_mcp login           # one-time device-code sign-in, writes the token cache
    python -m m365_mcp login --browser # one-time browser (auth-code) sign-in, paste the URL back
    python -m m365_mcp whoami          # show the signed-in account (if any)
"""
from __future__ import annotations

import logging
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


def main() -> None:
    cmd = sys.argv[1] if len(sys.argv) > 1 else "serve"
    if cmd == "login":
        sys.exit(_login())
    if cmd == "whoami":
        sys.exit(_whoami())
    if cmd in ("serve", "server"):
        from .server import main as serve
        serve()
        return
    print(f"unknown command {cmd!r}; use: serve | login | whoami", file=sys.stderr)
    sys.exit(2)


if __name__ == "__main__":
    main()
