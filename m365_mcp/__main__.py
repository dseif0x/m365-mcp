"""Entry point.

    python -m m365_mcp                 # run the MCP server (+ plugin if configured)
    python -m m365_mcp login           # one-time device-code sign-in, writes the token cache
    python -m m365_mcp login --browser # one-time browser (auth-code) sign-in, paste the URL back
    python -m m365_mcp whoami          # show the signed-in account (if any)
    python -m m365_mcp owa-capture     # OWA backend: capture a browser session (paste Copy-as-cURL)
    python -m m365_mcp owa-check       # OWA backend: verify the session (list mail folders)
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


def _owa_capture() -> int:
    """Capture an OWA browser session (Strategy A) for the OWA backend.

    In a browser signed in to https://outlook.office.com, open DevTools →
    Network, pick a request to /owa/service.svc, right-click → Copy → Copy as
    cURL, then paste it here (end with Ctrl-D). Or pass a file:
    `python -m m365_mcp owa-capture session.curl`."""
    from .config import Config
    from .owa_session import OwaCaptureError, capture_from_text

    cfg = Config.from_env(require_bearer=False)
    args = [a for a in sys.argv[2:] if not a.startswith("-")]
    if args:
        with open(args[0], encoding="utf-8") as f:
            text = f.read()
    else:
        print("Paste the 'Copy as cURL' of an /owa/service.svc request, then Ctrl-D:\n",
              file=sys.stderr)
        text = sys.stdin.read()
    try:
        session = capture_from_text(text, base=cfg.owa_base)
    except OwaCaptureError as e:
        print(f"capture failed: {e}", file=sys.stderr)
        return 1
    if not session.anchor_mailbox and cfg.owa_anchor_mailbox:
        session.anchor_mailbox = cfg.owa_anchor_mailbox
    session.save(cfg.owa_session_path)
    print(f"saved OWA session to {cfg.owa_session_path}: {session.redacted()}")
    if not session.anchor_mailbox:
        print("note: no X-AnchorMailbox captured; set OWA_ANCHOR_MAILBOX=<your smtp> "
              "if routing errors occur.", file=sys.stderr)
    return 0


def _owa_check() -> int:
    """Verify the captured OWA session against the live mailbox: bootstrap the
    canary and list mail folders. This is the end-to-end 'does it work' probe."""
    from .config import Config
    from .owa import OwaClient, OwaError
    from .owa_mail import OwaMailClient
    from .owa_session import OwaSession

    cfg = Config.from_env(require_bearer=False)
    try:
        session = OwaSession.load(cfg.owa_session_path)
    except (FileNotFoundError, ValueError) as e:
        print(f"no OWA session ({e}): run `python -m m365_mcp owa-capture` first", file=sys.stderr)
        return 1
    session.base = cfg.owa_base
    if cfg.owa_anchor_mailbox:
        session.anchor_mailbox = cfg.owa_anchor_mailbox
    owa = OwaClient(session)
    print(f"session: {session.redacted()}")
    print(f"bootstrapping {session.base}/owa/ ...")
    print(f"  {owa.bootstrap(force=True)}")
    try:
        folders = OwaMailClient(owa).list_folders()
    except OwaError as e:
        print(f"OWA FAILED: {e}", file=sys.stderr)
        print("(if ErrorSessionExpired/401: re-capture. If the body is HTML, the session "
              "cookies did not authenticate — copy a fresh service.svc request.)", file=sys.stderr)
        return 1
    print(f"OWA OK — {len(folders)} mail folders. service.svc reachable with this session.")
    for f in folders[:10]:
        print(f"  {f.get('name')}: {f.get('total')} items, {f.get('unread')} unread")
    return 0


def main() -> None:
    cmd = sys.argv[1] if len(sys.argv) > 1 else "serve"
    if cmd == "login":
        sys.exit(_login())
    if cmd == "whoami":
        sys.exit(_whoami())
    if cmd == "imap-check":
        sys.exit(_imap_check())
    if cmd == "owa-capture":
        sys.exit(_owa_capture())
    if cmd == "owa-check":
        sys.exit(_owa_check())
    if cmd in ("serve", "server"):
        from .server import main as serve
        serve()
        return
    print(f"unknown command {cmd!r}; use: serve | login | whoami | imap-check | "
          "owa-capture | owa-check", file=sys.stderr)
    sys.exit(2)


if __name__ == "__main__":
    main()
