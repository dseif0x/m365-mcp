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


def _owa_capture() -> int:
    """Capture an OWA browser session (Strategy A) for the OWA backend.

    In a browser signed in to Outlook on the web (classic outlook.office.com or
    the new outlook.cloud.microsoft — same backend), open DevTools → Network,
    pick a request to /owa/service.svc, right-click → Copy → Copy as cURL.

    The token is large, so DON'T paste it into an interactive shell (it gets
    chopped). Save it to a file and pipe it with no tty:
        kubectl -n mcp exec -i deploy/<name> -- python -m m365_mcp owa-capture < request.curl
    Reading from a terminal (Ctrl-D) or a file argument also works for small inputs."""
    from .config import Config
    from .owa_session import OwaCaptureError, capture_from_text

    cfg = Config.from_env(require_bearer=False)
    args = [a for a in sys.argv[2:] if not a.startswith("-")]
    if args:
        with open(args[0], encoding="utf-8") as f:
            text = f.read()
    else:
        if sys.stdin.isatty():
            print("Paste the 'Copy as cURL' of an /owa/service.svc request, then Ctrl-D.\n"
                  "(Large tokens get truncated in a terminal — prefer `exec -i ... < file`.)\n",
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
    print(f"saved OWA session to {cfg.owa_session_path}:")
    import json as _json
    print(_json.dumps(session.redacted(), indent=2))
    _note_token_vs_base(session, cfg.owa_base or session.base)
    if not session.anchor_mailbox:
        print("note: no X-AnchorMailbox captured; set OWA_ANCHOR_MAILBOX=<your smtp> "
              "if routing errors occur.", file=sys.stderr)
    return 0


def _note_token_vs_base(session, base: str) -> None:
    """Informational: the token audience and the service.svc host often differ
    on the new Outlook (aud = outlook.office.com, host = outlook.cloud.microsoft),
    and that is fine — the browser does exactly that. We just report it so a
    genuine mismatch (e.g. a Graph-audience token) is visible."""
    aud = (session.token_claims() or {}).get("aud", "")
    if aud and base and aud.rstrip("/") != base.rstrip("/"):
        print(f"note: token audience {aud!r} differs from the service.svc host {base!r}. "
              "That is normal for the new Outlook and works. (A Graph-audience token, "
              "however, would be rejected — it must be an outlook.office.com token.)",
              file=sys.stderr)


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
    if cfg.owa_base:
        session.base = cfg.owa_base  # else keep the captured host
    if cfg.owa_anchor_mailbox:
        session.anchor_mailbox = cfg.owa_anchor_mailbox
    owa = OwaClient(session)
    import json as _json
    print("session:")
    print(_json.dumps(session.redacted(), indent=2))
    _note_token_vs_base(session, session.base)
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
    if cmd == "owa-capture":
        sys.exit(_owa_capture())
    if cmd == "owa-check":
        sys.exit(_owa_check())
    if cmd in ("serve", "server"):
        from .server import main as serve
        serve()
        return
    print(f"unknown command {cmd!r}; use: serve | login | whoami | "
          "owa-capture | owa-check", file=sys.stderr)
    sys.exit(2)


if __name__ == "__main__":
    main()
