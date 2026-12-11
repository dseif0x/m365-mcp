"""Strategy A session capture for the OWA backend.

OWA (Outlook on the web) authenticates its own `service.svc` calls with a
browser session: a bearer token whose audience is ``https://outlook.office.com``
*plus* the session cookies, and an anti-CSRF value (``X-OWA-CANARY``) that the
server sets as a cookie and expects echoed back as a header. There is no app
registration and no Graph involved — the request is the signed-in user.

Because the tenant we target only lets a real browser reach ``outlook.office.com``,
we do not try to mint a token ourselves. Instead we *capture* one genuine OWA
request the browser already made and reuse its credentials. The easiest, most
reliable capture is **Copy as cURL**:

1. Sign in to https://outlook.office.com in a normal browser.
2. Open DevTools → Network, click any request to ``/owa/service.svc`` (listing a
   folder triggers one), right-click → Copy → **Copy as cURL**.
3. Paste it into ``python -m m365_mcp owa-capture`` (or point ``OWA_SESSION`` at a
   file written by it).

:class:`OwaSession` holds what we lifted (bearer, cookie jar, canary, anchor
mailbox, user-agent). It is credential material: stored 0600, never logged.

Tokens live ~1 hour; cookies longer. When they expire the client raises a clear
"re-capture" error — that is the known cost of Strategy A (see the design doc).
"""
from __future__ import annotations

import json
import os
import re
import time
from dataclasses import asdict, dataclass, field

# A current-ish desktop Chrome UA. Some OWA paths sniff the UA; sending the same
# one the capture came from is best, so a captured UA overrides this default.
DEFAULT_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)


class OwaCaptureError(ValueError):
    """A pasted cURL/header block did not contain a usable OWA session."""


@dataclass
class OwaSession:
    """Captured OWA browser credentials. ``cookies`` is name->value; ``canary``
    is the X-OWA-CANARY value (also present in ``cookies`` as ``X-OWA-CANARY``).
    ``anchor_mailbox`` routes the request to the right backend mailbox."""

    cookies: dict[str, str] = field(default_factory=dict)
    bearer: str = ""
    canary: str = ""
    anchor_mailbox: str = ""
    user_agent: str = DEFAULT_USER_AGENT
    base: str = "https://outlook.office.com"
    captured_at: float = 0.0

    # ---- derive / validate --------------------------------------------
    def __post_init__(self) -> None:
        # The canary is the single most important bit; fall back to the cookie.
        if not self.canary:
            self.canary = self.cookies.get("X-OWA-CANARY", "")
        elif "X-OWA-CANARY" not in self.cookies and self.canary:
            self.cookies["X-OWA-CANARY"] = self.canary
        if not self.user_agent:
            self.user_agent = DEFAULT_USER_AGENT

    @property
    def usable(self) -> bool:
        """We can at least try: a cookie jar with a canary, or a bearer token.
        A real OWA session has both, but classic OWA works on cookies alone."""
        return bool(self.canary or self.bearer or self.cookies)

    @property
    def age_seconds(self) -> float:
        return time.time() - self.captured_at if self.captured_at else float("inf")

    # ---- persistence (0600, never world-readable) ---------------------
    def save(self, path: str) -> None:
        tmp = f"{path}.tmp"
        os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(asdict(self), f, indent=2)
        os.chmod(tmp, 0o600)
        os.replace(tmp, path)  # atomic: the server never reads a half-written file

    @staticmethod
    def load(path: str) -> "OwaSession":
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        known = {k: data[k] for k in data if k in OwaSession.__dataclass_fields__}
        return OwaSession(**known)

    def redacted(self) -> dict:
        """A safe-to-log view: lengths and presence, never the secrets."""
        return {
            "has_bearer": bool(self.bearer),
            "has_canary": bool(self.canary),
            "cookie_count": len(self.cookies),
            "anchor_mailbox": self.anchor_mailbox,
            "age_seconds": round(self.age_seconds) if self.captured_at else None,
        }


# --------------------------------------------------------------------------
# Capture parsers
# --------------------------------------------------------------------------

def _cookies_from_header(value: str) -> dict[str, str]:
    """Split a ``Cookie:`` header value into a name->value dict. Cookie values
    can contain ``=`` (base64, JWTs), so split each pair on the first ``=`` only."""
    out: dict[str, str] = {}
    for part in value.split(";"):
        part = part.strip()
        if not part or "=" not in part:
            continue
        name, val = part.split("=", 1)
        out[name.strip()] = val.strip()
    return out


# -H 'name: value'  /  --header "name: value"  /  -H name:value  (tolerant)
_HEADER_RE = re.compile(
    r"""(?:-H|--header)\s+(?P<q>['"])(?P<kv>.*?)(?<!\\)(?P=q)""",
    re.DOTALL,
)
# -b/--cookie carry the cookie jar on some exports instead of a Cookie header.
_COOKIE_FLAG_RE = re.compile(r"""(?:-b|--cookie)\s+(?P<q>['"])(?P<v>.*?)(?<!\\)(?P=q)""", re.DOTALL)
_URL_RE = re.compile(r"""\bcurl\s+(?P<q>['"]?)(?P<url>https?://[^\s'"]+)(?P=q)""")


def parse_curl(text: str, *, base: str = "https://outlook.office.com") -> OwaSession:
    """Build an :class:`OwaSession` from a browser 'Copy as cURL' of any
    authenticated ``outlook.office.com`` request. Accepts the bash form (what
    Chrome/Firefox copy on macOS/Linux); the cmd/PowerShell form usually pastes
    close enough that the header regex still matches.

    Raises :class:`OwaCaptureError` if nothing usable is found."""
    if not text or "curl" not in text:
        raise OwaCaptureError("that does not look like a 'Copy as cURL' command")

    # DevTools escapes an embedded newline in -H as '\<newline>' or line
    # continuations; normalise the common shell continuations first.
    norm = text.replace("\\\n", "\n").replace("^\n", "\n").replace("`\n", "\n")

    headers: dict[str, str] = {}
    for m in _HEADER_RE.finditer(norm):
        kv = m.group("kv")
        if ":" not in kv:
            continue
        name, val = kv.split(":", 1)
        headers[name.strip().lower()] = val.strip()

    cookies: dict[str, str] = {}
    if "cookie" in headers:
        cookies.update(_cookies_from_header(headers["cookie"]))
    cm = _COOKIE_FLAG_RE.search(norm)
    if cm:
        cookies.update(_cookies_from_header(cm.group("v")))

    bearer = ""
    auth = headers.get("authorization", "")
    if auth.lower().startswith("bearer "):
        bearer = auth.split(" ", 1)[1].strip()

    um = _URL_RE.search(norm)
    if um:
        u = um.group("url")
        base = re.match(r"https?://[^/]+", u).group(0)

    session = OwaSession(
        cookies=cookies,
        bearer=bearer,
        canary=headers.get("x-owa-canary", ""),
        anchor_mailbox=headers.get("x-anchormailbox", ""),
        user_agent=headers.get("user-agent", ""),
        base=base,
        captured_at=time.time(),
    )
    if not session.usable:
        raise OwaCaptureError(
            "no bearer, canary or cookies found — copy a request to "
            "/owa/service.svc (not a static asset) as cURL"
        )
    return session


def parse_headers_block(text: str, *, base: str = "https://outlook.office.com") -> OwaSession:
    """Build a session from a pasted raw request-headers block ('Copy request
    headers' in DevTools, or the ':authority'/'name: value' list). A fallback
    for when cURL copy is unavailable."""
    headers: dict[str, str] = {}
    for line in text.splitlines():
        line = line.strip()
        if not line or ":" not in line:
            continue
        name, val = line.split(":", 1)
        name = name.strip().lstrip(":").lower()  # HTTP/2 pseudo-headers start with ':'
        if name:
            headers[name] = val.strip()

    cookies = _cookies_from_header(headers.get("cookie", ""))
    bearer = ""
    if headers.get("authorization", "").lower().startswith("bearer "):
        bearer = headers["authorization"].split(" ", 1)[1].strip()
    session = OwaSession(
        cookies=cookies,
        bearer=bearer,
        canary=headers.get("x-owa-canary", ""),
        anchor_mailbox=headers.get("x-anchormailbox", ""),
        user_agent=headers.get("user-agent", ""),
        base=base,
        captured_at=time.time(),
    )
    if not session.usable:
        raise OwaCaptureError("no bearer, canary or cookies found in the pasted headers")
    return session


def capture_from_text(text: str, *, base: str = "https://outlook.office.com") -> OwaSession:
    """Accept either a 'Copy as cURL' command or a raw headers block."""
    text = text.strip()
    if "curl" in text.split("\n", 1)[0] or "-H " in text or "--header" in text:
        return parse_curl(text, base=base)
    return parse_headers_block(text, base=base)
