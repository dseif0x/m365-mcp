"""Small helpers shared by the tools and the plugin watchers."""
from __future__ import annotations

import datetime as dt
import hashlib
import re
from html.parser import HTMLParser

MAX_KEY = 200  # the hub's dedupe_key limit


class _TextOfHTML(HTMLParser):
    """Visible text of an HTML body: no script/style, line breaks at block
    elements."""

    _BLOCK = {"p", "div", "br", "tr", "li", "h1", "h2", "h3", "h4", "h5", "h6", "table", "blockquote", "hr"}
    _SKIP = {"script", "style", "head", "title"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in self._SKIP:
            self._skip += 1
        elif tag in self._BLOCK:
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in self._SKIP:
            self._skip = max(0, self._skip - 1)
        elif tag in self._BLOCK:
            self.parts.append("\n")

    def handle_data(self, data):
        if not self._skip:
            self.parts.append(data)


def html_to_text(html: str) -> str:
    p = _TextOfHTML()
    p.feed(html or "")
    p.close()
    lines = [re.sub(r"[ \t\r\f\v\xa0]+", " ", ln).strip() for ln in "".join(p.parts).split("\n")]
    return re.sub(r"\n{3,}", "\n\n", "\n".join(lines)).strip()


def body_text(body: dict | None) -> str:
    """Plain text of a Graph `body` ({contentType, content})."""
    if not body:
        return ""
    content = body.get("content", "") or ""
    if (body.get("contentType") or "").lower() == "html":
        return html_to_text(content)
    return content.strip()


def dedupe_key(prefix: str, value: str) -> str:
    """A dedupe_key within the hub's 200 characters (long ones hashed)."""
    k = prefix + value
    if len(k) <= MAX_KEY:
        return k
    return prefix + "sha256:" + hashlib.sha256(value.encode()).hexdigest()


def trim(s: str, n: int) -> str:
    s = s or ""
    return s if len(s) <= n else s[: n - 1] + "…"


def rfc3339(value: str) -> str:
    """Normalise a Graph timestamp (already ISO-8601, usually ...Z) to RFC 3339.
    Returns it unchanged if it can't be parsed."""
    if not value:
        return ""
    try:
        d = dt.datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return value
    if d.tzinfo is None:
        d = d.replace(tzinfo=dt.timezone.utc)
    return d.astimezone(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
