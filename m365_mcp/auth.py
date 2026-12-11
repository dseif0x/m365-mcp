"""Microsoft identity (MSAL) with the device-code flow and a file-backed token
cache.

One-time sign-in: `python -m m365_mcp login` prints a code and a URL; you open
it, sign in (password, MFA, whatever your account asks for) and approve the
scopes. MSAL stores a refresh token in the cache file (M365_TOKEN_CACHE). The
server then calls `token()`, which hands out access tokens from the cache and
refreshes silently, so it never sees your password and you don't sign in again
(unless the tenant forces it or the refresh token is revoked).

The borrowed public client (config.DEFAULT_CLIENT_ID) is a first-party app that
supports device code and dynamic consent, so no Entra app registration or client
secret is involved."""
from __future__ import annotations

import logging
import os
import threading
import time
from typing import Callable

import msal

from .config import Config

log = logging.getLogger("m365-mcp.auth")


class AuthError(RuntimeError):
    """No usable token: not signed in yet, or the refresh token is gone."""


class TokenProvider:
    """Hands out Microsoft Graph access tokens from the cached refresh token,
    refreshing as needed. Thread-safe: the watchers and the MCP tools share one."""

    def __init__(self, cfg: Config):
        self._cfg = cfg
        self._lock = threading.Lock()
        self._cache = msal.SerializableTokenCache()
        self._cache_path = cfg.token_cache_path
        self._load()
        self._app = msal.PublicClientApplication(
            cfg.client_id, authority=cfg.authority, token_cache=self._cache,
        )

    # ---- cache file ----------------------------------------------------
    def _load(self) -> None:
        try:
            with open(self._cache_path, encoding="utf-8") as f:
                self._cache.deserialize(f.read())
        except FileNotFoundError:
            pass
        except OSError as e:
            log.warning("could not read the token cache %s: %s", self._cache_path, e)

    def _save(self) -> None:
        if not self._cache.has_state_changed:
            return
        path = self._cache_path
        tmp = f"{path}.tmp"
        try:
            os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
            with open(tmp, "w", encoding="utf-8") as f:
                f.write(self._cache.serialize())
            os.chmod(tmp, 0o600)
            os.replace(tmp, path)  # atomic: the server never reads a half-written cache
        except OSError as e:
            log.error("could not write the token cache %s: %s", path, e)

    # ---- tokens --------------------------------------------------------
    def account(self) -> dict | None:
        accounts = self._app.get_accounts()
        return accounts[0] if accounts else None

    def username(self) -> str:
        acct = self.account()
        return acct.get("username", "") if acct else ""

    def signed_in(self) -> bool:
        return self.account() is not None

    def token(self, scopes: list[str] | None = None) -> str:
        """A Graph access token, acquired silently from the cache. Raises
        AuthError when nobody is signed in or the refresh token is no longer
        accepted (sign in again with `login`)."""
        scopes = scopes or list(self._cfg.scopes)
        with self._lock:
            acct = self.account()
            if acct is None:
                # Someone may have signed in since startup (e.g. `login` in
                # another process wrote the cache); re-read it before giving up.
                self._load()
                acct = self.account()
            if acct is None:
                raise AuthError("not signed in: run `python -m m365_mcp login` once")
            result = self._app.acquire_token_silent(scopes, account=acct)
            self._save()
        if not result or "access_token" not in result:
            err = (result or {}).get("error_description", "no cached token")
            raise AuthError(f"could not refresh the token (sign in again): {err}")
        return result["access_token"]

    # ---- one-time interactive sign-in ----------------------------------
    def device_login(self, prompt: Callable[[str], None] | None = None) -> dict:
        """Runs the device-code flow to completion and saves the cache. `prompt`
        is called with the instruction message (code + URL); by default it is
        printed. Returns the account info. Raises AuthError on failure."""
        scopes = [s for s in self._cfg.scopes if s.lower() not in
                  ("openid", "profile", "offline_access")]
        with self._lock:
            flow = self._app.initiate_device_flow(scopes=scopes)
            if "user_code" not in flow:
                raise AuthError(
                    "could not start the device-code flow: "
                    + flow.get("error_description", str(flow))
                )
            (prompt or print)(flow["message"])
            result = self._app.acquire_token_by_device_flow(flow)  # blocks until done/expired
            self._save()
        if "access_token" not in result:
            raise AuthError(
                "sign-in failed: " + result.get("error_description", result.get("error", "unknown"))
                + ("\n\nTip: if this is about admin approval for Teams-channel scopes, set "
                   "M365_SCOPES to the mail/calendar/chat scopes only and try again."
                   if "admin" in str(result).lower() or "consent" in str(result).lower() else "")
            )
        log.info("signed in as %s", self.username())
        return result

    def wait_until_signed_in(self, timeout: float = 0, interval: float = 5) -> bool:
        """Re-reads the cache until someone has signed in (e.g. via `login` in
        another process), up to `timeout` seconds (0 = once). Used by the server
        so it can start before the first sign-in."""
        deadline = time.monotonic() + timeout
        while True:
            self._load()
            if self.signed_in():
                return True
            if time.monotonic() >= deadline:
                return False
            time.sleep(interval)
