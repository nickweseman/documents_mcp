"""A small OAuth 2.1 server for the one owner of this MCP server.

Discovery (RFC 9728, RFC 8414), dynamic client registration (RFC 7591), authorization code with PKCE S256, a consent
page, audience-bound access tokens and rotating refresh tokens. Registration grants nothing: only the consent page
does, and Cloudflare Access puts the owner's PIN in front of it.
"""

from __future__ import annotations

import base64
import hashlib
import hmac
import html
import json
import os
import re
import secrets
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import unquote_plus, urlencode, urlparse

import jwt
from starlette.requests import Request
from starlette.responses import HTMLResponse, JSONResponse, RedirectResponse, Response
from starlette.routing import Route

SCOPES = {
    "docs:read": "Find and read Word and Excel files in the allowed folders",
    "docs:write": "Edit those files and create new ones. Every edit is backed up and can be undone",
}
ACCESS_TTL = 3600
REFRESH_TTL = 30 * 24 * 3600
CODE_TTL = 300
CONSENT_TTL = 600
MAX_CLIENTS = 25
REGISTER_LIMIT, REGISTER_WINDOW = 10, 3600
UNUSED_CLIENT_TTL = 3600  # a registration nobody approved may be dropped after this, to make room
NO_STORE = {"Cache-Control": "no-store", "Pragma": "no-cache"}


def sha256(value: str) -> str:
    return hashlib.sha256(value.encode()).hexdigest()


def valid_redirect(uri) -> bool:
    if not isinstance(uri, str) or not uri or len(uri) > 2048 or re.search(r"[\s\\\x00-\x1f]", uri):
        return False
    try:
        u = urlparse(uri)
        host = u.hostname
    except ValueError:
        return False
    if "#" in uri or not host or u.username is not None:
        return False
    return u.scheme == "https" or (u.scheme == "http" and host in ("127.0.0.1", "localhost", "::1"))


def load_public_url(file: Path) -> str | None:
    """The public origin, kept in a git-ignored file. Without it there is no OAuth, only the static token."""
    if not file.is_file():
        return None
    lines = (line.strip() for line in file.read_text(encoding="utf-8-sig").splitlines())
    url = next((line for line in lines if line and not line.startswith("#")), "").rstrip("/")
    u = urlparse(url)
    if u.scheme != "https" or not u.hostname or url != f"https://{u.netloc}" or "@" in u.netloc:
        raise ValueError(f"{file.name} must hold one address like https://docs.example.com, with no path.")
    return url


def load_signing_key(file: Path) -> str:
    if not file.is_file():
        file.parent.mkdir(parents=True, exist_ok=True)
        file.write_text(secrets.token_urlsafe(48), encoding="utf-8")
    key = file.read_text(encoding="utf-8").strip()
    if len(key) < 43:
        raise ValueError(f"{file.name} is too short. Delete it to create a new key.")
    return key


@dataclass(frozen=True)
class StaticClient:
    client_id: str
    secret_hash: str


class OAuthServer:
    def __init__(self, public_url: str, signing_key: str, store: Path, static_client: StaticClient | None = None):
        self.issuer = public_url
        self.resource = f"{public_url}/mcp"
        self.metadata_url = f"{public_url}/.well-known/oauth-protected-resource"
        self._key = signing_key
        self._file = store
        self._static = static_client
        self._lock = threading.Lock()
        self._clients: dict[str, dict] = {}
        self._refresh: dict[str, dict] = {}  # keyed by the token's SHA-256; the token itself is never stored
        self._revoked: dict[str, int] = {}  # grant id -> when its last access token has expired
        self._codes: dict[str, dict] = {}
        self._consents: dict[str, dict] = {}
        self._registered: list[float] = []
        if store.is_file():  # an unreadable store stops startup: ignoring it would forget revocations
            saved = json.loads(store.read_text(encoding="utf-8"))
            self._clients, self._refresh, self._revoked = saved["clients"], saved["refresh"], saved["revoked"]

    # ---- state (callers hold the lock) ----

    def _save(self) -> None:
        now = time.time()
        self._refresh = {k: r for k, r in self._refresh.items() if r["expires"] > now}
        self._revoked = {k: t for k, t in self._revoked.items() if t > now}
        self._file.parent.mkdir(parents=True, exist_ok=True)
        tmp = self._file.with_suffix(".tmp")
        tmp.write_text(json.dumps({"clients": self._clients, "refresh": self._refresh, "revoked": self._revoked},
                                  indent=1), encoding="utf-8")
        os.replace(tmp, self._file)

    def _revoke(self, grant: str) -> None:
        self._revoked[grant] = int(time.time()) + ACCESS_TTL + 60
        self._refresh = {k: r for k, r in self._refresh.items() if r["grant"] != grant}
        self._save()

    def _client(self, client_id: str) -> dict | None:
        if self._static and client_id == self._static.client_id:
            return {"name": "Client set up by hand", "redirects": None, "secret_hash": self._static.secret_hash}
        return self._clients.get(client_id)

    def _issue(self, client_id: str, scopes: list[str], granted: list[str], grant: str) -> JSONResponse:
        """New access token for `scopes`, and a refresh token that keeps everything `granted`."""
        now = int(time.time())
        refresh = secrets.token_urlsafe(40)
        self._refresh[sha256(refresh)] = {"grant": grant, "client": client_id, "scopes": granted, "used": False,
                                          "expires": now + REFRESH_TTL}
        self._save()
        access = jwt.encode({"iss": self.issuer, "aud": self.resource, "sub": "owner", "client_id": client_id,
                             "scope": " ".join(scopes), "grant": grant, "iat": now, "exp": now + ACCESS_TTL},
                            self._key, algorithm="HS256")
        return JSONResponse({"access_token": access, "token_type": "Bearer", "expires_in": ACCESS_TTL,
                             "refresh_token": refresh, "scope": " ".join(scopes)}, headers=NO_STORE)

    def verify(self, token: str) -> frozenset[str] | None:
        """The scopes of a valid access token, or None."""
        try:
            claims = jwt.decode(token, self._key, algorithms=["HS256"], audience=self.resource, issuer=self.issuer,
                                options={"require": ["exp", "aud", "iss", "grant", "scope"]})
        except jwt.InvalidTokenError:
            return None
        with self._lock:
            if claims["grant"] in self._revoked:
                return None
        scopes = frozenset(str(claims["scope"]).split())
        return scopes if scopes and scopes <= SCOPES.keys() else None

    # ---- discovery ----

    async def resource_metadata(self, _: Request) -> Response:
        return JSONResponse({"resource": self.resource, "authorization_servers": [self.issuer],
                             "scopes_supported": list(SCOPES), "bearer_methods_supported": ["header"]},
                            headers=NO_STORE)

    async def server_metadata(self, _: Request) -> Response:
        return JSONResponse({
            "issuer": self.issuer,
            "authorization_endpoint": f"{self.issuer}/oauth/authorize",
            "token_endpoint": f"{self.issuer}/oauth/token",
            "registration_endpoint": f"{self.issuer}/oauth/register",
            "response_types_supported": ["code"],
            "grant_types_supported": ["authorization_code", "refresh_token"],
            "code_challenge_methods_supported": ["S256"],
            "token_endpoint_auth_methods_supported": ["none", "client_secret_post", "client_secret_basic"],
            "scopes_supported": list(SCOPES),
        }, headers=NO_STORE)

    # ---- registration ----

    async def register(self, request: Request) -> Response:
        try:
            body = json.loads(await request.body())
        except ValueError:
            body = None
        if not isinstance(body, dict):
            return _error("invalid_client_metadata", "The body must be a JSON object.")
        redirects = body.get("redirect_uris")
        if not isinstance(redirects, list) or not 1 <= len(redirects) <= 10 or not all(map(valid_redirect, redirects)):
            return _error("invalid_redirect_uri", "Give 1 to 10 https or loopback redirect_uris.")
        # RFC 7591's default is client_secret_basic, but MCP clients that omit this are public clients.
        method = body.get("token_endpoint_auth_method") or "none"
        if method not in ("none", "client_secret_post", "client_secret_basic"):
            return _error("invalid_client_metadata", "Unsupported token_endpoint_auth_method.")
        name = " ".join(str(body.get("client_name") or "Unnamed client").split())[:80]
        secret = secrets.token_urlsafe(32) if method != "none" else None
        client_id = f"dcr_{secrets.token_urlsafe(18)}"
        now = time.time()
        with self._lock:
            self._registered = [t for t in self._registered if t > now - REGISTER_WINDOW]
            if len(self._registered) >= REGISTER_LIMIT:
                return _error("too_many_requests", "Too many registrations. Try again later.", 429)
            if len(self._clients) >= MAX_CLIENTS and not self._drop_unused_client(now):
                return _error("too_many_requests", "The limit of registered clients is reached.", 429)
            self._registered.append(now)
            self._clients[client_id] = {"name": name, "redirects": redirects, "created": int(now),
                                        "secret_hash": sha256(secret) if secret else None}
            self._save()
        out = {"client_id": client_id, "client_id_issued_at": int(now), "client_name": name,
               "redirect_uris": redirects, "grant_types": ["authorization_code", "refresh_token"],
               "response_types": ["code"], "token_endpoint_auth_method": method}
        if secret:
            out |= {"client_secret": secret, "client_secret_expires_at": 0}
        return JSONResponse(out, status_code=201, headers=NO_STORE)

    def _drop_unused_client(self, now: float) -> bool:
        in_use = {r["client"] for r in self._refresh.values() if r["expires"] > now}
        old = [(c["created"], cid) for cid, c in self._clients.items()
               if cid not in in_use and c["created"] < now - UNUSED_CLIENT_TTL]
        if not old:
            return False
        del self._clients[min(old)[1]]
        return True

    # ---- consent ----

    async def authorize(self, request: Request) -> Response:
        q = request.query_params
        client_id, redirect, state = q.get("client_id", ""), q.get("redirect_uri", ""), q.get("state", "")
        with self._lock:
            client = self._client(client_id)
        if client is None:
            return _page("<h1>Unknown app</h1><p>This app is not registered here. Remove the connection in the app "
                         "and add it again.</p>", 400)
        if not valid_redirect(redirect) or (client["redirects"] is not None and redirect not in client["redirects"]):
            return _page("<h1>Wrong return address</h1><p>The app asked to return to an address it did not "
                         "register.</p>", 400)
        if q.get("response_type") != "code":
            return _back(redirect, state, error="unsupported_response_type")
        challenge = q.get("code_challenge", "")
        if q.get("code_challenge_method") != "S256" or not re.fullmatch(r"[A-Za-z0-9_-]{43}", challenge):
            return _back(redirect, state, error="invalid_request", error_description="PKCE with S256 is required.")
        if not self._right_resource(q.get("resource")):
            return _back(redirect, state, error="invalid_target")
        # A client that names no scope is offered both; the write box still starts empty.
        asked = q.get("scope", "").split() or list(SCOPES)
        if not set(asked) <= SCOPES.keys():
            return _back(redirect, state, error="invalid_scope")

        now, ticket = time.time(), secrets.token_urlsafe(32)
        with self._lock:
            self._consents = {k: v for k, v in self._consents.items() if v["expires"] > now}
            self._consents[ticket] = {"client": client_id, "redirect": redirect, "state": state, "asked": asked,
                                      "challenge": challenge, "expires": now + CONSENT_TTL}
        boxes = "".join(
            f'<label><input type="checkbox" name="scope" value="{s}"{" checked" if s == "docs:read" else ""}> '
            f"<b>{s}</b><br>{html.escape(text)}</label>" for s, text in SCOPES.items() if s in asked)
        return _page(f"""<h1>Approve Documents MCP</h1>
<p><b>{html.escape(client["name"])}</b> wants to use your documents.</p>
<p class="note">The app chose that name itself. After you approve, you return to
<b>{html.escape(urlparse(redirect).netloc)}</b>. Deny this if you did not just start it.</p>
<form method="post" action="/oauth/authorize"><input type="hidden" name="ticket" value="{ticket}">{boxes}
<button name="decision" value="approve" class="main">Approve</button>
<button name="decision" value="deny">Deny</button></form>""")

    async def decide(self, request: Request) -> Response:
        form = await request.form()
        now = time.time()
        with self._lock:
            consent = self._consents.pop(str(form.get("ticket", "")), None)
        if not consent or consent["expires"] <= now:
            return _page("<h1>This page has expired</h1><p>Start again from the app.</p>", 400)
        redirect, state = consent["redirect"], consent["state"]
        scopes = [s for s in SCOPES if s in form.getlist("scope") and s in consent["asked"]]
        if form.get("decision") != "approve" or not scopes:
            return _back(redirect, state, error="access_denied")
        code = secrets.token_urlsafe(32)
        with self._lock:
            self._codes = {k: v for k, v in self._codes.items() if v["expires"] > now}
            self._codes[sha256(code)] = {**consent, "scopes": scopes, "expires": now + CODE_TTL, "grant": None}
        return _back(redirect, state, code=code)

    # ---- tokens ----

    async def token(self, request: Request) -> Response:
        form = {k: str(v) for k, v in (await request.form()).items()}
        client_id, secret = form.get("client_id", ""), form.get("client_secret", "")
        kind, _, basic = request.headers.get("authorization", "").partition(" ")
        if kind.lower() == "basic":
            try:
                client_id, _, secret = base64.b64decode(basic).decode().partition(":")
                client_id, secret = unquote_plus(client_id), unquote_plus(secret)
            except ValueError:
                return _error("invalid_client", "Malformed client credentials.", 401)
        with self._lock:
            client = self._client(client_id)
            if client is None:
                return _error("invalid_client", "Unknown client.", 401)
            if client["secret_hash"] and not hmac.compare_digest(sha256(secret), client["secret_hash"]):
                return _error("invalid_client", "Wrong client secret.", 401)
            if not self._right_resource(form.get("resource")):
                return _error("invalid_target", "That resource is not this server.")
            if form.get("grant_type") == "authorization_code":
                return self._from_code(client_id, form)
            if form.get("grant_type") == "refresh_token":
                return self._from_refresh(client_id, form)
        return _error("unsupported_grant_type", "Use authorization_code or refresh_token.")

    def _from_code(self, client_id: str, form: dict) -> Response:
        rec = self._codes.get(sha256(form.get("code", "")))
        if not rec or rec["expires"] <= time.time() or rec["client"] != client_id:
            return _error("invalid_grant", "The code is invalid or expired.")
        if rec["grant"]:  # someone is replaying the code, so end what it granted
            self._revoke(rec["grant"])
            return _error("invalid_grant", "The code was already used.")
        digest = hashlib.sha256(form.get("code_verifier", "").encode()).digest()
        challenge = base64.urlsafe_b64encode(digest).rstrip(b"=").decode()
        if form.get("redirect_uri", "") != rec["redirect"] or not hmac.compare_digest(challenge, rec["challenge"]):
            return _error("invalid_grant", "The redirect_uri or code_verifier does not match.")
        rec["grant"] = secrets.token_urlsafe(16)
        return self._issue(client_id, rec["scopes"], rec["scopes"], rec["grant"])

    def _from_refresh(self, client_id: str, form: dict) -> Response:
        rec = self._refresh.get(sha256(form.get("refresh_token", "")))
        if not rec or rec["client"] != client_id or rec["expires"] <= time.time():
            return _error("invalid_grant", "The refresh token is invalid or expired.")
        if rec["used"]:
            self._revoke(rec["grant"])
            return _error("invalid_grant", "The refresh token was already used, so this sign-in has ended.")
        scopes = form.get("scope", "").split() or rec["scopes"]
        if not set(scopes) <= set(rec["scopes"]):
            return _error("invalid_scope", "A refresh cannot add permissions.")
        rec["used"] = True
        return self._issue(client_id, scopes, rec["scopes"], rec["grant"])

    def _right_resource(self, value: str | None) -> bool:
        return not value or value.rstrip("/") in (self.resource, self.issuer)

    def routes(self) -> list[Route]:
        return [
            Route("/.well-known/oauth-protected-resource", self.resource_metadata, methods=["GET"]),
            Route("/.well-known/oauth-protected-resource/mcp", self.resource_metadata, methods=["GET"]),
            Route("/.well-known/oauth-authorization-server", self.server_metadata, methods=["GET"]),
            Route("/oauth/register", self.register, methods=["POST"]),
            Route("/oauth/authorize", self.authorize, methods=["GET"]),
            Route("/oauth/authorize", self.decide, methods=["POST"]),
            Route("/oauth/token", self.token, methods=["POST"]),
        ]


def _error(code: str, text: str, status: int = 400) -> JSONResponse:
    return JSONResponse({"error": code, "error_description": text}, status_code=status, headers=NO_STORE)


def _back(redirect: str, state: str, **params: str) -> RedirectResponse:
    if state:
        params["state"] = state
    return RedirectResponse(f"{redirect}{'&' if '?' in redirect else '?'}{urlencode(params)}", 302, NO_STORE)


def _page(body: str, status: int = 200) -> HTMLResponse:
    return HTMLResponse(f"""<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width"><title>Documents MCP</title><style>
body {{ font: 17px/1.5 system-ui, sans-serif; max-width: 30rem; margin: 3rem auto; padding: 0 1rem; color: #111;
  background: #fff }}
h1 {{ font-size: 1.5rem }} .note {{ color: #555 }} label {{ display: block; margin: 1rem 0 }}
button {{ font: inherit; padding: .6rem 1.4rem; margin: .5rem .5rem 0 0 }}
.main {{ background: #0b57d0; color: #fff; border: 1px solid #0b57d0 }}</style></head><body>{body}</body></html>""",
                        status, {**NO_STORE, "X-Frame-Options": "DENY", "Referrer-Policy": "no-referrer",
                                 # No form-action here: Chromium applies it to the redirect back to the app.
                                 "Content-Security-Policy": "default-src 'none'; style-src 'unsafe-inline'; "
                                                            "frame-ancestors 'none'"})
