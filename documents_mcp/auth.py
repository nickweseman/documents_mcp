"""Dual auth for the HTTP server: a static bearer token (scrypt hash) or an OAuth 2.1 access token."""

from __future__ import annotations

import hashlib
import hmac
import json
import secrets
from contextvars import ContextVar
from dataclasses import dataclass

import anyio
import anyio.to_thread
from mcp.server.mcpserver.exceptions import ToolError

from .oauth import SCOPES, OAuthServer

MAX_AUTH_BODY = 64 * 1024  # the sign-in routes are reachable without a token, so keep their requests small
MAX_SCRYPT_MEM = 64 * 1024 * 1024
OPEN_ROUTES = {
    ("GET", "/.well-known/oauth-protected-resource"),
    ("GET", "/.well-known/oauth-protected-resource/mcp"),
    ("GET", "/.well-known/oauth-authorization-server"),
    ("POST", "/oauth/register"),
    ("GET", "/oauth/authorize"),  # Cloudflare Access requires the PIN before this one
    ("POST", "/oauth/authorize"),
    ("POST", "/oauth/token"),
}

_scopes: ContextVar[frozenset[str] | None] = ContextVar("documents_mcp_scopes", default=None)


def require_scope(scope: str) -> None:
    """Refuse a tool call unless this request's token carries the scope."""
    granted = _scopes.get()
    if granted is None:
        raise ToolError("Not signed in.")
    if scope not in granted:
        raise ToolError(f"This connection does not have the {scope} permission. The user can reconnect and "
                        "approve it.")


def hash_token(token: str) -> str:
    salt = secrets.token_bytes(16)
    key = hashlib.scrypt(token.encode(), salt=salt, n=16384, r=8, p=1, maxmem=MAX_SCRYPT_MEM, dklen=32)
    return f"scrypt$16384$8$1${salt.hex()}${key.hex()}"


@dataclass(frozen=True)
class TokenHash:
    n: int
    r: int
    p: int
    salt: bytes
    key: bytes

    @classmethod
    def parse(cls, text: str) -> TokenHash:
        parts = text.strip().split("$")
        if len(parts) != 6 or parts[0] != "scrypt":
            raise ValueError("The stored token hash is not in the expected format.")
        parsed = cls(int(parts[1]), int(parts[2]), int(parts[3]), bytes.fromhex(parts[4]), bytes.fromhex(parts[5]))
        if parsed.n < 16384 or parsed.r < 8 or parsed.p < 1 or len(parsed.salt) < 16 or len(parsed.key) < 32:
            raise ValueError("The stored token hash is too weak.")
        parsed.matches("startup-probe")  # fails now, not on the first request, if the cost is unusable
        return parsed

    def matches(self, token: str) -> bool:
        key = hashlib.scrypt(token.encode(), salt=self.salt, n=self.n, r=self.r, p=self.p,
                             maxmem=MAX_SCRYPT_MEM, dklen=len(self.key))
        return hmac.compare_digest(key, self.key)


def bearer(scope: dict) -> str | None:
    values = [v.decode("latin-1") for k, v in scope.get("headers", []) if k.lower() == b"authorization"]
    if len(values) != 1:
        return None
    kind, _, token = values[0].strip().partition(" ")
    return token.strip() or None if kind.lower() == "bearer" else None


class AuthMiddleware:
    """Lets /health and the OAuth routes through. Everything else needs a valid token."""

    def __init__(self, app, token_hash: str, oauth: OAuthServer | None = None):
        self.app = app
        self.hash = TokenHash.parse(token_hash)
        self.oauth = oauth
        self._accepted: bytes | None = None  # SHA-256 of the static token once scrypt has accepted it
        self._slots = anyio.CapacityLimiter(2)  # a flood of wrong tokens cannot tie up the computer

    async def __call__(self, scope, receive, send):
        if scope["type"] != "http":
            return await self.app(scope, receive, send)
        route = (scope["method"].upper(), scope["path"])
        if route == ("GET", "/health"):
            return await self.app(scope, receive, send)
        if self.oauth and route in OPEN_ROUTES:
            body = await self._small_body(receive)
            if body is None:
                return await self._reply(send, 413, {"error": "invalid_request"})
            return await self.app(scope, self._replay(body, receive), send)

        token = bearer(scope)
        scopes = await self._scopes_for(token) if token else None
        if scopes is None:
            header = b"Bearer"
            if self.oauth:
                header = f'Bearer resource_metadata="{self.oauth.metadata_url}"'.encode()
            return await self._reply(send, 401, {"error": "unauthorized"}, [(b"www-authenticate", header)])
        reset = _scopes.set(scopes)
        try:
            await self.app(scope, receive, send)
        finally:
            _scopes.reset(reset)

    async def _scopes_for(self, token: str) -> frozenset[str] | None:
        if self.oauth and token.count(".") == 2:
            return self.oauth.verify(token)
        if len(token) > 512:
            return None
        seen = hashlib.sha256(token.encode()).digest()
        if self._accepted and hmac.compare_digest(seen, self._accepted):
            return frozenset(SCOPES)
        if await anyio.to_thread.run_sync(self.hash.matches, token, limiter=self._slots):
            self._accepted = seen
            return frozenset(SCOPES)
        return None

    @staticmethod
    async def _small_body(receive) -> bytes | None:
        body = b""
        while True:
            message = await receive()
            if message["type"] != "http.request":
                return None
            body += message.get("body", b"")
            if len(body) > MAX_AUTH_BODY:
                return None
            if not message.get("more_body"):
                return body

    @staticmethod
    def _replay(body: bytes, receive):
        sent = False

        async def replay():
            nonlocal sent
            if sent:
                return await receive()
            sent = True
            return {"type": "http.request", "body": body, "more_body": False}

        return replay

    @staticmethod
    async def _reply(send, status: int, payload: dict, headers=()):
        body = json.dumps(payload).encode()
        await send({"type": "http.response.start", "status": status, "headers": [
            (b"content-type", b"application/json"), (b"content-length", str(len(body)).encode()),
            (b"cache-control", b"no-store"), *headers]})
        await send({"type": "http.response.body", "body": body})
