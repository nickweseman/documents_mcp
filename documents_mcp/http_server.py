"""The same tools over Streamable HTTP on 127.0.0.1:8892, for the Cloudflare Tunnel.

Run by the scheduled task: pythonw -m documents_mcp.http_server --replace
"""

from __future__ import annotations

import sys
from pathlib import Path

import uvicorn
from mcp.server.transport_security import TransportSecuritySettings
from starlette.requests import Request
from starlette.responses import JSONResponse
from starlette.routing import Route

from .auth import AuthMiddleware, require_scope
from .oauth import OAuthServer, StaticClient, load_public_url, load_signing_key
from .server import DATA, build
from .windows import OAUTH_CLIENT, TOKEN, read_credential, stop_previous, write_pid

HOST, PORT = "127.0.0.1", 8892  # loopback only: the tunnel is the one way in


async def health(_: Request) -> JSONResponse:
    return JSONResponse({"status": "ok"})


def create_app(data_dir: Path, token_hash: str, oauth: OAuthServer | None) -> AuthMiddleware:
    app = build(data_dir, require_scope).streamable_http_app(
        streamable_http_path="/mcp", json_response=True, stateless_http=True,
        # The Host check protects servers without auth. Here every /mcp request needs a token.
        transport_security=TransportSecuritySettings(enable_dns_rebinding_protection=False))
    app.routes[:0] = [Route("/health", health, methods=["GET"]), *(oauth.routes() if oauth else [])]
    return AuthMiddleware(app, token_hash, oauth)


def load_oauth(data_dir: Path) -> OAuthServer | None:
    url = load_public_url(data_dir / "public_url.txt")
    if url is None:
        return None
    client = read_credential(OAUTH_CLIENT)
    return OAuthServer(url, load_signing_key(data_dir / "oauth_signing_key.txt"), data_dir / "oauth_store.json",
                       StaticClient(*client) if client else None)


def main() -> None:
    if sys.stderr is None:  # pythonw has no console
        DATA.mkdir(exist_ok=True)
        log = DATA / "server.log"
        fresh = not log.is_file() or log.stat().st_size > 1_000_000
        sys.stdout = sys.stderr = open(log, "w" if fresh else "a", encoding="utf-8", buffering=1)
    saved = read_credential(TOKEN)
    if saved is None:
        sys.exit("No bearer token is set up. Run: python -m documents_mcp.mint_token")
    pid_file = DATA / "server.pid"
    if "--replace" in sys.argv[1:]:
        stop_previous(pid_file)
    oauth = load_oauth(DATA)  # after the old server has stopped, so its last sign-ins are included
    app = create_app(DATA, saved[1], oauth)
    write_pid(pid_file)
    print(f"Listening on http://{HOST}:{PORT}/mcp ({'bearer and OAuth' if oauth else 'bearer only'})", flush=True)
    uvicorn.run(app, host=HOST, port=PORT, log_level="warning", access_log=False)


if __name__ == "__main__":
    main()
