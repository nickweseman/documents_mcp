"""The auth paths of the HTTP server, driven through the real app."""

import base64
import hashlib
import json
import re
import subprocess
import sys
import time
import uuid
from urllib.parse import parse_qs, urlparse

import jwt
import pytest
import win32cred
from starlette.testclient import TestClient

from documents_mcp import mint_token, oauth as oauth_module, windows
from documents_mcp.auth import TokenHash, hash_token
from documents_mcp.http_server import create_app
from documents_mcp.oauth import OAuthServer, StaticClient, load_public_url, load_signing_key, sha256, valid_redirect

from conftest import packing_list

URL = "https://docs.example.com"
KEY = "k" * 64
STATIC = "static-token-for-tests"
HASH = hash_token(STATIC)
BACK = "https://client.example/callback"
VERIFIER = "v" * 64
CHALLENGE = base64.urlsafe_b64encode(hashlib.sha256(VERIFIER.encode()).digest()).rstrip(b"=").decode()


@pytest.fixture
def web(env):
    packing_list(env.root / "Xmas packing list 2026.docx")
    env.oauth = OAuthServer(URL, KEY, env.data / "oauth_store.json", StaticClient("static_app", sha256("s3cret")))
    with TestClient(create_app(env.data, HASH, env.oauth), base_url=URL, follow_redirects=False) as client:
        yield client


def rpc(web, token, method="tools/list", **params):
    headers = {"Accept": "application/json, text/event-stream"}
    if token:
        headers["Authorization"] = f"Bearer {token}"
    return web.post("/mcp", headers=headers, json={"jsonrpc": "2.0", "id": 1, "method": method, "params": params})


def call(web, token, tool, **args):
    return rpc(web, token, "tools/call", name=tool, arguments=args).json()["result"]


def register(web, **extra):
    r = web.post("/oauth/register", json={"client_name": "Test app", "redirect_uris": [BACK], **extra})
    assert r.status_code == 201, r.text
    return r.json()


def ask(web, client_id, **changes):
    q = {"response_type": "code", "client_id": client_id, "redirect_uri": BACK, "state": "st", "scope":
         "docs:read docs:write", "code_challenge": CHALLENGE, "code_challenge_method": "S256", "resource": f"{URL}/mcp"}
    q.update(changes)
    return web.get("/oauth/authorize", params={k: v for k, v in q.items() if v is not None})


def approve(web, page, scopes, decision="approve"):
    ticket = re.search(r'name="ticket" value="([^"]+)"', page.text)[1]
    r = web.post("/oauth/authorize", data={"ticket": ticket, "scope": scopes, "decision": decision})
    assert r.status_code == 302 and r.headers["location"].startswith(BACK)
    return {k: v[0] for k, v in parse_qs(urlparse(r.headers["location"]).query).items()}


def exchange(web, client_id, code, **changes):
    return web.post("/oauth/token", data={"grant_type": "authorization_code", "client_id": client_id, "code": code,
                                          "redirect_uri": BACK, "code_verifier": VERIFIER, **changes})


def refresh(web, client_id, token, **extra):
    return web.post("/oauth/token", data={"grant_type": "refresh_token", "client_id": client_id,
                                          "refresh_token": token, **extra})


def sign_in(web, scopes=("docs:read",)):
    client_id = register(web)["client_id"]
    code = approve(web, ask(web, client_id), list(scopes))["code"]
    return client_id, code, exchange(web, client_id, code).json()


def test_static_token_reads_and_writes(web):
    assert len(rpc(web, STATIC).json()["result"]["tools"]) == 9
    found = call(web, STATIC, "find_documents", query="xmas packing list")
    assert "Xmas packing list 2026.docx" in found["content"][0]["text"]
    done = call(web, STATIC, "add_list_item", path="Lists/Xmas packing list 2026.docx", text="Turn off lights",
                under="For the house")
    assert not done.get("isError") and "Turn off lights" in done["content"][0]["text"]
    assert rpc(web, STATIC).status_code == 200  # the remembered token
    assert rpc(web, STATIC + "x").status_code == 401


@pytest.mark.parametrize("header", [None, "Bearer", "Bearer ", "Basic abc", "Bearer wrong", "Bearer a.b.c",
                                    "Bearer " + "x" * 5000])
def test_no_or_bad_token_is_401_and_points_to_discovery(web, header):
    r = web.post("/mcp", json={}, headers={"Authorization": header} if header else {})
    assert r.status_code == 401
    assert r.headers["www-authenticate"] == f'Bearer resource_metadata="{URL}/.well-known/oauth-protected-resource"'


@pytest.mark.parametrize("method,path", [("GET", "/"), ("GET", "/mcp"), ("DELETE", "/mcp"), ("GET", "/oauth/token"),
                                         ("GET", "/mcp/"), ("POST", "/health"), ("GET", "/.well-known/other"),
                                         ("GET", "//health"), ("PUT", "/oauth/authorize")])
def test_every_other_route_needs_a_token(web, method, path):
    assert web.request(method, URL + path).status_code == 401


def test_without_a_public_url_only_the_static_token_works(env):
    with TestClient(create_app(env.data, HASH, None), base_url=URL) as web:
        assert rpc(web, STATIC).status_code == 200
        assert rpc(web, None).headers["www-authenticate"] == "Bearer"
        assert web.get("/.well-known/oauth-authorization-server").status_code == 401


def test_discovery_uses_only_the_public_address(web):
    assert web.get("/health").json() == {"status": "ok"}
    for path in ("", "/mcp"):
        meta = web.get("/.well-known/oauth-protected-resource" + path).json()
        assert meta["resource"] == f"{URL}/mcp" and meta["authorization_servers"] == [URL]
    meta = web.get("/.well-known/oauth-authorization-server").json()
    assert meta["issuer"] == URL and meta["code_challenge_methods_supported"] == ["S256"]
    assert all(meta[f"{k}_endpoint"].startswith(f"{URL}/oauth/") for k in ("authorization", "token", "registration"))


def test_read_only_sign_in_cannot_write(web, env):
    _, _, tokens = sign_in(web)
    assert tokens["scope"] == "docs:read"
    file = env.root / "Xmas packing list 2026.docx"
    before = file.read_bytes()
    assert "Set the alarm" in call(web, tokens["access_token"], "read_document", path=f"Lists/{file.name}"
                                   )["content"][0]["text"]
    tools = rpc(web, STATIC).json()["result"]["tools"]
    writers = [t["name"] for t in tools if not t["annotations"]["readOnlyHint"]]
    assert len(writers) == 6
    args = {"path": f"Lists/{file.name}", "text": "x", "version": "v", "edits": [], "sheet": "s", "cells": [],
            "values": [], "blocks": []}
    for tool in tools:
        if tool["name"] in writers:
            wanted = {k: v for k, v in args.items() if k in tool["inputSchema"]["properties"]}
            result = call(web, tokens["access_token"], tool["name"], **wanted)
            assert result["isError"] and "docs:write" in result["content"][0]["text"], tool["name"]
    assert file.read_bytes() == before and not (env.data / "backups").exists()


def test_write_needs_its_box_ticked(web):
    client_id = register(web)["client_id"]
    for scope in ("docs:read docs:write", None):  # naming no scope offers both, still unticked
        page = ask(web, client_id, scope=scope)
        assert 'value="docs:read" checked' in page.text
        assert 'value="docs:write">' in page.text
    assert "docs:write" not in ask(web, client_id, scope="docs:read").text
    page = ask(web, client_id, scope="docs:read")
    code = approve(web, page, ["docs:read", "docs:write"])["code"]  # a forged extra box
    assert exchange(web, client_id, code).json()["scope"] == "docs:read"
    _, _, tokens = sign_in(web, ("docs:read", "docs:write"))
    done = call(web, tokens["access_token"], "add_list_item", path="Lists/Xmas packing list 2026.docx",
                text="Phone charger", under="For the car")
    assert not done.get("isError")


def test_pkce_is_required(web):
    client_id = register(web)["client_id"]
    for change in ({"code_challenge": None}, {"code_challenge_method": "plain"}, {"code_challenge_method": None},
                   {"code_challenge": "short"}):
        assert "error=invalid_request" in ask(web, client_id, **change).headers["location"]
    code = approve(web, ask(web, client_id), ["docs:read"])["code"]
    for verifier in ("", "w" * 64):
        assert exchange(web, client_id, code, code_verifier=verifier).json()["error"] == "invalid_grant"


def test_authorize_never_redirects_to_an_unregistered_address(web):
    client_id = register(web)["client_id"]
    for change in ({"redirect_uri": "https://evil.example/"}, {"redirect_uri": BACK + "/x"}, {"client_id": "nope"}):
        r = ask(web, **{"client_id": client_id, **change})
        assert r.status_code == 400 and "location" not in r.headers
    assert "error=invalid_target" in ask(web, client_id, resource="https://other.example/mcp").headers["location"]
    assert "error=invalid_scope" in ask(web, client_id, scope="docs:read admin").headers["location"]


def test_consent_page_is_escaped_and_single_use(web):
    client_id = register(web, client_name="<script>alert(1)</script>")["client_id"]
    page = ask(web, client_id)
    assert "<script>" not in page.text and "client.example" in page.text
    assert page.headers["x-frame-options"] == "DENY"
    assert approve(web, page, ["docs:read"], "deny") == {"error": "access_denied", "state": "st"}
    ticket = re.search(r'name="ticket" value="([^"]+)"', page.text)[1]
    for data in ({"ticket": ticket}, {"ticket": "guess"}, {}):
        r = web.post("/oauth/authorize", data={**data, "scope": "docs:read", "decision": "approve"})
        assert r.status_code == 400


def test_replayed_code_ends_the_sign_in(web):
    client_id, code, tokens = sign_in(web)
    assert rpc(web, tokens["access_token"]).status_code == 200
    assert exchange(web, client_id, code).json()["error"] == "invalid_grant"
    assert rpc(web, tokens["access_token"]).status_code == 401
    assert refresh(web, client_id, tokens["refresh_token"]).status_code == 400


def test_code_belongs_to_one_client(web):
    client_id, other = register(web)["client_id"], register(web)["client_id"]
    code = approve(web, ask(web, client_id), ["docs:read"])["code"]
    assert exchange(web, other, code).json()["error"] == "invalid_grant"
    assert exchange(web, client_id, code, redirect_uri="https://client.example/other").status_code == 400
    assert exchange(web, client_id, code).status_code == 200


def test_refresh_rotates_and_reuse_revokes_everything(web, env):
    client_id, _, first = sign_in(web, ("docs:read", "docs:write"))
    second = refresh(web, client_id, first["refresh_token"], scope="docs:read").json()
    assert second["scope"] == "docs:read" and second["refresh_token"] != first["refresh_token"]
    assert "docs:write" in refresh(web, client_id, second["refresh_token"]).json()["scope"]
    stored = (env.data / "oauth_store.json").read_text()
    assert first["refresh_token"] not in stored and second["refresh_token"] not in stored
    assert refresh(web, client_id, first["refresh_token"]).json()["error"] == "invalid_grant"
    assert rpc(web, second["access_token"]).status_code == 401
    assert rpc(web, STATIC).status_code == 200
    again = OAuthServer(URL, KEY, env.data / "oauth_store.json")  # a restart remembers the revocation
    assert again.verify(second["access_token"]) is None


def test_refresh_cannot_add_permissions(web):
    client_id, _, tokens = sign_in(web)
    assert refresh(web, client_id, tokens["refresh_token"], scope="docs:write").json()["error"] == "invalid_scope"
    assert refresh(web, register(web)["client_id"], tokens["refresh_token"]).json()["error"] == "invalid_grant"
    assert refresh(web, client_id, tokens["refresh_token"]).status_code == 200


def test_bad_access_tokens_are_refused(web, env):
    _, _, tokens = sign_in(web)
    good = jwt.decode(tokens["access_token"], KEY, algorithms=["HS256"], audience=f"{URL}/mcp")

    def status(key=KEY, alg="HS256", drop=None, **changes):
        claims = {k: v for k, v in {**good, **changes}.items() if k != drop}
        return rpc(web, jwt.encode(claims, key, algorithm=alg)).status_code

    assert status() == 200
    assert status(exp=int(time.time()) - 1) == 401
    assert status(aud="https://other.example/mcp") == 401
    assert status(aud=URL) == 401
    assert status(iss="https://other.example") == 401
    assert status(key="z" * 64) == 401
    assert status(key=None, alg="none") == 401
    assert status(scope="docs:read admin") == 401
    assert status(scope="") == 401
    for claim in ("exp", "aud", "iss", "grant", "scope"):
        assert status(drop=claim) == 401, claim


def test_deleting_the_grant_files_ends_sign_ins_but_not_the_static_token(web, env):
    _, _, tokens = sign_in(web)
    fresh = OAuthServer(URL, load_signing_key(env.data / "new_key.txt"), env.data / "none.json")
    with TestClient(create_app(env.data, HASH, fresh), base_url=URL) as after:
        assert rpc(after, tokens["access_token"]).status_code == 401
        assert rpc(after, STATIC).status_code == 200


def test_client_secrets(web):
    app = register(web, token_endpoint_auth_method="client_secret_basic")
    code = approve(web, ask(web, app["client_id"]), ["docs:read"])["code"]
    assert exchange(web, app["client_id"], code).status_code == 401
    assert exchange(web, app["client_id"], code, client_secret="wrong").status_code == 401
    basic = base64.b64encode(f"{app['client_id']}:{app['client_secret']}".encode()).decode()
    r = web.post("/oauth/token", headers={"Authorization": f"Basic {basic}"}, data={
        "grant_type": "authorization_code", "code": code, "redirect_uri": BACK, "code_verifier": VERIFIER})
    assert r.status_code == 200
    code = approve(web, ask(web, "static_app"), ["docs:read"])["code"]
    assert exchange(web, "static_app", code).status_code == 401
    assert exchange(web, "static_app", code, client_secret="s3cret").status_code == 200


def test_registration_limits(web, env, monkeypatch):
    for bad in ([], ["http://client.example/"], ["https://a.example/#x"], ["javascript:alert(1)"], "x", [BACK] * 11):
        assert web.post("/oauth/register", json={"redirect_uris": bad}).status_code == 400
    assert web.post("/oauth/register", content=b"[" * 5000).status_code == 400
    assert web.post("/oauth/register", content=b"x" * 70_000).status_code == 413
    kept, _, tokens = sign_in(web)
    for _ in range(oauth_module.REGISTER_LIMIT - 1):
        register(web)
    assert web.post("/oauth/register", json={"redirect_uris": [BACK]}).status_code == 429
    # When full, an old registration nobody approved makes room. Approved and recent ones stay.
    env.oauth._registered.clear()
    monkeypatch.setattr(oauth_module, "MAX_CLIENTS", oauth_module.REGISTER_LIMIT)
    assert web.post("/oauth/register", json={"redirect_uris": [BACK]}).status_code == 429
    for client in env.oauth._clients.values():
        client["created"] -= 2 * oauth_module.UNUSED_CLIENT_TTL
    register(web)
    assert kept in env.oauth._clients and refresh(web, kept, tokens["refresh_token"]).status_code == 200


def test_redirect_addresses():
    assert all(map(valid_redirect, [BACK, "http://127.0.0.1:5000/cb", "http://localhost/cb", "http://[::1]:1/cb"]))
    assert not any(map(valid_redirect, ["http://127.0.0.1.evil.example/", "https://user@evil.example/", "https://",
                                        "https://a.example\\@b.example/", "https://a.example/\n", None, "ftp://x/",
                                        "https://[bad/"]))


def test_config_files(tmp_path):
    file = tmp_path / "public_url.txt"
    assert load_public_url(file) is None
    file.write_text("# address\nhttps://docs.example.com/\n", encoding="utf-8")
    assert load_public_url(file) == URL
    for bad in ("", "http://docs.example.com", "https://docs.example.com/mcp", "docs.example.com"):
        file.write_text(bad, encoding="utf-8")
        with pytest.raises(ValueError):
            load_public_url(file)
    key = load_signing_key(tmp_path / "key.txt")
    assert load_signing_key(tmp_path / "key.txt") == key and len(key) >= 43
    (tmp_path / "store.json").write_text("{broken", encoding="utf-8")
    with pytest.raises(ValueError):
        OAuthServer(URL, KEY, tmp_path / "store.json")
    for bad in ("", "plain-token", "scrypt$2$8$1$" + "00" * 16 + "$" + "00" * 32):
        with pytest.raises(ValueError):
            TokenHash.parse(bad)


def test_mint_token_shows_nothing_and_stores_only_a_hash(monkeypatch, capsys):
    copied, name = [], f"documents-mcp-test:{uuid.uuid4()}"
    monkeypatch.setattr(mint_token.subprocess, "run", lambda *a, **k: copied.append(k["input"].decode()))
    monkeypatch.setattr(mint_token, "TOKEN", name)
    monkeypatch.setattr(sys, "argv", ["mint_token"])
    try:
        mint_token.main()
        _, stored = windows.read_credential(name)
    finally:
        win32cred.CredDelete(name, win32cred.CRED_TYPE_GENERIC)
    assert TokenHash.parse(stored).matches(copied[0])
    assert copied[0] not in stored and copied[0] not in capsys.readouterr().out
    assert windows.read_credential(name) is None


def test_replace_stops_only_the_recorded_process(tmp_path):
    pid_file = tmp_path / "server.pid"
    code = f"from documents_mcp.windows import write_pid; from pathlib import Path; import time; " \
           f"write_pid(Path({str(pid_file)!r})); print('up', flush=True); time.sleep(60)"
    child = subprocess.Popen([sys.executable, "-c", code], stdout=subprocess.PIPE, text=True)
    try:
        assert child.stdout.readline().strip() == "up"
        real = pid_file.read_text()
        pid_file.write_text(real.split()[0] + " 2001-01-01T00:00:00+00:00")  # same number, other program
        windows.stop_previous(pid_file)
        assert child.poll() is None
        pid_file.write_text(real)
        windows.stop_previous(pid_file)
        child.wait(10)
    finally:
        child.kill()
    windows.stop_previous(tmp_path / "missing.pid")
