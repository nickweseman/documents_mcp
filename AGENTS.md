# AGENTS.md

Self-hosted MCP server that gives the user's LLM clients read and write access to Word and Excel files in
allowed folders. It runs on a Windows laptop first and moves to the home PC later.

## Status (as of 2026-12-28)

- **Phase 1 (local stdio server) is done and in use on the laptop** (`577000e`, `0ef573d`). It is registered at user
  scope as `documents`, so every Claude Code session there has it.
- **Phase 2 (HTTP, dual auth, tunnel) is signed off 2026-12-28** and live on the laptop at the custom domain
  (`9ca139e`, `e05b6c4`, `7e70c9c`). Verified by unit tests, the official MCP SDK client on the laptop (bearer and
  OAuth), the global auth checklist's unauthenticated checks from the public address, and Muse as a real client,
  which searched the real folders. Claude and Gemini also connected with OAuth through the domain (2026-12-28,
  confirmed by the user), and the user reported a successful edit through a connected app.
- **Text index (2027-01-01, requested by the user):** `search_inside` saves each file's words in `data/text_index.db`, so later
  searches open only new or changed files.
- Tests: 75 pass (30 files and Word, 9 Excel, 36 HTTP and auth), on the laptop.
- **Not verified:** start after a restart, editing while OneDrive syncs, and a file open with AutoSave on (see
  Gotchas).

## Where work picks up next

Phase 3: move to the home PC, in a new session on the PC. `SPEC.md` has the steps. What Phase 2 adds to them:

1. The folder labels and paths are not in the repo. Read them from the laptop's `data/allowed_roots.txt` or ask the
   user, and keep the same labels. On the PC: clone, create `.venv`, and write `data/allowed_roots.txt` (the PC's own folder paths) and
   `data/public_url.txt` (same address). Do not copy the signing key or `oauth_store.json`: apps using OAuth sign in
   again.
2. Run the tests there. Word and Excel must be installed, and OneDrive must hold the same folders.
3. The agent runs `mint_token` itself and tells the user the token is on their clipboard. Clients need the new token.
4. Run `install-task.ps1`, start the task and check `http://127.0.0.1:8892/health`.
5. Ask the user before changing Cloudflare. Then add the route to the `home-pc` tunnel and point the hostname's CNAME
   at that tunnel. The three Access apps stay as they are.
6. Verify from outside and with a real client on the PC's server. OAuth apps must be approved again, and any app with
   a bearer token needs the new one.
7. Only then retire the laptop. A session on the PC cannot do the laptop's part, so the user does it there or opens a
   session there:
   - Laptop: `Stop-ScheduledTask DocumentsMCP`, then `Unregister-ScheduledTask DocumentsMCP`. If port 8892 is still
     listening, stop the process recorded in `data/server.pid`.
   - Laptop, as administrator: `cloudflared.exe service uninstall`.
   - Laptop: delete the `documents-mcp:token-hash` credential, `data/public_url.txt`, `data/oauth_signing_key.txt` and
     `data/oauth_store.json`. Keep `data/allowed_roots.txt` and `data/backups/`: the local stdio server uses them, and
     the backups are the only undo for edits made there.
   - Cloudflare, with the user's approval: delete the `laptop` tunnel. Never touch the other `home-pc` routes.
   - Undo history does not move to the PC. Undo there covers only edits made there.

## Layout

- `documents_mcp/server.py`: the nine tools and the instructions clients see.
- `documents_mcp/store.py`: allowed folders, search, exclusive in-place writes, backups, undo.
- `documents_mcp/text_index.py`: the saved words of each file. Only a cache: it can be deleted. Raise `VERSION` if `tokens` changes.
- `documents_mcp/word.py`: `.docx` paragraphs, sections and edits.
- `documents_mcp/excel.py`: reads with `openpyxl`; runs `excel_worker.py` for edits.
- `documents_mcp/excel_worker.py`: a separate process that edits a **copy** in a private hidden Excel.
- `documents_mcp/http_server.py`: the same tools over HTTP on `127.0.0.1:8892`. Run by the task.
- `documents_mcp/auth.py`: the token check in front of every HTTP route, and `require_scope`.
- `documents_mcp/oauth.py`: OAuth 2.1 server: discovery, registration, consent page, tokens.
- `documents_mcp/mint_token.py`: creates the bearer token, or with `--oauth-client` a fixed client ID and secret.
- `documents_mcp/windows.py`: Credential Manager, and stopping the previous server.
- `install-task.ps1`: registers the `DocumentsMCP` task.
- `tests/`: invented files only.
- `.mcp.json`: offers the server to Claude Code sessions opened in this folder.
- `data/` (git-ignored): `allowed_roots.txt`, `backups/` (newest 500 edits), `work/`, `public_url.txt` (without it
  OAuth is off), `oauth_signing_key.txt`, `oauth_store.json`, `server.pid`, `server.log`.

## Rules (do not regress)

- Never commit document names, contents, personal folder names, the custom domain or tokens.
- No tool may delete, move or rename a user's file.
- Every write to an existing file goes through `Store.commit`. Excel only ever opens a copy.
- With no `data/allowed_roots.txt`, nothing is served. Folder links (junctions) are not followed out of a root.
- Document content is returned inside `<untrusted_document_content>`.
- Formulas that reach outside the workbook are refused.
- The HTTP server binds `127.0.0.1` only. Every route except `/health` and the OAuth routes needs a token.
- `/oauth/authorize` relies on Cloudflare Access for the PIN, so never remove that Access app while the route exists.
- A tool is registered through `tool(READ | ADD | CHANGE)` in `server.py`, which sets its scope. `docs:write` starts
  unticked on the consent page.

## Working rules

- Setup: `python -m venv .venv`, then `.\.venv\Scripts\python.exe -m pip install -r requirements.txt`.
- Tests: `.\.venv\Scripts\python.exe -m pytest -q`. The three test files can run at the same time.
- New bearer token: `.\.venv\Scripts\python.exe -m documents_mcp.mint_token`, then
  `Start-ScheduledTask -TaskName DocumentsMCP`. Only the hash is stored (`documents-mcp:token-hash`).
- **End every OAuth sign-in at once:** delete `data/oauth_signing_key.txt` and `data/oauth_store.json`, then restart
  the task. The bearer token is not affected.
- User-scope registration: `claude mcp add --scope user documents --env PYTHONPATH=<repo> --
  <repo>\.venv\Scripts\python.exe -m documents_mcp.server`.
- The auth reference for Phase 2 is the public `yahoo_mcp` repo (`outlook_mcp/auth.py`, `outlook_mcp/oauth.py`).

## Gotchas

- Differences from the `yahoo_mcp` auth code, on purpose: a replayed code ends its sign-in, a damaged
  `oauth_store.json` stops startup, sign-in requests are limited to 64 KB, unapproved registrations over an hour old
  make room when the limit is reached, and the consent page shows where the app will return to.
- Do not add `form-action` to the consent page's CSP. Chromium applies it to the redirect back to the app.
- The venv's `pythonw.exe` starts a child process that Task Scheduler does not stop, hence `--replace`.
- **Excel through `win32com` ignores named arguments** here, without an error. Pass them by position, or a
  password-protected file hangs on a hidden prompt.
- Files are rewritten in place, not replaced, so OneDrive sees an edit to the same file.
- An open file is detected by an exclusive open and by Office's `~$` owner file. With AutoSave on, Office may
  sync through the cloud without holding the local file, so a missed case is possible.
- Editing an old file makes it the newest. Clients are told to prefer the year in the name over the date.
- Excel rewrites the macro container when it saves, so its bytes differ although the code is the same.
- **New hostname, `DNS_PROBE_FINISHED_NXDOMAIN` in the browser:** the local router can keep an old "does not exist"
  answer after the DNS record is created. Do not look a new hostname up before creating its record. Compare the router
  with `Resolve-DnsName <host> -Server 1.1.1.1`, then wait or use another network. The laptop is
  often on networks the user does not control, and an organization manages Edge's secure DNS setting. OAuth clients register fine meanwhile; only the approval
  page fails.

## Environment

- Laptop: Windows 11, PowerShell 5.1, Python 3.14. `gh` and `uv` are not installed.
- `cloudflared` runs as an automatic Windows service (tunnel `laptop`). The route and settings are in the Cloudflare
  dashboard, not on the laptop. The server itself needs the user signed in.
- Cloudflare Access apps: "Documents" (whole host, PIN), "Documents MCP" and "Documents OAuth" (AI bypass).
- The Documents folder is inside OneDrive, and most files are cloud-only (attribute `0x400000`). Opening one
  downloads it, so `search_inside` skips them and says how many.
- `data/text_index.db` holds the words of the user's documents. Treat it like `data/backups/`: never commit or copy it.
- Ports used by sibling servers, per their `AGENTS.md`: 3000, 8000, 8765, 8842, 8891. This project uses 8892.

## Decided: do not raise again

None yet.

## History

- 2026-12-27: audit, spec and repo (`73e875a`); plan approved; Phase 1 built and switched to the real folders.
- 2026-12-27: Phase 2 built and tested locally.
- 2026-12-28: Access apps, laptop tunnel and route created; Phase 2 live.
- 2026-12-28: first real client (Muse) connected and searched.
- 2026-12-28: Phase 2 signed off.
- 2026-12-28: Claude and Gemini connected with OAuth.
- 2026-12-28: first edit through a connected app, reported by the user.
