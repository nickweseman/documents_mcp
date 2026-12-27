# AGENTS.md

Self-hosted MCP server that gives the user's LLM clients read and write access to Word and Excel files in
allowed folders. It runs on a Windows laptop first and moves to the home PC later.

## Status (as of 2026-12-27)

- Audit done and `SPEC.md` drafted. **No server code exists.** No tests exist.
- The draft spec is awaiting the user's sign-off.

## Where work picks up next

1. Get answers to "Open questions" in `SPEC.md`, and sign-off on the design.
2. Build Phase 1 only (local stdio server on the laptop), then stop for sign-off.

## Layout

- `SPEC.md`: what, why, design, phases, approved decisions.
- `data/` (git-ignored, not created yet): allowed folders and backups of edited files.

## Rules (do not regress)

- Never commit document names, contents, personal folder names, the custom domain or tokens.
- Test only on invented files or copies until the user approves use on real files.
- No tool may delete, move or rename a user's file.

## Working rules

- The auth reference is the public `yahoo_mcp` repo (`outlook_mcp/auth.py` and `outlook_mcp/oauth.py`).

## Environment

- Laptop: Windows 11, PowerShell 5.1, Python 3.14. `gh`, `uv` and `cloudflared` are not installed.
- The Documents folder is inside OneDrive, and most files are cloud-only. Check for the cloud-only attribute
  (`0x400000`) before a bulk scan, because opening a file downloads it.
- Ports used by sibling servers, per their `AGENTS.md`: 3000, 8000, 8765, 8842, 8891. This project plans 8892.

## Decided: do not raise again

None yet.

## History

- 2026-12-27: audit, draft spec, repo files.
