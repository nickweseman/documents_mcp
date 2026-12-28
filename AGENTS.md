# AGENTS.md

Self-hosted MCP server that gives the user's LLM clients read and write access to Word and Excel files in
allowed folders. It runs on a Windows laptop first and moves to the home PC later.

## Status (as of 2026-12-27)

- **Phase 1 (local stdio server) is done and in use on the laptop** (built in `577000e`). Nothing is exposed to the
  internet. The user had no time to check it and said on 2026-12-27 to assume it worked, so the agent ran the
  acceptance request on a copy through a real Claude Code connection: right list, right section, saved.
- Tests: 37 pass (28 files and Word, 9 Excel), on the laptop with Python 3.14, Word and Excel installed.
- Also checked on 2026-12-27, on copies of real files:
  - The acceptance request, over stdio with the `.mcp.json` command, added the item to the right section. Word
    opened the result with matching font, color and bullet and the same page count. Undo restored the exact bytes.
  - A 2.4 MB workbook with macros and pivots kept its sheets, pivots, drawings, comments and formula count, and
    the source of all 26 macro modules was identical. It took about 4 seconds.
- **Not verified:** the user's own check in Word, any edit to a real file, editing while OneDrive syncs, and
  behavior when a file is open with AutoSave on (see Gotchas).
- `data/allowed_roots.txt` on the laptop now lists the two real folders. Search was checked against them.
- The server is registered at user scope as `documents`, so every Claude Code session on the laptop has it.

## Where work picks up next

Phase 2: HTTP, dual auth, tunnel and Access on the laptop. `SPEC.md` has the exit criteria. `cloudflared` must be
installed first.

## Layout

- `documents_mcp/server.py`: the nine tools and the instructions clients see.
- `documents_mcp/store.py`: allowed folders, search, exclusive in-place writes, backups, undo.
- `documents_mcp/word.py`: `.docx` paragraphs, sections and edits.
- `documents_mcp/excel.py`: reads with `openpyxl`; runs `excel_worker.py` for edits.
- `documents_mcp/excel_worker.py`: a separate process that edits a **copy** in a private hidden Excel.
- `tests/`: invented files only.
- `.mcp.json`: offers the server to Claude Code sessions opened in this folder.
- `data/` (git-ignored): `allowed_roots.txt`, `backups/` (newest 500 edits), `work/`.

## Rules (do not regress)

- Never commit document names, contents, personal folder names, the custom domain or tokens.
- No tool may delete, move or rename a user's file.
- Every write to an existing file goes through `Store.commit`. Excel only ever opens a copy.
- With no `data/allowed_roots.txt`, nothing is served. Folder links (junctions) are not followed out of a root.
- Document content is returned inside `<untrusted_document_content>`.
- Formulas that reach outside the workbook are refused.

## Working rules

- Setup: `python -m venv .venv`, then `.\.venv\Scripts\python.exe -m pip install -r requirements.txt`.
- Tests: `.\.venv\Scripts\python.exe -m pytest -q`. The two test files can run at the same time.
- User-scope registration: `claude mcp add --scope user documents --env PYTHONPATH=<repo> --
  <repo>\.venv\Scripts\python.exe -m documents_mcp.server`.
- The auth reference for Phase 2 is the public `yahoo_mcp` repo (`outlook_mcp/auth.py`, `outlook_mcp/oauth.py`).

## Gotchas

- **Excel through `win32com` ignores named arguments** here, without an error. Pass them by position, or a
  password-protected file hangs on a hidden prompt.
- Files are rewritten in place, not replaced, so OneDrive sees an edit to the same file.
- An open file is detected by an exclusive open and by Office's `~$` owner file. With AutoSave on, Office may
  sync through the cloud without holding the local file, so a missed case is possible.
- Editing an old file makes it the newest. Clients are told to prefer the year in the name over the date.
- Excel rewrites the macro container when it saves, so its bytes differ although the code is the same.

## Environment

- Laptop: Windows 11, PowerShell 5.1, Python 3.14. `gh`, `uv` and `cloudflared` are not installed.
- The Documents folder is inside OneDrive, and most files are cloud-only (attribute `0x400000`). Opening one
  downloads it, so `search_inside` skips them and says how many.
- Ports used by sibling servers, per their `AGENTS.md`: 3000, 8000, 8765, 8842, 8891. This project plans 8892.

## Decided: do not raise again

None yet.

## History

- 2026-12-27: audit, spec and repo (`73e875a`); plan approved; Phase 1 built and switched to the real folders.
