# SPEC.md: documents_mcp

Status: **approved 2026-12-27.** Phases 1 and 2 are done; Phase 3 is next.

## What and why

An MCP server that lets the user's LLM clients read and edit their Word and Excel files. It runs on the
laptop first and moves to the home PC later.

**Acceptance test:** saying "add turn off the lights to the last xmas packing list" adds one item to the
right document, formatted like the items around it, with everything else in the file unchanged.

## What the audit found (2026-12-27, laptop)

- The Windows Documents folder is redirected into OneDrive.
- **The packing lists are not in Documents.** They are in a different OneDrive folder, so the server needs
  more than one allowed folder.
- Several files match "xmas packing list", so picking "the last one" needs name, date and content together.
- Most files are OneDrive cloud-only on the laptop. Reading one downloads it.
- The one packing list stored locally is a two-column Word document made mostly of numbered or bulleted
  paragraphs. It has no tables or checkbox controls. The other lists have not been inspected.
- Some workbooks have macros, pivot tables and drawings. Libraries that rewrite the whole file can damage
  these.
- Word and Excel are both installed on the laptop.
- Python 3.14 is installed on the laptop; the reference server uses 3.12 on the PC. `cloudflared` is not
  installed on the laptop.

## Proposed design

- **Python**, with the same stack and auth design as the reference server, `yahoo_mcp`.
- **Allowed folders** come from the git-ignored `data/allowed_roots.txt`. With no file, nothing is served.
  Paths are resolved before checking, so `..`, links and absolute paths cannot escape.
- **Word (`.docx`)** is edited by changing only `word/document.xml` inside the file; every other part is
  copied unchanged. A new item copies the formatting and list settings of its neighbor.
- **Excel (`.xlsx`, `.xlsm`)** is read with `openpyxl` and written through a private, hidden Excel instance
  with macros disabled, so pivots, macros and drawings survive.
- **Old formats (`.doc`, `.xls`, `.xlsb`)** can be found by name, but not opened, in version 1.
- **Every write:** back up the file to `data/backups/` first, refuse if the file is open or changed since it
  was read, save, then reopen to verify. The result says exactly what changed.
- **Document text is untrusted data** and is labelled that way in results.

### Tools

| Tool | Scope | Purpose |
|---|---|---|
| `find_documents` | `docs:read` | Search names (and optionally text), newest first, with folder and date |
| `read_document` | `docs:read` | Word text with paragraph numbers and headings |
| `read_workbook` | `docs:read` | Sheet names, or a cell range |
| `add_list_item` | `docs:write` | Add an item to a Word list, optionally under a heading or after an item |
| `edit_document` | `docs:write` | Replace or remove specific paragraphs |
| `write_cells` | `docs:write` | Set cells |
| `append_row` | `docs:write` | Add a row after the last used row |
| `create_document` | `docs:write` | New Word or Excel file; never overwrites |
| `undo_last_change` | `docs:write` | Restore the backup, if the file has not changed since |

There is no tool to delete, move or rename a file.

If the best match is unclear, the client is told to show the candidates and ask rather than guess.

## Phases

### Phase 1: works on the laptop, in local clients
Local (stdio) server with the tools above, for Claude on the laptop. Nothing is exposed to the internet.

Exit criteria:
- Tests pass against invented files, including path escape, open file, changed file, backup and undo.
- A pivot-and-macro workbook still opens correctly in Excel after an edit.
- The user runs the acceptance test on a **copy** of a real packing list and checks it in Word.
- The user then approves use on the real files.

### Phase 2: reachable at the custom domain, still on the laptop
Streamable HTTP on `127.0.0.1:8892` with dual auth (bearer token and OAuth 2.1), a Cloudflare Tunnel for the
laptop, the three standard Access apps, and a scheduled task. It works only while the laptop is on, awake
and signed in.

Exit criteria: the MCP auth checklist in the global rules, checked from outside, plus a real connection
confirmed by the user.

### Phase 3: move to the home PC
Clone, create `data/allowed_roots.txt` for the PC, mint a new token, register the task, and move the
hostname's route to the PC tunnel. Remove the laptop's route only after the PC is verified. The two computers
never serve the hostname at the same time.

## Approved decisions

- 2026-12-27: public GitHub repo, default branch `master`, served at the custom domain, following the same
  conventions as the other projects.
- 2026-12-27: plan approved.
- 2026-12-27: allowed folders are Documents and the one lists folder, not all of OneDrive.
- 2026-12-27: Phase 2 runs on the laptop while the user is away, instead of waiting for the PC. It starts after
  the user has checked Phase 1.
- 2026-12-27: the user skipped their own Phase 1 check ("assume that worked"); real folders switched on.
- 2026-12-28: the user approved the hostname, the three Access apps, a separate laptop tunnel and its route.
- 2026-12-28: Phase 2 signed off.
