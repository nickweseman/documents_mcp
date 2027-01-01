"""File access: allowed folders, search, and safe writes with backup and undo.

Every write to a user's file goes through `Store.commit`. Nothing here deletes, moves or renames one.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import time
import uuid
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import pywintypes
import win32con
import win32file

from mcp.server.mcpserver.exceptions import ToolError

from .text_index import TextIndex

WORD_EXT = {".docx"}
EXCEL_EXT = {".xlsx", ".xlsm"}
LEGACY_EXT = {".doc", ".xls", ".xlsb"}  # found by name, never opened
SKIP_DIRS = {"node_modules", "__pycache__", "venv", "dev-backup"}
CLOUD_ONLY = 0x400000  # FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS: opening the file downloads it
MAX_BYTES = 50 * 1024 * 1024
KEEP_BACKUPS = 500
STOPWORDS = {"the", "a", "an", "my", "our", "last", "latest", "newest", "recent", "file", "document",
             "doc", "spreadsheet", "to", "of", "for", "from"}


class DocError(ToolError):
    """A problem the client should read and act on."""


def digest(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()[:16]


def tokens(text: str) -> list[str]:
    text = re.sub(r"\bchristmas\b|\bx-mas\b", "xmas", text.lower())
    words = re.findall(r"[^\W_]+", text)
    return [w[:-1] if len(w) > 3 and w.endswith("s") and w != "xmas" else w for w in words]


@dataclass(frozen=True)
class Root:
    label: str
    path: Path


def load_roots(config: Path) -> list[Root]:
    """Read allowed folders, one per line, as `Label = C:\\folder`. No file means no access."""
    if not config.is_file():
        raise DocError(f"No allowed folders are set up. Create {config.name} in the server's data folder.")
    roots: list[Root] = []
    for raw in config.read_text(encoding="utf-8-sig").splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        label, sep, folder = line.partition("=")
        if not sep:
            raise DocError("Each allowed-folder line must look like: Label = C:\\folder")
        label = label.strip()
        path = Path(os.path.expandvars(folder.strip()))
        if not label or "/" in label or "\\" in label or not path.is_absolute():
            raise DocError(f"Invalid allowed-folder line for {label!r}.")
        if not path.is_dir():
            raise DocError(f"Allowed folder {label!r} does not exist on this computer.")
        if path.parent == path:
            raise DocError("A whole drive cannot be an allowed folder.")
        if label.lower() in {r.label.lower() for r in roots}:
            raise DocError(f"Allowed-folder label {label!r} is used twice.")
        roots.append(Root(label, path.resolve()))
    if not roots:
        raise DocError("The allowed-folders file is empty.")
    return roots


def _open_exclusive(path: Path, write: bool):
    """Open with no sharing, so the call fails while any other program has the file open."""
    access = win32con.GENERIC_READ | (win32con.GENERIC_WRITE if write else 0)
    for attempt in range(8):
        try:
            return win32file.CreateFile(str(path), access, 0, None, win32con.OPEN_EXISTING, 0, None)
        except pywintypes.error as exc:
            if exc.winerror == 5:
                raise DocError("The file is read-only, or this account may not change it.") from exc
            if exc.winerror != 32:
                raise DocError(f"Windows could not open the file: {exc.strerror}") from exc
            time.sleep(0.25)  # OneDrive holds files briefly while syncing
    raise DocError("The file is open in another program. Ask the user to close it, then try again.")


def _read_handle(handle) -> bytes:
    size = win32file.GetFileSize(handle)
    win32file.SetFilePointer(handle, 0, win32con.FILE_BEGIN)
    return bytes(win32file.ReadFile(handle, size)[1]) if size else b""


def _write_handle(handle, data: bytes) -> None:
    win32file.SetFilePointer(handle, 0, win32con.FILE_BEGIN)
    win32file.WriteFile(handle, data)
    win32file.SetEndOfFile(handle)
    win32file.FlushFileBuffers(handle)


class Store:
    def __init__(self, roots: list[Root], data_dir: Path):
        self.roots = roots
        self.backups = data_dir / "backups"
        self.work = data_dir / "work"
        self.index = data_dir / "text_index.db"

    # ---- paths ----

    def resolve(self, ref: str, must_exist: bool = True) -> Path:
        """Turn `Label/sub/file.docx` into a real path that is inside that allowed folder."""
        label, _, rel = ref.replace("\\", "/").strip().partition("/")
        root = next((r for r in self.roots if r.label.lower() == label.lower()), None)
        if root is None or not rel:
            raise DocError("Unknown path. Use a path exactly as find_documents returned it.")
        if ":" in rel or "\0" in rel:
            raise DocError("That path is not allowed.")
        path = (root.path / rel).resolve()
        if not path.is_relative_to(root.path) or path == root.path:
            raise DocError("That path is outside the allowed folders.")
        if path.name.startswith("~$"):
            raise DocError("That is a temporary Office file.")
        if must_exist and not path.is_file():
            raise DocError("That file does not exist. Use find_documents to get its current path.")
        return path

    def ref(self, path: Path) -> str:
        root = max((r for r in self.roots if path.is_relative_to(r.path)), key=lambda r: len(str(r.path)))
        return f"{root.label}/{path.relative_to(root.path).as_posix()}"

    def _walk(self):
        seen: set[str] = set()
        for root in self.roots:
            for folder, dirs, files in os.walk(root.path):
                dirs[:] = [d for d in dirs if not d.startswith(".") and d.lower() not in SKIP_DIRS
                           and not os.path.isjunction(os.path.join(folder, d))]
                for name in files:
                    ext = os.path.splitext(name)[1].lower()
                    if name.startswith("~$") or ext not in WORD_EXT | EXCEL_EXT | LEGACY_EXT:
                        continue
                    path = Path(folder, name)
                    key = str(path).lower()
                    if key in seen:
                        continue
                    seen.add(key)
                    try:
                        if path.is_symlink() and not self._inside(path):
                            continue
                        yield path, ext, path.stat()
                    except OSError:
                        continue

    def _inside(self, path: Path) -> bool:
        real = path.resolve()
        return any(real.is_relative_to(r.path) for r in self.roots)

    def find(self, query: str = "", kind: str = "any", limit: int = 15, text_of=None) -> dict:
        """Match words against folder and file names, newest first. `text_of` adds a content search."""
        wanted = [t for t in tokens(query) if t not in STOPWORDS]
        exts = {"word": WORD_EXT | {".doc"}, "excel": EXCEL_EXT | {".xls", ".xlsb"}}.get(kind)
        full, partial, skipped = [], [], 0
        index = TextIndex(self.index) if text_of and wanted else None
        for path, ext, stat in self._walk():
            if exts and ext not in exts:
                continue
            have = set(tokens(self.ref(path)))
            missing = [w for w in wanted if w not in have]
            cloud = bool(stat.st_file_attributes & CLOUD_ONLY)
            if index and ext not in LEGACY_EXT:  # also when the name already matches, so the index stays complete
                if cloud or stat.st_size > MAX_BYTES:
                    skipped += bool(missing)
                else:
                    try:
                        body = index.words(path, stat, lambda p: set(tokens(text_of(p))))
                        missing = [w for w in missing if w not in body]
                    except Exception:  # an unreadable file must not end the search
                        skipped += bool(missing)
            row = {
                "path": self.ref(path),
                "modified": datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M"),
                "editable": ext not in LEGACY_EXT,
                "stored": "cloud-only" if cloud else "on this computer",
            }
            if not missing:
                full.append((stat.st_mtime, row))
            elif len(missing) < len(wanted):
                partial.append((-len(missing), stat.st_mtime, row))
        if index:
            index.save(complete=exts is None)
        full.sort(key=lambda x: x[0], reverse=True)
        partial.sort(key=lambda x: x[:2], reverse=True)
        chosen = [r for _, r in full] or [r for _, _, r in partial]
        result = {"match": "all words" if full else "some words only" if partial else "none",
                  "total": len(chosen), "documents": chosen[: max(1, min(limit, 50))]}
        if text_of and skipped:
            result["not_searched_inside"] = f"{skipped} files (cloud-only, too large or unreadable)"
        return result

    # ---- reading and writing ----

    def read(self, path: Path) -> bytes:
        if path.stat().st_size > MAX_BYTES:
            raise DocError("That file is over 50 MB, which is more than this server will open.")
        try:
            return path.read_bytes()
        except PermissionError as exc:
            raise DocError("The file is locked by another program. Ask the user to close it.") from exc
        except OSError as exc:
            raise DocError("The file could not be read. If it is cloud-only, check that this computer is "
                           "online and OneDrive is running.") from exc

    def check_not_open(self, path: Path) -> None:
        """Word and Excel leave an owner file (~$name) beside a document that is open."""
        name = path.name
        if any((path.parent / f"~${n}").exists() for n in (name, name[1:], name[2:])):
            raise DocError("The file looks open in Word or Excel. Ask the user to close it, then try again. If "
                           "it is not open, a leftover hidden file starting with ~$ in that folder is the cause.")

    def commit(self, path: Path, before: bytes, after: bytes, summary: str) -> str:
        """Back up, then replace the content in place, but only if the file still equals `before`."""
        self.check_not_open(path)
        if before == after:
            raise DocError("That edit would not change anything.")
        handle = _open_exclusive(path, write=True)
        try:
            if _read_handle(handle) != before:
                raise DocError("The file changed while it was being edited. Read it again and retry.")
            backup_id = self._backup(path, before, after, summary)
            try:
                _write_handle(handle, after)
                if _read_handle(handle) != after:
                    raise OSError("read-back did not match")
            except Exception as exc:
                _write_handle(handle, before)
                self._mark(backup_id, "failed")
                raise DocError("Saving failed, so the original content was put back.") from exc
        finally:
            handle.Close()
        self._mark(backup_id, "applied")
        self._prune()
        return backup_id

    def create(self, ref: str, data: bytes) -> Path:
        path = self.resolve(ref, must_exist=False)
        if not path.parent.is_dir():
            raise DocError("That folder does not exist. Choose a folder that already exists.")
        try:
            with open(path, "xb") as f:  # "x" fails rather than overwrite
                f.write(data)
        except FileExistsError as exc:
            raise DocError("A file with that name already exists. Choose another name.") from exc
        except OSError as exc:
            raise DocError("Windows would not create a file with that name.") from exc
        return path

    # ---- backups ----

    def _backup(self, path: Path, before: bytes, after: bytes, summary: str) -> str:
        backup_id = f"{datetime.now():%Y%m%d-%H%M%S-%f}-{uuid.uuid4().hex[:6]}"
        folder = self.backups / backup_id
        folder.mkdir(parents=True)
        (folder / f"original{path.suffix.lower()}").write_bytes(before)
        (folder / "meta.json").write_text(json.dumps({
            "path": str(path), "before": digest(before), "after": digest(after),
            "summary": summary, "state": "pending",
        }, indent=2), encoding="utf-8")
        return backup_id

    def _mark(self, backup_id: str, state: str) -> None:
        file = self.backups / backup_id / "meta.json"
        meta = json.loads(file.read_text(encoding="utf-8"))
        meta["state"] = state
        file.write_text(json.dumps(meta, indent=2), encoding="utf-8")

    def _prune(self) -> None:
        folders = sorted(p for p in self.backups.iterdir() if p.is_dir())
        for old in folders[:-KEEP_BACKUPS]:
            shutil.rmtree(old, ignore_errors=True)

    def undo(self, path: Path) -> str:
        """Put back the content from before this server's latest edit. Repeating steps further back."""
        current = self.read(path)
        folders = sorted(self.backups.iterdir(), reverse=True) if self.backups.is_dir() else []
        for folder in folders:
            try:
                meta = json.loads((folder / "meta.json").read_text(encoding="utf-8"))
            except (OSError, ValueError):
                continue
            if meta["path"].lower() != str(path).lower() or meta["state"] not in ("applied", "pending"):
                continue
            if meta["after"] != digest(current):
                if meta["state"] == "pending":
                    continue  # interrupted before anything was written
                raise DocError("The file was changed after this server's last edit, so undoing would lose that "
                               "newer work. The user can use Version History in OneDrive or Office.")
            original = (folder / f"original{path.suffix.lower()}").read_bytes()
            self.check_not_open(path)
            handle = _open_exclusive(path, write=True)
            try:
                if _read_handle(handle) != current:
                    raise DocError("The file changed just now. Try again.")
                try:
                    _write_handle(handle, original)
                except Exception as exc:
                    _write_handle(handle, current)
                    raise DocError("Undo failed, so the file was left as it was.") from exc
            finally:
                handle.Close()
            self._mark(folder.name, "undone")
            return meta["summary"]
        raise DocError("This server has no edit of that file left to undo.")
