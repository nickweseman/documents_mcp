"""The words of each file, saved so that searching inside files does not open every file again.

It lives in the git-ignored data folder and is only a cache: deleting it costs one slow search. A file is read again when its
size or modified time changes.
"""

from __future__ import annotations

import sqlite3
from contextlib import closing
from pathlib import Path

VERSION = 1  # raise it when `tokens` changes, so saved words are rebuilt


class TextIndex:
    def __init__(self, path: Path):
        self.path = path
        self.saved: dict[str, tuple[int, int, str]] = {}
        self.new: dict[str, tuple[int, int, str]] = {}
        self.seen: set[str] = set()
        try:
            with closing(self._open()) as db:
                self.saved = {p: (m, s, w) for p, m, s, w in db.execute("SELECT path, mtime, size, words FROM files")}
        except (sqlite3.Error, OSError):
            pass  # a cache that cannot be read only makes this search slower

    def _open(self) -> sqlite3.Connection:
        db = sqlite3.connect(self.path, timeout=2)
        if db.execute("PRAGMA user_version").fetchone()[0] != VERSION:
            db.execute("DROP TABLE IF EXISTS files")
            db.execute(f"PRAGMA user_version = {VERSION}")
        db.execute("CREATE TABLE IF NOT EXISTS files (path TEXT PRIMARY KEY, mtime INTEGER, size INTEGER, words TEXT)")
        db.commit()
        return db

    def words(self, path: Path, stat, read) -> set[str]:
        """The file's words, from the cache or from `read(path)`. An unreadable file raises and is not saved."""
        key = str(path)
        self.seen.add(key)
        hit = self.saved.get(key)
        if hit is None or hit[:2] != (stat.st_mtime_ns, stat.st_size):
            hit = self.new[key] = (stat.st_mtime_ns, stat.st_size, " ".join(sorted(read(path))))
        return set(hit[2].split(" "))

    def save(self, complete: bool) -> None:
        """Keep what was read. After a complete walk, also forget files that are gone or no longer allowed."""
        gone = self.saved.keys() - self.seen if complete else set()
        if not self.new and not gone:
            return
        try:
            with closing(self._open()) as db, db:
                db.executemany("INSERT OR REPLACE INTO files VALUES (?, ?, ?, ?)", [(k, *v) for k, v in self.new.items()])
                db.executemany("DELETE FROM files WHERE path = ?", [(k,) for k in gone])
        except (sqlite3.Error, OSError):
            pass
