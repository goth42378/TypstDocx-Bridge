"""Per-job memory and optional content-addressed storage for rendered resources."""

from __future__ import annotations

import hashlib
import os
import sqlite3
from collections import Counter
from pathlib import Path


def fingerprint(*parts: bytes | str) -> str:
    digest = hashlib.sha256()
    for part in parts:
        data = part.encode("utf-8") if isinstance(part, str) else part
        digest.update(len(data).to_bytes(8, "big"))
        digest.update(data)
    return digest.hexdigest()


def file_digest(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def font_fingerprint():
    # DirEntry reuses the Windows directory enumeration metadata. A separate
    # stat syscall per font can dominate a warm run on machines with many fonts.
    folders = [Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"]
    if os.environ.get("LOCALAPPDATA"):
        folders.append(Path(os.environ["LOCALAPPDATA"]) / "Microsoft/Windows/Fonts")
    files = []
    for directory in folders:
        if not directory.is_dir():
            continue
        with os.scandir(directory) as items:
            for entry in items:
                if entry.is_file():
                    meta = entry.stat()
                    files.append((entry.path, meta.st_size, meta.st_mtime_ns))
    return fingerprint(repr(sorted(files)))


class Resources:
    """Cache immutable conversion products, never a former DOCX or directory path."""

    def __init__(self, cache_dir: Path | None):
        self.memory: dict[tuple[str, str], bytes] = {}
        self.stats: Counter[str] = Counter()
        self.db = None
        self.cache_dir = cache_dir
        if cache_dir:
            cache_dir.mkdir(parents=True, exist_ok=True)
            db = cache_dir / "typstdocx-resources-v1.sqlite"
            if any(
                p.is_symlink() or (p.exists() and p.stat().st_nlink > 1)
                for p in [db, *[db.with_name(db.name + ext) for ext in ("-journal", "-wal", "-shm")]]
            ):
                raise ValueError("Refusing a linked resource database")
            self.db = sqlite3.connect(db, timeout=15)
            self.db.execute("PRAGMA trusted_schema = OFF")
            self.db.execute(
                "CREATE TABLE IF NOT EXISTS resources (kind TEXT, k TEXT, "
                "content BLOB NOT NULL, sha256 TEXT NOT NULL, PRIMARY KEY (kind, k))"
            )
            self.db.commit()

    def get(self, kind: str, key: str) -> bytes | None:
        data = self.memory.get((kind, key))
        if data is not None:
            return data
        if self.db is not None:
            row = self.db.execute(
                "SELECT content,sha256 FROM resources WHERE kind=? AND k=?", (kind, key)
            ).fetchone()
            if row:
                data, checksum = row
                if isinstance(data, bytes) and data and hashlib.sha256(data).hexdigest() == checksum:
                    self.memory[kind, key] = data
                    self.stats[kind + "_disk_hits"] += 1
                    return data
                self.stats[kind + "_invalid"] += 1
        return None

    def put(self, kind: str, key: str, data: bytes):
        self.memory[kind, key] = data
        if self.db is not None:
            self.db.execute(
                "INSERT OR REPLACE INTO resources VALUES (?,?,?,?)",
                (kind, key, data, hashlib.sha256(data).hexdigest()),
            )
        self.stats[kind + "_built"] += 1

    def flush(self):
        if self.db is not None:
            self.db.commit()

    def close(self):
        if self.db is not None:
            self.db.commit()
            self.db.close()
            self.db = None
