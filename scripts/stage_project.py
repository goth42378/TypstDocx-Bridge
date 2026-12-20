#!/usr/bin/env python3
"""Copy a static Typst dependency closure without writing to the source tree."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import os
import shutil

from preflight_typst import strip_line_comment
from collections import deque
from pathlib import Path


PATH_PATTERNS = (
    re.compile(r'#(?:import|include)\s*["\']([^"\']+)["\']'),
    re.compile(r'\b(?:image|read|csv|json|yaml|bibliography|result-figure|side-view)\s*\(\s*["\']([^"\']+)["\']'),
)


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def resolve_dependency(raw: str, owner: Path, root: Path) -> Path | None:
    if raw.startswith("@") or "://" in raw:
        return None
    candidate = root / raw.lstrip("/\\") if raw.startswith(("/", "\\")) else owner.parent / raw
    try:
        resolved = candidate.resolve(strict=True)
    except FileNotFoundError:
        return None
    try:
        resolved.relative_to(root)
    except ValueError as exc:
        raise ValueError(f"Dependency escapes source root: {raw} from {owner}") from exc
    return resolved


def discover(root: Path, entry: Path, extras=()) -> tuple[list[Path], list[dict[str, str]]]:
    queue: deque[Path] = deque([entry, *extras])
    seen: set[Path] = set()
    missing: list[dict[str, str]] = []

    while queue:
        current = queue.popleft().resolve()
        if not current.is_relative_to(root) or not current.is_file():
            raise ValueError(f"Dependency missing or outside source: {current}")
        if current in seen:
            continue
        seen.add(current)
        if current.suffix.lower() != ".typ":
            continue
        text = "\n".join(strip_line_comment(line) for line in current.read_text(encoding="utf-8-sig").splitlines())
        # Statically evaluate only the known (directory + file + extension)
        # wrapper. Never take an entire figures directory for one named plot.
        for macro, filename in re.findall(r'#(revision-figure|coupling-figure)\(\s*"([^"]+)"', text):
            for imp in re.finditer(r'#import\s*"([^"]+)"\s*:\s*([^\n]+)', text):
                if macro not in imp[2]:
                    continue
                definition = resolve_dependency(imp[1], current, root)
                if definition is None:
                    continue
                src = definition.read_text(encoding="utf-8-sig")
                fmt = re.search(r'image\(\s*"([^"]+)"\s*\+\s*file\s*\+\s*"(\.[A-Za-z]+)"', src)
                if not fmt:
                    continue
                raw = fmt[1] + filename + fmt[2]
                resolved = resolve_dependency(raw, definition, root)
                if resolved is None:
                    missing.append({"owner": str(current.relative_to(root)), "path": raw})
                else:
                    queue.append(resolved)

        for pattern in PATH_PATTERNS:
            for match in pattern.finditer(text):
                if re.match(r'\s*\+', text[match.end():]):
                    continue
                raw = match.group(1)
                resolved = resolve_dependency(raw, current, root)
                if resolved is None:
                    if not raw.startswith("@") and "://" not in raw:
                        missing.append({"owner": str(current.relative_to(root)), "path": raw})
                    continue
                if resolved.is_dir():
                    queue.extend(path for path in resolved.rglob("*") if path.is_file())
                else:
                    queue.append(resolved)

    return sorted(seen), missing


def _long(path: Path) -> str:
    value = str(path)
    if os.name == "nt" and not value.startswith("\\\\?\\") and len(value) >= 230:
        return "\\\\?\\UNC\\" + value[2:] if value.startswith("\\\\") else "\\\\?\\" + value
    return value


def stage_project(root: Path, entry: Path, destination: Path, extras=()) -> dict:
    root = root.resolve(strict=True)
    entry = (root / entry).resolve(strict=True)
    destination = destination.resolve()
    try:
        entry.relative_to(root)
    except ValueError as exc:
        raise ValueError(f"Entry is outside source root: {entry}") from exc
    if destination == root or root in destination.parents:
        raise ValueError("Destination must not be inside the read-only source tree")
    if destination.exists():
        raise ValueError(f"Destination already exists: {destination}")

    files, missing = discover(root, entry, tuple(root / p for p in extras))
    before = {
        path: {"sha256": sha256(path), "size": path.stat().st_size, "mtime_ns": path.stat().st_mtime_ns}
        for path in files
    }

    destination.mkdir(parents=True, exist_ok=False)
    records: list[dict[str, object]] = []
    for source_path in files:
        relative = source_path.relative_to(root)
        target_path = destination / relative
        Path(_long(target_path.parent)).mkdir(parents=True, exist_ok=True)
        shutil.copy2(_long(source_path), _long(target_path))
        record = {"path": relative.as_posix(), **before[source_path]}
        records.append(record)

    changed = []
    for source_path, snapshot in before.items():
        current = {
            "sha256": sha256(source_path),
            "size": source_path.stat().st_size,
            "mtime_ns": source_path.stat().st_mtime_ns,
        }
        if current != snapshot:
            changed.append(str(source_path))
    if changed:
        raise ValueError("Source files changed during staging: " + ", ".join(changed))

    manifest = {
        "source_root": str(root),
        "entry": str(entry.relative_to(root)).replace("\\", "/"),
        "copied_files": records,
        "missing_static_dependencies": missing,
        "source_mutation_check": "passed",
    }
    (destination / "export-manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return manifest


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source-root", required=True, type=Path)
    parser.add_argument("--entry", required=True, help="Entry path relative to source root")
    parser.add_argument("--destination", required=True, type=Path)
    args = parser.parse_args()

    root = args.source_root.resolve(strict=True)
    entry = (root / args.entry).resolve(strict=True)
    destination = args.destination.resolve()
    manifest = stage_project(root, entry, destination)
    print(f"Copied {len(manifest['copied_files'])} files to {destination}")
    print(f"Missing static dependencies: {len(manifest['missing_static_dependencies'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
