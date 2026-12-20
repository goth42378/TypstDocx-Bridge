"""Source selection, read-only snapshots, tool discovery and job isolation."""

from __future__ import annotations

from collections import Counter
from datetime import datetime
import json
import os
from pathlib import Path
import re
import shutil
import sys

import build_docx as b
import front_matter
from nwpu_template import GUIDE_NAME, GUIDE_SHA256
from resource_cache import file_digest, fingerprint
from stage_project import stage_project
from thesis_source import Edition, Reader, check_edition
from verify_source_manifest import verify_manifest

SCRIPTS = Path(__file__).resolve().parent
SKILL = SCRIPTS.parent


def check_locations(roots, work, output=None, cache=None, *, resume=False):
    protected = [r.resolve(strict=True) for r in (*roots, SKILL)]
    for item in (work, output, cache):
        if item is None:
            continue
        if any(item.resolve().is_relative_to(r) for r in protected):
            raise ValueError("Work, output and cache must be outside source and skill: " + str(item))
    if resume:
        if not work.is_dir():
            raise ValueError("No prepared work directory")
    elif work.exists():
        raise ValueError("Use a fresh --work-dir, or --mode finish on a prepared job")
    if cache and (work.is_relative_to(cache) or cache.is_relative_to(work)):
        raise ValueError("Cache and per-run work must be separate")
    if output:
        if output.suffix.lower() != ".docx" or output.exists() or output.is_symlink():
            raise ValueError("Choose a new .docx output, existing files are never replaced: " + str(output))
        if output.is_relative_to(work) or (cache and output.is_relative_to(cache)):
            raise ValueError("Delivery path must be outside the job and cache folders")


def resolve_guide(requested):
    name = requested or os.environ.get("TYPSTDOCX_GUIDE")
    if name:
        path = Path(name).expanduser().resolve(strict=True)
    else:
        files = [
            p
            for p in (Path.home() / "Downloads").glob(GUIDE_NAME + "*.docx")
            if p.is_file() and file_digest(p) == GUIDE_SHA256
        ]
        if not files:
            raise ValueError("Verified local 2025 Word guide not found. Supply --guide or TYPSTDOCX_GUIDE")
        path = min(files, key=lambda p: (p.name != GUIDE_NAME + ".docx", p.name)).resolve()
    if file_digest(path) != GUIDE_SHA256:
        raise ValueError("Unverified 2025 guide revision. No substitute template will be used.")
    return path


def tool(name, given, candidates):
    name_env = "TYPSTDOCX_" + name.upper()
    path = given or os.environ.get(name_env)
    if path:
        return Path(path).expanduser().resolve(strict=True)
    for item in candidates:
        if item and Path(item).is_file():
            return Path(item).resolve()
    raise ValueError("Cannot find " + name + ". Supply --" + name + " or " + name_env)


def configure(args, *, full, has_svg):
    def version(p):
        return tuple(map(int, re.findall(r"\d+", p.parents[1].name.split("-win32")[0])))

    extensions = Path.home() / ".vscode/extensions"
    installed = sorted(
        extensions.glob("myriad-dreamin.tinymist-*/out/tinymist.exe"), key=version, reverse=True
    )
    args.tinymist = tool("tinymist", args.tinymist, [shutil.which("tinymist"), *installed])
    if not full:
        return
    offices = [
        Path(p) / "Microsoft Office" / folder / "MML2OMML.XSL"
        for p in [os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles")]
        if p
        for folder in ("root/Office16", "Office16")
    ]
    args.mml2omml = tool("mml2omml", args.mml2omml, offices)
    if has_svg:
        node = Path(sys.executable).parent.parent / "node"
        args.node = tool("node", args.node, [node / "bin/node.exe", node / "bin/node", shutil.which("node")])
        paths = [p for p in os.environ.get("NODE_PATH", "").split(os.pathsep) if p]
        for parent in (args.node.parent.parent, args.node.parent, SKILL):
            modules = parent / "node_modules"
            if (modules / "sharp/package.json").is_file() and str(modules) not in paths:
                paths.append(str(modules))
        if paths:
            os.environ["NODE_PATH"] = os.pathsep.join(paths)
    args.svg_script = SCRIPTS / "svg_to_png.mjs"


def source_parts(args):
    if args.part:
        if args.entry or args.source_root:
            raise ValueError("Use --part alone, or one --source-root with --entry")
        parts = args.part
    elif args.entry and args.source_root:
        parts = [(args.source_root, args.entry)]
    else:
        raise ValueError("Specify --source-root ROOT --entry RELATIVE.typ, or repeat --part ROOT ENTRY")
    result = []
    for folder, relative in parts:
        root = Path(folder).resolve(strict=True)
        entry = (root / relative).resolve(strict=True)
        if (
            not root.is_dir()
            or not entry.is_relative_to(root)
            or not entry.is_file()
            or entry.suffix.lower() != ".typ"
        ):
            raise ValueError("Invalid Typst entry: " + str(entry))
        part = (root, entry.relative_to(root))
        if part in result:
            raise ValueError("Duplicate part: " + str(entry))
        result.append(part)
    return result


def combine(combined, other):
    offset = len(combined.blocks)
    combined.blocks.extend(other.blocks)
    combined.sources.extend(other.sources)
    combined.bibliographies.extend(other.bibliographies)
    combined.groups.extend((a + offset, b + offset) for a, b in other.groups)
    combined.composites.extend(other.composites)


def _front(entry, stage, populate):
    front = front_matter.read_front_matter(entry, include_contents=populate) or {}
    if front.get("degree", "doctor") != "doctor" or front.get("track", "academic") != "academic":
        raise ValueError("This layout is for academic doctoral dissertations only")
    if not populate:
        return {}
    if not front.get("info"):
        raise ValueError("No static front matter found in the selected entry")
    if front.get("anonymous"):
        raise ValueError("Anonymous edition: use the default blank front pages")
    front_matter.enrich_major_translation(front, stage)
    for key in ("abstract", "abstract-en"):
        abstract = front.get(key, {})
        if not isinstance(abstract, dict) or not isinstance(abstract.get("content", ""), str):
            raise ValueError("Expected static abstract content")
        if not isinstance(abstract.get("keywords", []), list) or not all(
            isinstance(k, str) for k in abstract.get("keywords", [])
        ):
            raise ValueError("Expected static keywords")
    return front


def assemble(args, parts, report):
    combined = Edition()
    data = {}
    first = args.start_chapter
    if args.populate_front_matter and len(parts) > 1:
        raise ValueError("A single assembly entry is needed to fill front matter")
    fallbacks = []
    next_number = None
    for n, (root, entry) in enumerate(parts, 1):
        stage = args.work_dir / f"s{n}"
        extras = []
        default = Path("template/bib/graduate.bib")
        if args.bib:
            extras = [Path(p) for p in args.bib if (root / p).is_file()]
        elif (root / default).is_file():
            extras = [default]
        manifest = stage_project(root, entry, stage, extras)
        mp = stage / "export-manifest.json"
        records = manifest["copied_files"]
        files = {row["path"].replace("\\", "/"): row for row in records}
        report["parts"].append(
            dict(
                root=str(root),
                entry=entry.as_posix(),
                files=len(files),
                manifest=mp.relative_to(args.work_dir).as_posix(),
                sha256=file_digest(mp),
            )
        )
        if manifest["missing_static_dependencies"]:
            raise ValueError(
                "Missing source dependencies: " + str(manifest["missing_static_dependencies"][:4])
            )
        entry_path = stage / entry
        data = _front(entry_path, stage, args.populate_front_matter)
        ed = Reader(stage).read(entry_path)
        if n == 1:
            first = first if first is not None else (ed.heading_start or 1)
            next_number = first
        if ed.heading_start is not None and ed.heading_start != next_number:
            raise ValueError(f"Entry starts at chapter {ed.heading_start}, expected {next_number}: {entry}")
        next_number += sum(bk.kind == "heading" and bk.level == 1 for bk in ed.blocks)
        if not ed.bibliographies and any(
            "@" in x.text or "@" in x.caption or any("@" in v for row in x.rows for v in row)
            for x in ed.blocks
        ):
            fallbacks.extend(stage / (root / p).resolve().relative_to(root) for p in extras)
        composite_ids = {id(block) for block, _, _ in ed.composites}
        for block in ed.blocks:
            if block.kind == "figure" and id(block) not in composite_ids:
                block.rendered = b.figure_source(block, stage)
        for path in dict.fromkeys([entry_path, *ed.sources]):
            rel = path.relative_to(stage).as_posix()
            row = files[rel]
            report["contents"].append(
                dict(
                    part=n,
                    path=rel,
                    sha256=row["sha256"],
                    modified=datetime.fromtimestamp(row["mtime_ns"] / 1e9)
                    .astimezone()
                    .isoformat(timespec="seconds"),
                )
            )
        combine(combined, ed)
    if args.bib:
        if any(not any((root / p).is_file() for root, _ in parts) for p in args.bib):
            raise ValueError("Cannot find the requested --bib inside selected source roots")
        combined.bibliographies = [
            args.work_dir / f"s{n}" / (root / p).resolve().relative_to(root)
            for n, (root, _) in enumerate(parts, 1)
            for p in args.bib
            if (root / p).is_file()
        ]
    elif fallbacks:
        combined.bibliographies.extend(fallbacks)
    combined.bibliographies = list(dict.fromkeys(combined.bibliographies))
    info = check_edition(combined, first)
    if args.expect_chapters:
        m = re.fullmatch(r"([1-9]\d*)(?:-([1-9]\d*))?", args.expect_chapters)
        if not m or first != int(m[1]) or next_number - 1 != int(m[2] or m[1]):
            raise ValueError(f"Expected chapters {args.expect_chapters}, found {first}-{next_number-1}")
    info["block_counts"] = dict(Counter(blk.kind for blk in combined.blocks))
    info["editable_math"] = sum(1 for _ in b.expressions(combined.blocks))
    info["numbered_equations"] = [
        blk.number for blk in combined.blocks if blk.kind == "equation" and blk.numbered
    ]
    info["toc_count"] = (
        2
        + sum(blk.kind in ("heading", "back_heading") for blk in combined.blocks)
        + int(bool(info["citation_keys"]))
    )
    info["table_numbers"] = [blk.number for blk in combined.blocks if blk.kind == "table"]
    info["figure_numbers"] = [blk.number for blk in combined.blocks if blk.kind == "figure"]
    info["bibliography_files"] = [p.relative_to(args.work_dir).as_posix() for p in combined.bibliographies]
    info["front"] = "filled" if data else "blank"
    for chapter in info["chapters"]:
        selected = [
            block
            for block in combined.blocks
            if block.chapter == chapter["number"] and block.kind != "back_heading"
        ]
        chapter["blocks"] = dict(Counter(block.kind for block in selected))
        paths = list(dict.fromkeys(block.source.relative_to(args.work_dir).as_posix() for block in selected))
        chapter["inputs"] = [
            idx for idx, row in enumerate(report["contents"]) if f"s{row['part']}/{row['path']}" in paths
        ]
    report["preflight"] = info
    report["source_fingerprint"] = fingerprint(*(part["sha256"] for part in report["parts"]))
    if args.compare_to:
        old = json.loads(args.compare_to.read_text(encoding="utf-8-sig"))
        report["changes"] = compare_sources(old, report)
    return combined, data, first


def compare_sources(old, current):
    """Summarize content deltas by original path. A different root is significant."""

    def inventory(data):
        if not data.get("parts") or not data.get("contents"):
            raise ValueError("Expected a previous conversion report with source paths")
        return {
            (Path(data["parts"][item["part"] - 1]["root"]) / item["path"]).as_posix(): item["sha256"]
            for item in data["contents"]
        }

    before = inventory(old)
    now = inventory(current)
    return dict(
        changed=sorted(k for k in now.keys() & before.keys() if now[k] != before[k]),
        added=sorted(now.keys() - before.keys()),
        removed=sorted(before.keys() - now.keys()),
        same_snapshot=old.get("source_fingerprint") == current["source_fingerprint"],
    )


def verify_sources(report, work):
    results = []
    for part in report["parts"]:
        path = (work / part["manifest"]).resolve(strict=True)
        if not path.is_relative_to(work) or file_digest(path) != part["sha256"]:
            raise ValueError("Staging manifest changed: " + str(path))
        check = verify_manifest(path)
        results.append(check)
    report["source_verification"] = results
    if not results or not all(r["status"] == "passed" for r in results):
        raise ValueError("Source or staged file changed. Prepare a fresh job.")
    if file_digest(Path(report["guide"]["path"])) != GUIDE_SHA256:
        raise ValueError("Template changed during export")
