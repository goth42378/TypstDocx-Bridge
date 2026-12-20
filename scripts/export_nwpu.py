#!/usr/bin/env python3
"""NWPU academic doctorate: static Typst sources to a verified native 2025 Word file."""
from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import time
import uuid

import build_docx as b
import nwpu_job as job
from nwpu_audit import audit_draft, verify_word
from nwpu_template import GUIDE_SHA256
from nwpu_writer import Writer
from publish_docx import publish
from resource_cache import Resources, file_digest, fingerprint
from typst_assets import bibliography, composites

VERSION = "0.5.0"
DRAFT = "preview-unrefreshed.docx"
REPORT = "conversion-report.json"


def arguments():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--version", action="version", version=VERSION)
    ap.add_argument(
        "--mode",
        choices=("check", "prepare", "finish", "final"),
        default="final",
        help="check sources only, prepare an unrefreshed preview, finish that job in Word, or final (both)",
    )
    ap.add_argument(
        "--work-dir",
        required=True,
        type=Path,
        help="fresh job folder outside sources, or prepared job for finish",
    )
    ap.add_argument("--output", type=Path, help="new .docx for final/finish only")
    ap.add_argument("--source-root", type=Path)
    ap.add_argument("--entry", type=Path)
    ap.add_argument(
        "--part",
        nargs=2,
        metavar=("ROOT", "ENTRY"),
        action="append",
        help="repeat to assemble independent chapter trees, in order",
    )
    ap.add_argument(
        "--compare-to", type=Path, help="show source changes from a previous conversion-report.json"
    )
    ap.add_argument("--expect-chapters", help="reject unexpected chapter range, e.g. 2-5")
    ap.add_argument("--start-chapter", type=int, help="first chapter if no counter is present (default 1)")
    ap.add_argument("--guide", type=Path, help="original local 2025 Word guide (or TYPSTDOCX_GUIDE)")
    ap.add_argument(
        "--bib", type=Path, action="append", help="bibliography relative to source root, repeatable"
    )
    ap.add_argument(
        "--populate-front-matter",
        action="store_true",
        help="opt in to static doctoral wrapper data; blank by default",
    )
    ap.add_argument(
        "--cache-dir",
        type=Path,
        help="local private reusable formula/image/reference cache (off by default)",
    )
    ap.add_argument("--batch-size", type=int, default=160)
    for name in ("tinymist", "node", "mml2omml"):
        ap.add_argument("--" + name, type=Path)
    ap.add_argument(
        "--word-timeout", type=int, default=1200, help="timeout for the isolated Word process in seconds"
    )
    ap.add_argument(
        "--check-bookmarks", action="store_true", help="also query every adjusted page in Word COM"
    )
    ap.add_argument(
        "--second-pass", action="store_true", help="run two complete field passes (for troubleshooting)"
    )
    args = ap.parse_args()
    if (args.mode in ("finish", "final")) != bool(args.output):
        ap.error("--output is required only for final and finish. Preview is saved inside the job.")
    if args.mode == "finish" and any(
        [
            args.entry,
            args.source_root,
            args.guide,
            args.cache_dir,
            args.part,
            args.bib,
            args.compare_to,
            args.populate_front_matter,
            args.start_chapter is not None,
            args.expect_chapters,
        ]
    ):
        ap.error("finish always uses the saved inputs, provide only --work-dir, --output and Word options")
    if not 1 <= args.batch_size <= 500 or args.word_timeout < 1:
        ap.error("--batch-size must be 1..500 and --word-timeout must be positive")
    if args.start_chapter is not None and args.start_chapter < 1:
        ap.error("--start-chapter must be positive")
    for key in ("output", "cache_dir", "work_dir"):
        value = getattr(args, key)
        if value:
            if value.is_symlink():
                ap.error("Use a direct path for " + key)
            setattr(args, key, value.expanduser().resolve())
    return args


def _write(folder, name, record):
    blob = json.dumps(record, ensure_ascii=False, indent=2, default=str)
    tmp = folder / (uuid.uuid4().hex + ".tmp")
    with tmp.open("x", encoding="utf8") as f:
        f.write(blob + "\n")
    os.replace(tmp, folder / name)


def _version_id():
    return fingerprint(
        VERSION,
        *(file_digest(p) for p in sorted(job.SCRIPTS.iterdir()) if p.suffix in (".py", ".ps1", ".mjs")),
    )


def elapsed(start):
    return round(time.perf_counter() - start, 4)


def prepare(args, parts, report):
    start = time.perf_counter()
    guide = job.resolve_guide(args.guide)
    report["guide"] = dict(path=str(guide), sha256=GUIDE_SHA256)
    edition, data, first = job.assemble(args, parts, report)
    info = report["preflight"]
    full = args.mode != "check"
    work = args.work_dir
    has_svg = any(block.rendered and block.rendered.suffix.lower() == ".svg" for block in edition.blocks)
    if full or info["citation_keys"]:
        job.configure(args, full=full, has_svg=has_svg)
    report["tools"] = {
        k: str(getattr(args, k)) for k in ("node", "tinymist", "mml2omml") if getattr(args, k)
    }
    report["timings"]["stage_parse_s"] = elapsed(start)
    print(
        f"Staged {sum(p['files'] for p in report['parts'])} files. "
        f"Chapters {first}-{info['chapters'][-1]['number']}, math {info['editable_math']}, "
        f"cross-references {info['resolved_refs']}, references {len(info['citation_keys'])}.",
        flush=True,
    )
    if "changes" in report:
        changes = report["changes"]
        print("Source changes: " + json.dumps(changes, ensure_ascii=False), flush=True)
    resources = Resources(args.cache_dir)
    log = b.BuildLog()
    args.cache = work / "render"
    try:
        step = time.perf_counter()
        refs = bibliography(
            info["citation_keys"], edition.bibliographies, args.tinymist, work / "refs", resources
        )
        report["timings"]["bibliography_s"] = elapsed(step)
        if full:
            step = time.perf_counter()
            composites(edition.composites, args.tinymist, work / "figures", resources)
            report["timings"]["composites_s"] = elapsed(step)
            renderer, images = b.prepare_resources(args, edition.blocks, log, resources)
            if log.formula_failures or log.image_failures:
                raise ValueError("Resource conversion failed. See conversion-report.json")
            step = time.perf_counter()
            book = Writer(guide, edition, first, refs, renderer, images, log)
            if data:
                extra = [
                    b.Block("paragraph", text=data.get(key, {}).get("content", ""))
                    for key in ("abstract", "abstract-en")
                ]
                renderer.prepare(b.expressions(extra))
                info["editable_math"] += sum(1 for _ in b.expressions(extra))
            book.build(work / DRAFT, data)
            report["timings"]["write_word_xml_s"] = elapsed(step)
            step = time.perf_counter()
            report["draft_audit"] = audit_draft(work / DRAFT, info)
            report["timings"]["draft_audit_s"] = elapsed(step)
            report["draft_sha256"] = file_digest(work / DRAFT)
    finally:
        report["rendered"] = dict(
            counts=log.counts,
            resources=dict(resources.stats),
            image_failures=log.image_failures,
            formula_failures=log.formula_failures,
        )
        report["timings"].update(log.timings)
        resources.close()
    step = time.perf_counter()
    job.verify_sources(report, work)
    report["timings"]["verify_sources_s"] = elapsed(step)
    report["timings"]["prepare_total_s"] = elapsed(start)
    report["status"] = "prepared" if full else "preflight_passed"
    if full:
        _write(work, "prepared.json", report)
        print("Preview only. TOC not yet updated: " + str(work / DRAFT), flush=True)


def finish(args, report):
    start = time.perf_counter()
    work = args.work_dir
    draft = work / DRAFT
    if report["status"] != "prepared" or report["code_id"] != _version_id():
        raise ValueError("Use the same skill revision that produced this preview or prepare it again")
    if draft.is_symlink() or file_digest(draft) != report["draft_sha256"]:
        raise ValueError("Preview changed; rebuild from source in a fresh work directory")
    info = report["preflight"]
    if args.mode == "finish":
        job.verify_sources(report, work)
    if os.name != "nt" or not shutil.which("pwsh"):
        raise ValueError(
            "Final verification requires Windows, PowerShell 7 and desktop Word. Preview retained."
        )
    folder = work / ("word-" + uuid.uuid4().hex[:8])
    folder.mkdir()
    report["word_job"] = folder.name
    path = folder / "candidate.docx"
    shutil.copyfile(draft, path)
    cmd = [
        shutil.which("pwsh"),
        "-NoProfile",
        "-NonInteractive",
        "-File",
        str(job.SCRIPTS / "finalize_word.ps1"),
        "-Job",
        str(folder),
        "-InputSha256",
        report["draft_sha256"],
        "-Groups",
        str(info["same_page_groups"]),
        "-Passes",
        "2" if args.second_pass else "1",
    ]
    if args.check_bookmarks:
        cmd.append("-CheckBookmarks")
    report["status"] = "word_running"
    _write(work, REPORT, report)
    print("Refreshing fields in an isolated Word session. Proof: " + str(folder), flush=True)
    step = time.perf_counter()
    result = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        encoding="utf8",
        errors="replace",
        timeout=args.word_timeout,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    report["timings"]["word_s"] = elapsed(step)
    if result.returncode:
        raise ValueError(
            "Word did not complete. The prepared job can be resumed. "
            + (result.stderr or result.stdout)[-1800:]
        )
    print(result.stdout.strip(), flush=True)
    step = time.perf_counter()
    digest = file_digest(path)
    report["word_audit"] = verify_word(draft, folder, info)
    report["proof_sha256"] = file_digest(folder / "proof.pdf")
    if args.check_bookmarks and report["word_audit"]["independent_com_checks"] != info["toc_count"]:
        raise ValueError("Additional COM verification did not run")
    report["timings"]["proof_audit_s"] = elapsed(step)
    job.verify_sources(report, work)
    if file_digest(draft) != report["draft_sha256"]:
        raise ValueError("Preview changed during Word verification")
    job.check_locations([Path(p["root"]) for p in report["parts"]], work, args.output, resume=True)
    publish(path, args.output, digest)
    report["output"] = str(args.output)
    report["sha256"] = digest
    report["status"] = "verified"
    audit = report["word_audit"]
    print(
        f"Checked {audit['toc_verified']} TOC entries against XML, printed headings and footers.", flush=True
    )
    report["timings"]["finish_total_s"] = elapsed(start)
    print("Verified DOCX: " + str(args.output), flush=True)


def main():
    args = arguments()
    work = args.work_dir
    started = time.perf_counter()
    ready = False
    report = dict(
        status="starting", version=VERSION, code_id=_version_id(), parts=[], contents=[], timings={}
    )
    try:
        if args.mode == "finish":
            report = json.loads((work / "prepared.json").read_text("utf8"))
            if not report.get("parts"):
                raise ValueError("Missing source information")
            job.check_locations(
                [Path(part["root"]) for part in report["parts"]], work, args.output, resume=True
            )
            ready = True
        else:
            parts = job.source_parts(args)
            job.check_locations([root for root, _ in parts], work, args.output, args.cache_dir)
            work.mkdir(parents=True, exist_ok=False)
            ready = True
            prepare(args, parts, report)
        if args.mode in ("final", "finish"):
            finish(args, report)
    except Exception as exc:
        if isinstance(report, dict):
            report["failed_at"] = report.get("status", "unknown")
            report["status"] = "failed"
            report["error"] = str(exc)
        print(f"{type(exc).__name__}: {exc}", file=sys.stderr, flush=True)
        return 2
    finally:
        if ready:
            report["invocation_s"] = elapsed(started)
            _write(work, REPORT, report)
            print(f"{report['status']} in {report['invocation_s']}s. Report: {work/REPORT}", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
