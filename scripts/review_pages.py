#!/usr/bin/env python3
"""Make numbered contact sheets from a verified Word proof and flag changed pages."""
from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import re
import uuid
import pymupdf

from nwpu_job import check_locations
from resource_cache import file_digest


def sheets(pdf, folder, dpi=86, previous=None):
    if not 50 <= dpi <= 200:
        raise ValueError("Choose a resolution between 50 and 200 dpi")
    old = []
    if previous:
        index = json.loads(previous.read_text("utf8"))
        if index["dpi"] != dpi or index["renderer"] != pymupdf.VersionBind:
            raise ValueError("Page comparison requires the same DPI and PyMuPDF version")
        old = index["page_sha256"]
    folder.mkdir(exist_ok=False)
    hashes = []
    changed = []
    with pymupdf.open(pdf) as doc:
        for start in range(0, len(doc), 12):
            with pymupdf.open() as contact:
                board = contact.new_page(width=4 * 386, height=3 * 557)
                board.draw_rect(board.rect, fill=(0.87, 0.88, 0.89), color=None)
                for n in range(start, min(start + 12, len(doc))):
                    page = doc[n]
                    pix = page.get_pixmap(dpi=dpi, alpha=False)
                    digest = hashlib.sha256(pix.samples_mv).hexdigest()
                    hashes.append(digest)
                    differs = previous and (n >= len(old) or old[n] != digest)
                    if differs:
                        changed.append(n + 1)
                    pix.save(folder / f"page-{n+1:03d}.png")
                    x = 5 + ((n - start) % 4) * 386
                    y = 5 + ((n - start) // 4) * 557
                    image = pymupdf.Rect(x, y, x + 376, y + 532)
                    board.draw_rect(image, fill=(1, 1, 1), color=None)
                    if page.get_contents():
                        board.show_pdf_page(image, doc, n)
                    message = f"{n+1}" + ("  changed" if differs else "")
                    board.insert_text(
                        (x + 3, y + 545),
                        message,
                        fontsize=11,
                        color=(0.63, 0.16, 0.04) if differs else (0.08, 0.12, 0.18),
                    )
                board.get_pixmap(alpha=False).save(folder / f"sheet-{start//12+1:02d}.jpg", jpg_quality=90)
    summary = dict(
        pages=len(hashes),
        renderer=pymupdf.VersionBind,
        dpi=dpi,
        page_sha256=hashes,
        changed_pages=changed if previous else None,
        removed_pages=list(range(len(hashes) + 1, len(old) + 1)),
    )
    (folder / "review-index.json").write_text(json.dumps(summary, indent=2), "utf8")
    return summary


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--work-dir", type=Path, required=True)
    ap.add_argument("--previous", type=Path, help="Previous review-index.json")
    ap.add_argument("--dpi", type=int, default=86)
    args = ap.parse_args()
    work = args.work_dir.resolve(strict=True)
    report = json.loads((work / "conversion-report.json").read_text("utf8"))
    if report["status"] != "verified" or not re.fullmatch("word-[0-9a-f]{8}", report["word_job"]):
        raise ValueError("Review requires the verified Word job")
    root = (work / report["word_job"]).resolve(strict=True)
    if not root.is_relative_to(work):
        raise ValueError("Untrusted review path")
    check_locations([Path(p["root"]) for p in report["parts"]], root, resume=True)
    pdf = root / "proof.pdf"
    if (
        file_digest(pdf) != report["proof_sha256"]
        or file_digest(root / "candidate.docx") != report["sha256"]
    ):
        raise ValueError("The Word file or proof has changed since verification")
    folder = root / ("review-" + uuid.uuid4().hex[:6])
    result = sheets(pdf, folder, args.dpi, args.previous)
    print(f"Rendered {result['pages']} pages. Review: {folder}")
    if args.previous:
        print("Changed page positions:", result["changed_pages"])
        print("Removed page positions:", result["removed_pages"])
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
