"""Typeset only staged composites and the requested bibliography using Tinymist."""

from __future__ import annotations

import json
import re
import subprocess
from pathlib import Path

from lxml import html
from resource_cache import file_digest, fingerprint, font_fingerprint


def compile_file(tinymist, source, target, root):
    proc = subprocess.run(
        [str(tinymist), "compile", "--root", str(root), str(source), str(target)],
        capture_output=True,
        text=True,
        encoding="utf8",
        errors="replace",
        timeout=90,
    )
    if proc.returncode or not target.is_file():
        raise ValueError(f"Tinymist error in {source.name}: " + (proc.stderr or proc.stdout)[-1500:])


def bibliography(keys, files, tinymist, work, resources):
    """Take verified citation-to-entry pairs from Typst's native numeric bibliography."""
    if not keys:
        return {}
    if not files:
        raise ValueError("Citations need a staged bibliography; supply --bib relative to the project root")
    if not all(re.fullmatch(r"[A-Za-z0-9_:-]+", k) for k in keys):
        raise ValueError("Unsupported bibliography key")
    # Keep one copy when multiple chapter wrappers reference identical files.
    unique = {file_digest(f): f for f in files}
    engine = fingerprint(file_digest(tinymist), file_digest(Path(__file__)), "gb-7714-2015-numeric")
    key = fingerprint(engine, *unique, json.dumps(keys))
    data = resources.get("bibliography", key)
    if data:
        value = json.loads(data)
        if list(value) == keys and all(isinstance(e, str) and e for e in value.values()):
            return value
    work.mkdir(parents=True, exist_ok=True)
    refs = []
    for i, f in enumerate(unique.values()):
        if f.suffix.lower() not in {".bib", ".yml", ".yaml"}:
            raise ValueError("Expected a .bib or Hayagriva YAML bibliography")
        name = f"source-{i}{f.suffix}"
        (work / name).write_bytes(f.read_bytes())
        refs.append(json.dumps(name))
    files_expr = "(" + ",".join(refs) + ",)"
    lines = ['#set text(lang:"zh")']
    for index, k in enumerate(keys):
        lines.append(f'#html.elem("div",attrs:("data-cite":"{index}"))[#cite(label("{k}"))]')
    lines.append(f'#bibliography({files_expr}, style:"gb-7714-2015-numeric", title:none)')
    source = work / "references.typ"
    source.write_text("\n\n".join(lines), encoding="utf8")
    target = work / "references.html"
    compile_file(tinymist, source, target, work)
    page = html.fromstring(target.read_text("utf8"))
    entries = page.xpath('//*[@role="doc-bibliography"]//li')
    marks = page.xpath("//*[@data-cite]")
    if len(entries) != len(keys) or len(marks) != len(keys):
        raise ValueError(f"Bibliography count mismatch: {len(keys)} keys, {len(entries)} entries")
    result = {}
    for i, (k, mark, entry) in enumerate(zip(keys, marks, entries), 1):
        item_id = entry.get("id")
        links = mark.xpath('.//a[@role="doc-biblioref"]/@href')
        value = " ".join(entry.text_content().split())
        if (
            mark.get("data-cite") != str(i - 1)
            or not item_id
            or links != ["#" + item_id]
            or not value.startswith(f"[{i}]")
            or not value[len(f"[{i}]") :].strip()
        ):
            raise ValueError(f"Cannot verify reference {i}: {k}")
        result[k] = value[len(f"[{i}]") :].strip()
    resources.put("bibliography", key, json.dumps(result, ensure_ascii=False).encode("utf8"))
    resources.flush()
    return result


def composites(items, tinymist, work, resources):
    if not items:
        return
    import pymupdf

    engine = fingerprint(
        file_digest(tinymist), file_digest(Path(__file__)), pymupdf.VersionBind, font_fingerprint()
    )
    work.mkdir(parents=True, exist_ok=True)
    for i, (block, expr, root) in enumerate(items, 1):
        # The original .typ remains byte-identical. Resolve every literal image
        # against its owning file, then render inside a minimal private directory.
        inputs = []

        def image_path(match):
            raw = match[2]
            ref = (
                root / raw.lstrip("/\\") if raw.startswith(("/", "\\")) else block.source.parent / raw
            ).resolve()
            if not ref.is_relative_to(root) or not ref.is_file():
                raise ValueError("Missing composite image " + raw)
            local = f"part-{len(inputs)}{ref.suffix}"
            inputs.append((local, ref))
            return match[1] + json.dumps(local)

        expr = re.sub(r'(\b(?:side-view|image)\(\s*)"([^"]+)"', image_path, expr)
        key = fingerprint(engine, expr, *(file_digest(f) for _, f in inputs))
        result = work / f"composite-{i}.png"
        data = resources.get("composite", key)
        if not data:
            tmp = work / f"parts-{i}"
            tmp.mkdir()
            for name, path in inputs:
                (tmp / name).write_bytes(path.read_bytes())
            typ = tmp / "figure.typ"
            typ.write_text(
                "#set page(width:160mm + 12pt, height:auto, margin:6pt)\n"
                '#set text(font:("Times New Roman","SimSun"), size:12pt, lang:"zh")\n'
                "#set align(center)\n" + expr + "\n",
                encoding="utf8",
            )
            pdf = tmp / "figure.pdf"
            compile_file(tinymist, typ, pdf, tmp)
            with pymupdf.open(pdf) as src:
                if len(src) != 1 or src[0].rect.height < 5 or src[0].rect.height > 1600:
                    raise ValueError("Composite must render as a single figure: " + block.label)
                img = src[0].get_pixmap(dpi=300, alpha=False)
                if img.is_unicolor:
                    raise ValueError("Empty composite: " + block.label)
                data = img.tobytes("png")
            resources.put("composite", key, data)
            resources.flush()
        result.write_bytes(data)
        block.rendered = result
