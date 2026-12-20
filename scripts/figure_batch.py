"""Rasterize all missing SVGs in one Node process. Key by bytes, not a previous path."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

from resource_cache import file_digest, fingerprint, font_fingerprint


def _svg_context(node, script, log):
    font_state = font_fingerprint()
    version_file = Path(os.environ.get("NODE_PATH", "").split(os.pathsep)[0]) / "sharp/package.json"
    proc = subprocess.run(
        [str(node), str(script), "--engine"],
        check=True,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=30,
    )
    log.bump("sharp_probes")
    return fingerprint(
        file_digest(script),
        file_digest(node),
        proc.stdout.strip(),
        str(font_state),
        file_digest(version_file) if version_file.is_file() else "",
        sys.platform,
    )


def prepare_svgs(sources, work, node, script, resources, log):
    if not sources:
        return {}
    work.mkdir(parents=True, exist_ok=True)
    context = _svg_context(node, script, log)
    targets, todo, seen = {}, {}, set()
    for source in dict.fromkeys(sources):
        key = fingerprint(context, file_digest(source), "2200")
        target = work / f"svg-{key}.png"
        targets[source] = target
        if key in seen:
            continue
        if target.is_symlink():
            raise ValueError("Refusing a linked image output")
        seen.add(key)
        cached = resources.get("svg", key)
        if cached and cached.startswith(b"\x89PNG\r\n\x1a\n"):
            target.write_bytes(cached)
            log.bump("svg_cache_hits")
        else:
            todo[key] = {"input": str(source), "output": str(target), "width": 2200}
    if todo:
        jobs = work / "svg-jobs.json"
        jobs.write_text(json.dumps(list(todo.values()), ensure_ascii=False), encoding="utf-8")
        log.bump("sharp_batches")
        p = subprocess.run(
            [str(node), str(script), "--batch", str(jobs)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=max(90, len(todo) * 10),
        )
        if p.returncode:
            try:
                failures = json.loads(p.stderr)
                log.image_failures.extend({"path": v["input"], "error": v["error"]} for v in failures)
            except (ValueError, KeyError, TypeError):
                log.image_failures.append({"path": str(jobs), "error": p.stderr[-1200:]})
            raise ValueError("SVG rasterization failed: " + str(log.image_failures[:1]))
        for key, item in todo.items():
            data = Path(item["output"]).read_bytes()
            if not data.startswith(b"\x89PNG\r\n\x1a\n"):
                raise ValueError(f"Invalid rasterization: {item['input']}")
            resources.put("svg", key, data)
        resources.flush()
    return targets
