"""Publish verified bytes without replacing existing files."""

from __future__ import annotations

import os
import shutil
import uuid

from resource_cache import file_digest


def publish(docx, output, expected):
    """Publish only complete bytes, without overwriting a concurrently created file."""
    output.parent.mkdir(parents=True, exist_ok=True)
    tmp = output.parent / ("nwpu-" + uuid.uuid4().hex + ".tmp")
    try:
        with docx.open("rb") as src, tmp.open("xb") as dest:
            shutil.copyfileobj(src, dest)
        if file_digest(tmp) != expected:
            raise ValueError("Word file changed before publication")
        if os.name == "nt":
            os.rename(tmp, output)  # Windows rename fails when destination exists.
        else:
            os.link(tmp, output)
    finally:
        tmp.unlink(missing_ok=True)
