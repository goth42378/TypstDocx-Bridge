"""Batch Tinymist MathML export and preserve the vector/variable/operator distinction."""

from __future__ import annotations

import re
import subprocess
import unicodedata
from copy import deepcopy
from pathlib import Path

from lxml import etree as ET, html

from resource_cache import Resources, file_digest, fingerprint

ML = "{http://www.w3.org/1998/Math/MathML}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
ALPHABETS = [
    ("SANS-SERIF BOLD ITALIC", "sans-serif-bold-italic"),
    ("BOLD ITALIC", "bold-italic"),
    ("BOLD SCRIPT", "bold-script"),
    ("BOLD FRAKTUR", "bold-fraktur"),
    ("DOUBLE-STRUCK", "double-struck"),
    ("SCRIPT", "script"),
    ("BLACK-LETTER", "fraktur"),
    ("FRAKTUR", "fraktur"),
    ("PLANCK CONSTANT", "italic"),
    ("ITALIC", "italic"),
    ("BOLD", "bold"),
    ("MONOSPACE", "monospace"),
    ("SANS-SERIF", "sans-serif"),
]


def _letters(node):
    """Office can collapse adjacent Unicode math alphabets into a single italic run."""
    value, variants = [], set()
    for char in node.text or "":
        parts = unicodedata.decomposition(char).split()
        if len(parts) != 2 or parts[0] != "<font>":
            value.append(char)
            continue
        name = unicodedata.name(char, "")
        variant = next((v for key, v in ALPHABETS if key in name), None)
        if not variant:
            raise ValueError(f"Unsupported mathematical alphabet: {name}")
        value.append(chr(int(parts[1], 16)))
        variants.add(variant)
    if len(variants) > 1:
        raise ValueError("Mixed mathematical alphabets in one identifier")
    if variants:
        node.text = "".join(value)
        node.set("mathvariant", variants.pop())


def _space(value):
    el = ET.Element(ML + "mtext", mathvariant="normal")
    el.text = value
    return el


def style_mathml(markup):
    for el in list(markup.iter()):
        name = ET.QName(el).localname
        text = el.text or ""
        if name == "mi":
            _letters(el)
        elif name == "mtext" and text.startswith(" "):
            prev = el.getprevious()
            explicit = prev is not None and (
                prev.tag == ML + "mspace" or prev.text in ("\u2009", "\u205f", "\u2003")
            )
            el.text = ("" if explicit else "\u2009") + text.lstrip(" ")
        elif name == "mspace":
            width = float(el.get("width", "0em").removesuffix("em"))
            if width > 0:
                el.getparent().replace(
                    el, _space("\u2003" if width > 0.8 else "\u205f" if width > 0.2 else "\u2009")
                )
        elif name == "mo":
            if re.fullmatch(r"[a-zA-Z][a-zA-Z0-9]*", text):
                el.set("mathvariant", "normal")
                if el.get("lspace", "0em") != "0em" and el.getprevious() is not None:
                    el.addprevious(_space("\u2009"))
            if (
                text == ","
                and el.get("rspace", "") != "0em"
                and el.getnext() is not None
                and el.getnext().tag != ML + "mspace"
            ):
                el.addnext(_space("\u2009"))


def _signature(omath):
    string = "".join(el.text or "" for el in omath.iter(M + "t"))
    text = "".join(unicodedata.normalize("NFKC", string).split())
    # Formatting must not alter fractions, exponents, matrices or operators.
    structure = tuple(
        ET.QName(e).localname
        for e in omath.iter()
        if ET.QName(e).localname
        in {
            "f",
            "rad",
            "m",
            "nary",
            "limLow",
            "limUpp",
            "sSub",
            "sSup",
            "sSubSup",
            "eqArr",
            "acc",
            "bar",
            "d",
            "func",
            "groupChr",
            "mr",
            "sub",
            "sup",
            "num",
            "den",
            "lim",
            "e",
        }
    )
    signs = tuple(
        (e.tag, e.get(M + "val"))
        for e in omath.iter()
        if e.tag in {M + "chr", M + "begChr", M + "endChr", M + "sepChr"}
    )
    return text, structure, signs


def _transform(transform, node):
    root = transform(node).getroot()
    result = root if root.tag == M + "oMath" else root.find(M + "oMath")
    if result is None or not len(result):
        raise ValueError("Office transform produced no math object")
    return result


def _convert(transform, node):
    markup = deepcopy(node)
    markup.tail = None
    for el in markup.iter():
        el.tag = ML + ET.QName(el).localname
    raw = _transform(transform, markup)
    style_mathml(markup)
    omath = _transform(transform, markup)
    if _signature(raw) != _signature(omath):
        raise ValueError("Math typography conversion changed mathematical structure")
    return omath


class FormulaRenderer:
    def __init__(self, tinymist, mml2omml, cache, log, resources=None, batch_size=160):
        self.tinymist = Path(tinymist).resolve(strict=True)
        self.transform = ET.XSLT(ET.parse(str(mml2omml)))
        self.work = Path(cache).resolve()
        self.work.mkdir(parents=True, exist_ok=True)
        self.resources = resources or Resources(None)
        self.log = log
        self.batch_size = max(1, min(500, batch_size))
        self.engine = fingerprint(
            file_digest(self.tinymist),
            file_digest(Path(mml2omml)),
            file_digest(Path(__file__)),
            str(ET.LIBXSLT_VERSION),
        )
        self.ready = {}
        self.failed = set()
        self.batch_id = 0

    def _store(self, item, node):
        omath = _convert(self.transform, node)
        data = ET.tostring(omath, encoding="utf-8", with_tail=False)
        self.resources.put("formula", fingerprint(self.engine, *item), data)
        self.ready[item] = omath
        self.log.bump("unique_omml_conversions")

    def _batch(self, batch):
        self.batch_id += 1
        self.log.bump("tinymist_formula_processes")
        base = self.work / f"batch-{self.batch_id:05d}"
        typ, output = base.with_suffix(".typ"), base.with_suffix(".html")
        parts = []
        for i, (mode, expr) in enumerate(batch):
            formula = f"$ {expr} $" if mode == "D" else f"Inline {chr(36)}{expr}{chr(36)} text."
            parts.append(f'#html.elem("div",attrs: ("data-tid":"{i}"))[{formula}]')
        typ.write_text("\n\n".join(parts) + "\n", encoding="utf-8")
        try:
            proc = subprocess.run(
                [str(self.tinymist), "compile", "--root", str(self.work), str(typ), str(output)],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=90,
            )
            if proc.returncode or not output.is_file():
                raise ValueError((proc.stderr or proc.stdout or "Tinymist returned no HTML")[-1500:])
            root = html.fromstring(output.read_text("utf-8"))
            containers = root.xpath("//div[@data-tid]")
            if len(containers) != len(batch) or len(root.xpath("//math")) != len(batch):
                raise ValueError("Formula batch cardinality mismatch")
            nodes = []
            for i, container in enumerate(containers):
                math = container.xpath(".//math")
                if (
                    container.get("data-tid") != str(i)
                    or len(math) != 1
                    or (math[0].get("display") == "block") != (batch[i][0] == "D")
                ):
                    raise ValueError("Formula batch ID or display-mode mismatch")
                nodes.append(math[0])
        except (ValueError, ET.Error) as exc:
            if len(batch) > 1:
                # Keep diagnostic precision without recompiling successful batches.
                mid = len(batch) // 2
                self._batch(batch[:mid])
                self._batch(batch[mid:])
                return
            self._fail(batch[0], exc)
            return
        for item, node in zip(batch, nodes):
            try:
                self._store(item, node)
            except (ValueError, ET.Error) as exc:
                self._fail(item, exc)
        self.resources.flush()

    def _fail(self, item, exc):
        self.failed.add(item)
        self.log.formula_failures.append({"math": item[1], "mode": item[0], "error": str(exc)[:1500]})

    def prepare(self, items):
        pending = []
        for item in dict.fromkeys(items):
            if item in self.ready or item in self.failed:
                continue
            cached = self.resources.get("formula", fingerprint(self.engine, *item))
            if cached:
                try:
                    node = ET.fromstring(
                        cached, parser=ET.XMLParser(resolve_entities=False, no_network=True)
                    )
                    if node.tag == M + "oMath" and len(node):
                        self.ready[item] = node
                        self.log.bump("formula_cache_hits")
                        continue
                except ET.XMLSyntaxError:
                    pass
            pending.append(item)
        for i in range(0, len(pending), self.batch_size):
            self._batch(pending[i : i + self.batch_size])

    def render(self, math: str, display: bool):
        item = ("D" if display else "I", math)
        if item not in self.ready:
            self.prepare([item])
        if item in self.failed:
            return None
        self.log.bump("editable_formula_occurrences")
        return deepcopy(self.ready[item])
