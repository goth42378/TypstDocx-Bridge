"""Read the conservative static subset used by NWPU thesis and reading editions.

Resolve layout macros into typed blocks while original paths are still known.
Unknown content is a preflight error; it never becomes raw Word prose.
"""

from __future__ import annotations

import hashlib
import re
from dataclasses import dataclass, field
from pathlib import Path

import build_docx as doc
import front_matter
import semantic_expansion as se
from preflight_typst import strip_line_comment

LABEL = r"[A-Za-z0-9_:-]+"
COMMAND = re.compile(r"(?m)^[ \t]*#([\w.-]+|\[)")
IMPORT = re.compile(r'(?m)^[ \t]*#import\s*"([^"]+)"(?:[ \t]*:[ \t]*(?:\([^()]*\)|[^\n]*))?[ \t]*$')
BIB = re.compile(r'#bibliography\(\s*"([^"]+)"(?:\s*,[^()]*)?\)')
NUMBER = re.compile(r"#counter\(heading\)\.update\((\d+)\)")
CAPTION = re.compile(r"(?:^|,)\s*caption\s*:\s*\[")
CUSTOM = re.compile(r"#let\s+result-table\s*\(title,\s*columns,\s*header,\s*\.\.entries\)\s*=\s*figure\(")
CITE = re.compile(r"@[A-Za-z0-9_:-]+")
WIDTH = re.compile(r"\d+(?:\.\d+)?(?:fr|pt|%|cm|mm)")
STICKY = re.compile(r"#block\(\s*sticky:\s*true\s*\)\[\s*(#detail-heading\[[^\[\]]+\])\s*\]")
BLOCK = re.compile(r"#block\(\s*breakable:\s*false\s*\)\s*\[")
FONT_BLOCK = re.compile(r"#block\[\s*#set\s+text\(\s*size:\s*(\d+(?:\.\d+)?)pt\s*\)\s*")
INCLUDE = re.compile(r'(?m)^\s*#include\s+["\']([^"\']+)["\']\s*;?\s*$')
UNNUMBERED = re.compile(
    r"#heading\(\s*level:\s*1,\s*numbering:\s*none,\s*outlined:\s*true\s*\)\[([^\[\]\n]+)\]"
)
DETAIL = re.compile(r"#detail-heading\[([^\[\]]+)\]")
RESULT_TABLE = re.compile(
    r"#result-table\(\s*\[([^\[\]]+)\]\s*,\s*\(([^()]*)\)\s*,\s*\((.*?)\)\s*,\s*(.*?)\)\s*<("
    + LABEL
    + r")>",
    re.S,
)
RESULT_FIGURE = re.compile(
    r'#result-figure\(\s*"([^"]+)"\s*,\s*\[([^\[\]]+)\]\s*,\s*(?:width:\s*([\d.]+)%\s*,?\s*)?\)\s*<('
    + LABEL
    + r")>",
    re.S,
)
SIMPLE_IMAGE = re.compile(r'#?image\s*\(\s*"([^"]+)"\s*(?:,\s*width\s*:\s*([\d.]+)%\s*)?,?\s*\)')
REVISION = re.compile(
    r'#(revision-figure|coupling-figure)\("([A-Za-z0-9_.-]+)",\s*\[([^\[\]]+)\],\s*<(' + LABEL + r")>\s*\)",
    re.S,
)


@dataclass
class Edition:
    blocks: list[doc.Block] = field(default_factory=list)
    sources: list[Path] = field(default_factory=list)
    bibliographies: list[Path] = field(default_factory=list)
    groups: list[tuple[int, int]] = field(default_factory=list)
    # A composite is a figure expression, not a screenshot of its host page.
    composites: list[tuple[doc.Block, str, Path]] = field(default_factory=list)
    heading_start: int | None = None


def _balanced(text, start):
    """Find a code call's end. Parentheses in content brackets are ordinary text."""
    closing = {"(": ")", "{": "}", "[": "]"}
    stack = []
    quoted = escaped = False
    for pos in range(start, len(text)):
        c = text[pos]
        if escaped:
            escaped = False
        elif c == "\\" and quoted:
            escaped = True
        elif c == '"':
            quoted = not quoted
        elif not quoted:
            if c in closing:
                stack.append(closing[c])
            elif c in ")]}":
                if not stack or stack.pop() != c:
                    raise ValueError("Unbalanced Typst delimiters")
                if not stack:
                    return pos
    raise ValueError("Unterminated Typst expression")


def _simple_content(value):
    value = re.sub(r"#(?:par|box)?\[([^\[\]#]*)\]", r"\1", value)
    if re.search(r"(?<!\\)#(?:[\w\[{(])", value):
        raise ValueError("Unsupported inline expression: " + value[:100])
    if "/*" in value or "*/" in value:
        raise ValueError("Block comments must be resolved before export")
    if value.count("$") % 2:
        raise ValueError("Unpaired math delimiter")
    return value


def _caption(value):
    return re.sub(r"\s+", " ", _simple_content(value).strip())


def _table_from_result(raw):
    match = RESULT_TABLE.fullmatch(raw)
    if match is None:
        raise ValueError("Unsupported result-table syntax")
    title, sizes, heads, data, key = match.groups()

    def cells(source):
        texts = re.findall(r"\[([^\[\]]*)\]", source)
        rest = re.sub(r"\[([^\[\]]*)\]", "", source)
        if re.sub(r"[,\s]", "", rest):
            raise ValueError("Non-static or nested result-table cells")
        return [_simple_content(s.strip()) for s in texts]

    header = cells(heads)
    body = cells(data)
    n = len(header)
    if not n or not body or len(body) % n:
        raise ValueError("Unequal result-table row widths")
    return doc.Block(
        "table",
        label=key,
        caption=_caption(title),
        widths=tuple(s.strip() for s in sizes.split(",") if s.strip()),
        rows=[header] + [body[i : i + n] for i in range(0, len(body), n)],
    )


def _pipe_rows(body):
    result = []
    for line in body.splitlines():
        line = line.strip()
        if not line:
            continue
        if not (line.startswith("|") and line.endswith("|")):
            raise ValueError("Expected one complete pipe-table row: " + line[:100])
        items = re.split(r"\|(?=(?:[^$]*\$[^$]*\$)*[^$]*$)", line[1:-1])
        if all(doc.SEPARATOR_CELL_RE.fullmatch(item.replace(" ", "")) for item in items):
            if not result or len(items) != len(result[0]):
                raise ValueError("Pipe-table separator width mismatch")
            continue
        result.append([_simple_content(item.strip()) for item in items])
    if not result or not result[0] or any(len(row) != len(result[0]) for row in result):
        raise ValueError("Empty or ragged pipe table")
    return result


def _validate_table(block):
    if block.widths:
        if len(block.widths) != len(block.rows[0]) or not all(WIDTH.fullmatch(w) for w in block.widths):
            raise ValueError("Column definition does not match the table: " + block.label)


def _path(root, owner, value):
    item = (root / value.lstrip("/\\") if value.startswith(("/", "\\")) else owner.parent / value).resolve()
    if not item.is_relative_to(root) or not item.is_file():
        raise ValueError(f"File missing or outside staged root: {value} in {owner.name}")
    return item


def _known_definitions(text):
    # Accept known figure/table signatures only if the macro emits exactly the
    # advertised header, body and caption. Reject transformed or computed data.
    if not CUSTOM.search(text):
        return text, False
    code = re.sub(r"\s+", "", text[: text.find("\n= ")]) if "\n= " in text else ""
    # Fingerprint the supported whitespace-normalized figure/table helper pair.
    # Keep the input project's source outside the converter.
    expected = "e9709076f9132d17bed14004915240e5867b728c4840fd1a19d9523fd698c3a9"
    if hashlib.sha256(code.encode("utf-8")).hexdigest() != expected:
        raise ValueError("Changed result-table/result-figure definition needs review")
    return text[text.index("\n= ") :], True


def _plain(text, owner, edition):
    if not text.strip():
        return
    plain = _simple_content(text)
    prose = re.sub(r"\$[^$]*\$", "", plain)
    if re.search(r"(?m)^[ \t]*(?:-\s+|\d+\.\s+|[ \t]+\+\s+|>{1,2}\s+|~{3,}|[\x60]{3,})", prose):
        raise ValueError("Unsupported list, quotation or code block")
    if re.search(r"(?m)^={5,}\s+", prose):
        raise ValueError("Heading deeper than level four")
    blocks = doc.parse_typst(owner, plain)
    for block in blocks:
        if block.kind == "heading" and block.level == 4:
            block.kind = "subheading"
        if block.kind == "equation" and block.label == "-":
            block.numbered, block.label = False, ""
        if block.kind == "equation" and not block.text.strip():
            raise ValueError("Empty equation")
    edition.blocks.extend(blocks)


class Reader:
    def __init__(self, root):
        self.root = root.resolve(strict=True)
        self.edition = Edition()
        self.definitions = {}
        self.detail_n = 0
        self.detail_style = None

    def _figure(self, raw, title, key, path):
        explicit = SIMPLE_IMAGE.fullmatch(raw.strip())
        if explicit:
            name, width = explicit.groups()
            _path(self.root, path, name)
            return doc.Block("figure", path=name, label=key, caption=title, width_pct=float(width or 100))
        # Render only the figure's own staged expression on a page of automatic
        # height. Labels and counters stay in Word, not in the raster.
        if not raw.strip().startswith(("grid(", "{", "[")):
            raise ValueError("Unsupported figure body: " + raw[:130])
        if re.search(
            r"(?<![\w-])(?:include|import|read|csv|json|sys\.inputs|bibliography|query|eval)\b", raw
        ):
            raise ValueError("Dynamic figure dependency needs review")
        expr = self.step + "\n#" + raw.strip()
        block = doc.Block("figure", label=key, caption=title, width_pct=100)
        self.edition.composites.append((block, expr, self.root))
        return block

    def _cap(self, name, args, trailing, owner):
        params = front_matter.split_top_level(args)
        fields = {}
        bodies = []
        for param in params:
            m = re.fullmatch(r"([\w-]+)\s*:\s*(.*)", param, re.S)
            if m:
                if m[1] in fields:
                    raise ValueError(f"Duplicate {name} option: {m[1]}")
                fields[m[1]] = m[2]
            else:
                bodies.append(param)
        allowed = {"caption", "label", "placement"}
        if name == "captab":
            allowed.update(("columns", "size", "breakable"))
        if fields.keys() - allowed or len(bodies) != int(name == "capfig" and not trailing):
            raise ValueError(f"Unexpected {name} body/options: {sorted(fields.keys()-allowed)}")
        if fields.get("placement", "none") not in ("none", "top", "bottom", "auto") or fields.get(
            "breakable", "false"
        ) not in ("true", "false"):
            raise ValueError(f"Unsupported {name} placement")
        if not re.fullmatch(r"<" + LABEL + r">", fields.get("label", "")):
            raise ValueError("Missing or computed label")
        if not re.fullmatch(r"\[.*\]", fields.get("caption", ""), re.S):
            raise ValueError("Missing or computed caption")
        if "size" in fields and not re.fullmatch(r"zh\(\d+(\.\d+)?\)|\d+(\.\d+)?pt", fields["size"]):
            raise ValueError("Unknown table size")
        match = CAPTION.search(args)
        if not match:
            raise ValueError("A literal caption is required")
        end = se.closing_bracket(args, match.end() - 1)
        title = _caption(args[match.end() : end])
        key = doc.parse_label(args)
        if not title or not key:
            raise ValueError("Missing caption text or label")
        if name == "captab":
            if not trailing:
                raise ValueError("Missing table body")
            cols = re.search(r"\bcolumns\s*:\s*\(([^()]*)\)", args)
            if re.search(r"\bcolumns\s*:", args) and not cols:
                raise ValueError("Dynamic column widths")
            widths = tuple(v.strip() for v in cols[1].split(",") if v.strip()) if cols else ()
            return doc.Block(
                "table", label=key, caption=title, rows=_pipe_rows(trailing[1:-1]), widths=widths
            )
        if trailing:
            body = trailing[1:-1].strip()
            if not SIMPLE_IMAGE.fullmatch(body):
                body = trailing
        else:
            body = bodies[0]
        return self._figure(body, title, key, owner)

    def _revision(self, raw, owner):
        m = REVISION.fullmatch(raw)
        if not m or m[1] not in self.definitions:
            raise ValueError("Unrecognized revision-figure invocation")
        macro, filename, title, key = m.groups()
        definition = self.definitions[macro]
        code = "".join(strip_line_comment(v) for v in definition.read_text("utf-8-sig").splitlines())
        form = re.search(
            r"#let\s+" + macro + r'\s*\(file,\s*caption,\s*tag\)\s*=\s*capfig\(\s*image\(\s*"([^"]+)"'
            r'\s*\+\s*file\s*\+\s*"(\.\w+)",\s*width:\s*([\d.]+)%\s*\),'
            r"\s*caption:\s*caption,\s*label:\s*tag,\s*placement:\s*none,\s*\)\s*$",
            code,
        )
        if not form:
            raise ValueError(f"Unexpected {macro} definition")
        src = _path(self.root, definition, form[1] + filename + form[2])
        return doc.Block(
            "figure",
            path="/" + src.relative_to(self.root).as_posix(),
            label=key,
            caption=_caption(title),
            width_pct=float(form[3]),
        )

    def _parse(self, text, owner, custom, table_size=10.5):
        cur = 0
        while True:
            match = COMMAND.search(text, cur)
            if match is None:
                _plain(text[cur:], owner, self.edition)
                break
            _plain(text[cur : match.start()], owner, self.edition)
            cmd = match[1]
            line_end = text.find("\n", match.start())
            if line_end < 0:
                line_end = len(text)
            line = text[match.start() : line_end].strip()
            start = text.index("#", match.start(), match.end())
            cur = line_end
            block = None
            if cmd in (
                "capfig",
                "captab",
                "result-figure",
                "result-table",
                "revision-figure",
                "coupling-figure",
            ):
                opening = match.end()
                if text[opening : opening + 1] != "(":
                    raise ValueError("Unsupported call " + line[:100])
                close = _balanced(text, opening)
                cur = close + 1
                trailing = ""
                if cmd.startswith("result-"):
                    if not custom:
                        raise ValueError("result macro without its validated definition")
                    label = re.match(r"\s*<" + LABEL + r">", text[cur:])
                    if not label:
                        raise ValueError("Missing result macro label")
                    cur += label.end()
                elif cmd in ("capfig", "captab"):
                    bracket = re.match(r"[ \t]*\[", text[cur:])
                    if bracket:
                        a = cur + bracket.end() - 1
                        cur = se.closing_bracket(text, a) + 1
                        trailing = text[a:cur]
                raw = text[start:cur]
                if cmd in ("capfig", "captab"):
                    block = self._cap(cmd, text[opening + 1 : close], trailing, owner)
                elif cmd == "result-table":
                    block = _table_from_result(raw)
                elif cmd == "result-figure":
                    fm = RESULT_FIGURE.fullmatch(raw)
                    if not fm:
                        raise ValueError("Unsupported result-figure")
                    _path(self.root, owner, fm[1])
                    block = doc.Block(
                        "figure",
                        label=fm[4],
                        path=fm[1],
                        caption=_caption(fm[2]),
                        width_pct=float(fm[3] or 100),
                    )
                else:
                    block = self._revision(raw, owner)
                if text[cur:].split("\n", 1)[0].strip().strip(";"):
                    raise ValueError("Unexpected trailing content after " + cmd)
            elif cmd == "block":
                font = FONT_BLOCK.match(text, start)
                group = BLOCK.match(text, start)
                if not (font or group):
                    raise ValueError("Unsupported block: " + line[:100])
                a = text.index("[", start)
                end = se.closing_bracket(text, a)
                first = len(self.edition.blocks)
                self._parse(
                    text[(font.end() if font else a + 1) : end],
                    owner,
                    custom,
                    float(font[1]) if font else table_size,
                )
                last = len(self.edition.blocks) - 1
                if not font and last >= first:
                    self.edition.groups.append((first, last))
                    for j in range(first, last + 1):
                        item = self.edition.blocks[j]
                        item.keep_lines = True
                        item.keep_next |= j < last
                cur = end + 1
            elif cmd == "align":
                m = re.fullmatch(r"#align\(\s*center,\s*math\.display\(\$([^$]+)\$\)\s*\)", line)
                if not m:
                    raise ValueError("Unsupported alignment or display wrapper: " + line[:140])
                block = doc.Block("equation", text=m[1].strip(), numbered=False)
            elif cmd == "formula-note" and self.note_defined:
                note = re.fullmatch(r"#formula-note\[(.*)\]", line)
                if not note:
                    raise ValueError("Unknown formula-note syntax")
                block = doc.Block("formula_note", text="式中，" + _simple_content(note[1]))
            elif cmd == "strong" and re.fullmatch(r"#strong\[[^\[\]]+\]", line):
                block = doc.Block("strong", text=_simple_content(line[8:-1]))
            elif cmd == "heading" and UNNUMBERED.fullmatch(line):
                block = doc.Block(
                    "back_heading", text=UNNUMBERED.fullmatch(line)[1], level=1, numbered=False
                )
            elif cmd == "reset-details" and line == "#reset-details()" and self.detail_style:
                self.detail_n = 0
            elif cmd == "detail-heading" and self.detail_style and DETAIL.fullmatch(line):
                self.detail_n += 1
                block = doc.Block(
                    "detail", text=f"（{self.detail_n}）" + DETAIL.fullmatch(line)[1], keep_next=True
                )
            elif cmd == "bibliography" and BIB.fullmatch(line):
                if not re.fullmatch(
                    r'#bibliography\(\s*"[^"]+"\s*(?:,\s*style:\s*"gb-7714-2015-numeric"\s*)?(?:,\s*title:\s*(?:none|\[参考文献\])\s*)?,?\s*\)',
                    line,
                ):
                    raise ValueError("Only a static GB 7714 numeric bibliography is supported")
                self.edition.bibliographies.append(_path(self.root, owner, BIB.fullmatch(line)[1]))
            elif cmd == "counter" and NUMBER.fullmatch(line):
                if self.edition.blocks or self.edition.heading_start is not None:
                    raise ValueError("Heading counter reset within the document")
                self.edition.heading_start = int(NUMBER.fullmatch(line)[1]) + 1
            elif re.fullmatch(r"#counter\(math\.equation\)\.update\(0\)", line):
                continue
            elif (
                re.fullmatch(r"#show:\s*(?:doc|mainmatter)\.with\([^\n]*\)", line)
                or re.fullmatch(r'#set document\(title:\s*(?:"[^"]*"|\[[^\[\]]*\])\)', line)
                or re.fullmatch(
                    r"#heading\(level:\s*2,\s*numbering:\s*none,\s*outlined:\s*false\)\[本章参考文献\]", line
                )
            ):
                if re.search(
                    r'\b(?:degree:\s*"(?!doctor")|graduate:\s*false|english-writing:\s*true)', line
                ):
                    raise ValueError("The selected reading edition is not an academic doctoral layout")
                continue
            else:
                raise ValueError("Unsupported Typst command: " + line[:150])
            if block:
                block.source = owner
                if block.kind == "table":
                    block.size = table_size
                    _validate_table(block)
                self.edition.blocks.append(block)

    def read(self, entry):
        entry = entry.resolve(strict=True)
        if not entry.is_relative_to(self.root.resolve()):
            raise ValueError("Entry outside staged project")
        # Remove only the outer layout call. Text between includes is content,
        # even when the entry point also configures a thesis cover.
        text = "\n".join(strip_line_comment(s) for s in entry.read_text("utf-8-sig").splitlines())
        show = list(re.finditer(r"(?m)^[ \t]*#show\s*:\s*nwpu-thesis\.with\s*\(", text))
        if len(show) > 1:
            raise ValueError("Ambiguous thesis layouts")
        if show:
            head = show[0]
            end = _balanced(text, head.end() - 1) + 1
            text = text[: head.start()] + "\n" * text[head.start() : end].count("\n") + text[end:]
        segments, _ = se.source_segments(entry, self.root, assembly_text=text)
        self.edition.sources = list(dict.fromkeys(seg.path for seg in segments))
        for seg in segments:
            try:
                self._read_segment(seg)
            except ValueError as exc:
                raise ValueError(f"{seg.path.relative_to(self.root)} (from line {seg.line}): {exc}") from exc
        if (
            not self.edition.blocks
            or self.edition.blocks[0].kind != "heading"
            or self.edition.blocks[0].level != 1
        ):
            raise ValueError("The edition must begin with a chapter heading")
        return self.edition

    def _read_segment(self, seg):
        owner = seg.path
        src = "\n".join(strip_line_comment(line) for line in seg.text.splitlines())
        self.step = ""
        self.note_defined = bool(se.NOTE_DEFINITION.search(owner.read_text("utf-8-sig")))
        src = se.NOTE_DEFINITION.sub("", src)
        for imp in IMPORT.finditer(src):
            for symbol in ("revision-figure", "coupling-figure", "detail-heading"):
                if symbol in imp[0]:
                    definition = _path(self.root, owner, imp[1])
                    self.definitions[symbol] = definition
                    if symbol == "detail-heading":
                        helper = definition.read_text("utf-8-sig")
                        if not all(
                            k in helper
                            for k in ("reset-details()", ".update(0)", ".step()", '.display("1")', "#body")
                        ):
                            raise ValueError("Unsupported detail-heading definition")
                        self.detail_style = True
        src = IMPORT.sub("", src)
        if "#let step(" in src:
            m = re.fullmatch(
                r"\s*(#let step\(title,\s*detail\)\s*=\s*block\(.*?\]\])\s*(#capfig\(.*)", src, re.S
            )
            if not m or "step([" not in m[2] or not all(v in m[1] for v in ("#title", "#detail")):
                raise ValueError("Unexpected diagram helper")
            self.step = m[1].replace("zh(5.5)", "9pt").replace("zh(5)", "10.5pt")
            src = m[2]
        # Single-chapter reading layout: remove only the heading presentation
        # rule around the final bibliography; bibliography data still gets read.
        if re.fullmatch(
            r"\s*#\[\s*#show heading\.where\(level:\s*1\): it => \{[^{}]*\}\s*#bibliography\([^()]+\)\s*\]\s*",
            src,
            re.S,
        ):
            src = BIB.search(src)[0]
        src, custom = _known_definitions(src)
        src = STICKY.sub(r"\1", src)
        src = re.sub(r"#(?:par|box)?\[([^\[\]#]*)\]", r"\1", src)
        self._parse(src, owner, custom)


def check_edition(edition, first):
    labels, refs, citations, titles = {}, [], [], []
    for b in edition.blocks:
        if b.kind == "figure" and not 0 < b.width_pct <= 100:
            raise ValueError("Image width outside 0..100 percent: " + b.label)
        if b.kind in ("heading", "back_heading") and (not b.text or doc.TOKEN_RE.search(b.text)):
            raise ValueError("Empty or computed heading needs review: " + b.text)
        if b.kind == "heading" and b.level == 1:
            titles.append(b.text)
        if b.label:
            keys = [b.label]
            if b.kind == "equation" and not b.label.startswith("eqt:"):
                keys.append("eqt:" + b.label)
            for k in keys:
                if k in labels:
                    raise ValueError(f"Duplicate label: {k}")
                labels[k] = b
    for block in edition.blocks:
        if block.kind == "equation":
            continue
        for item in (block.text, block.caption, *(x for row in block.rows for x in row)):
            for token in doc.TOKEN_RE.findall(item):
                if not token.startswith("@"):
                    continue
                key = token[1:]
                if key in labels:
                    refs.append(key)
                elif ":" in key or re.search(r"(?:^|[-_])(?:fig|tab|eq|eqt)[-_]", key):
                    raise ValueError(f"Unresolved cross-reference {key} in {block.source}")
                else:
                    citations.append(key)
    if not titles or first < 1:
        raise ValueError("No valid chapter numbers")
    doc.assign_numbers(edition.blocks, first, True)
    return dict(
        chapters=[{"number": first + i, "heading": title} for i, title in enumerate(titles)],
        resolved_refs=len(refs),
        citation_occurrences=len(citations),
        citation_keys=list(dict.fromkeys(citations)),
        same_page_groups=len(edition.groups),
        composite_figures=len(edition.composites),
    )
