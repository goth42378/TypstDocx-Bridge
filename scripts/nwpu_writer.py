"""Build a single academic-doctor DOCX in native guide styles, with live fields."""

from __future__ import annotations

from copy import deepcopy
import unicodedata
import re

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm

import build_docx as b
from nwpu_template import (
    BODY,
    CAP,
    CELL,
    CITATION,
    EQUATION,
    HEADING,
    NOTE,
    PICTURE,
    SPACER,
    SUB,
    SchoolDocument,
    put,
)


def estimate_cell(text, size):
    # Width in ems. Reserve space for both cell margins and math italics.
    def measure(chunk):
        return sum(
            1 if unicodedata.east_asian_width(c) in "WF" else 0.3 if c in "., iIl1()'" else 0.57
            for c in chunk
        )

    def math(match):
        value = re.sub(r"\b(?:bold|upright|italic|cal|vec|hat|tilde|accent|lr)\s*\(", "(", match[1])
        value = re.sub(
            r"\b(?:alpha|beta|delta|epsilon|sigma|rho|lambda|omega|theta|pi|gamma|eta|phi|chi)\b",
            "α",
            value,
            flags=re.I,
        )
        value = re.sub(r"[_^]\(([^()]*)\)", r"\1", value)
        return re.sub(r'[\s_^"]', "", value)

    value = re.sub(r"\$([^$]+)\$", math, text)
    width = max(measure(row) for row in re.split(r"\\(?:\s+|$)", value))
    return int((width + 0.35) * 20 * size + 130)


def auto_columns(block, total):
    # Leave well-fitting equal columns alone. Otherwise lend space from
    # short symbols/numbers to the columns that would wrap. Limit extremes.
    count = len(block.rows[0])
    even = total / count
    size = min(block.size, 9.5 if count >= 8 else 10.5)
    needs = [max(estimate_cell(v, size) for v in col) for col in zip(*block.rows)]
    floor = max(360, even * 0.60)
    if max(needs) <= even:
        widths = [round(even)] * count
    else:
        demand = [max(floor, min(need, even * 2.45)) for need in needs]
        difference = total - sum(demand)
        if difference >= 0:
            widths = [round(w + difference / count) for w in demand]
        else:
            scale = (total - count * floor) / sum(w - floor for w in demand)
            widths = [round(floor + (w - floor) * scale) for w in demand]
    widths[-1] += total - sum(widths)
    return widths


def column_twips(block, total=9071):
    if not block.widths:
        return auto_columns(block, total)
    cols = block.widths
    fixed = []
    weights = []
    for spec in cols:
        amount = float(re.match(r"[\d.]+", spec)[0])
        if amount <= 0:
            raise ValueError("Column width must be positive")
        unit = re.search(r"[a-z%]+$", spec)[0]
        fixed.append(
            round(amount * {"pt": 20, "cm": 1440 / 2.54, "mm": 1440 / 25.4, "%": total / 100, "fr": 0}[unit])
        )
        weights.append(amount if unit == "fr" else 0)
    available = total - sum(fixed)
    if sum(weights) > 0:
        widths = [w or round(available * frac / sum(weights)) for w, frac in zip(fixed, weights)]
    else:
        widths = [round(w * total / sum(fixed)) for w in fixed]
    widths[-1] += total - sum(widths)
    if min(widths) < 240:
        raise ValueError("Columns exceed the text width: " + block.label)
    return widths


def _plain(p, text):
    for part in re.split(r"(\*[^*]+\*)", text):
        if not part:
            continue
        strong = part.startswith("*") and part.endswith("*") and len(part) > 2
        run = p.add_run(b.clean_plain(part[1:-1] if strong else part))
        if strong:
            run.bold = True


def _bookmark(p, name, bid):
    b.add_bookmark_start(p, name, bid)


def _math(p, renderer, expr, display):
    node = renderer.render(expr, display)
    if node is None:
        raise ValueError("Missing editable formula: " + expr[:100])
    p._p.append(node)


def _split_breaks(text):
    # A Typst line break inside math has a different meaning. TOKEN_RE has
    # already separated all math objects before we handle prose fragments.
    return re.split(r"\\(?:\s+|$)", text)


def _prose(p, text):
    for j, part in enumerate(_split_breaks(text)):
        if j:
            p.add_run().add_break()
        _plain(p, part)


class Writer:
    def __init__(self, guide, edition, first, references, renderer, images, log):
        self.school = SchoolDocument(guide, first)
        self.doc = self.school.doc
        self.edition = edition
        self.refs = b.assign_numbers(edition.blocks, first, True)
        self.bib = references
        self.citations = {key: i for i, key in enumerate(references, 1)}
        self.renderer = renderer
        self.images = images
        self.log = log
        self.bookmark = 1
        self.seen = set()
        self.list_id = None
        self.detail_number = 0
        self.log.counts["reference_targets"] = len(set(t.bookmark for t in self.refs.values()))

    def inline(self, p, text):
        pos = 0
        for hit in b.TOKEN_RE.finditer(text):
            _prose(p, text[pos : hit.start()])
            token = hit[0]
            if token.startswith("$"):
                _math(p, self.renderer, token[1:-1].strip(), False)
            elif token[1:] in self.refs:
                ref = self.refs[token[1:]]
                prefix = {"figure": "图\u00a0", "table": "表\u00a0", "equation": "式（"}[ref.kind]
                p.add_run(prefix)
                b.add_ref_field(p, ref)
                if ref.kind == "equation":
                    p.add_run("）")
                self.log.bump("resolved_crossrefs")
            elif token[1:] in self.citations:
                num = self.citations[token[1:]]
                before = len(p.runs)
                b.add_complex_field(p, f" REF nwpu_cite_{num} \\h \\* CHARFORMAT ", f"[{num}]")
                for r in p.runs[before:]:
                    r.style = CITATION
                self.log.bump("citations")
            else:
                raise ValueError("Unresolved reference " + token)
            pos = hit.end()
        _prose(p, text[pos:])

    def number(self, p, blk):
        if blk.bookmark:
            _bookmark(p, blk.bookmark, self.bookmark)
        b.add_complex_field(p, ' STYLEREF "西工大博士标题1" \\n \\t ', str(blk.chapter))
        p.add_run()._r.append(OxmlElement("w:noBreakHyphen"))
        seq = b.SEQ_NAMES[blk.kind]
        suffix = "\\s 1" if seq in self.seen else "\\r 1"
        self.seen.add(seq)
        b.add_complex_field(p, f" SEQ {seq} \\* ARABIC {suffix} ", blk.number.rsplit("-", 1)[1])
        if blk.bookmark:
            b.add_bookmark_end(p, self.bookmark)
            self.bookmark += 1
        self.log.bump("seq_fields")

    def _caption(self, blk):
        p = self.doc.add_paragraph(style=CAP)
        p.add_run("图" if blk.kind == "figure" else "表")
        self.number(p, blk)
        p.add_run("  ")
        self.inline(p, blk.caption)
        p.paragraph_format.keep_with_next = blk.kind == "table" or blk.keep_next
        return p

    def _figure(self, blk):
        p = self.doc.add_paragraph(style=PICTURE)
        image = self.images[id(blk)]
        width = 16 * blk.width_pct / 100
        cm = 6.67 if width <= 6.75 else 9.0 if width <= 10.5 else 13.5
        if width <= 0 or width > 16:
            raise ValueError("Invalid image width " + str(blk.width_pct))
        pic = p.add_run().add_picture(str(image), width=Cm(cm))
        if pic.height > Cm(19):
            pic.width = round(pic.width * Cm(19) / pic.height)
            pic.height = Cm(19)
        p._p.xpath(".//wp:docPr")[0].set("descr", blk.caption)
        p.paragraph_format.keep_with_next = True
        return p, self._caption(blk)

    def _table(self, blk):
        cap = self._caption(blk)
        t = self.doc.add_table(rows=len(blk.rows), cols=len(blk.rows[0]))
        t.style = "Normal Table"
        b.set_table_geometry(t, column_twips(blk))
        b.set_table_borders(t)
        b.repeat_table_header(t.rows[0])
        # Word may split a table after the repeated header unless every cell
        # of the header *and* intermediate rows has keepNext explicitly set.
        size = min(blk.size, 10.5)
        if len(blk.rows[0]) >= 8:
            size = min(9.5, size)
        last = None
        for i, (row, values) in enumerate(zip(t.rows, blk.rows)):
            put(row._tr.get_or_add_trPr(), "w:cantSplit")
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            row.height = Pt(1.82 * size)
            for cell, value in zip(row.cells, values):
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                b.set_cell_margins(
                    cell, 0, 45 if len(values) >= 7 else 65, 0, 45 if len(values) >= 7 else 65
                )
                last = cell.paragraphs[0]
                last.style = CELL
                pf = last.paragraph_format
                pf.keep_together = True
                pf.keep_with_next = i + 1 < len(blk.rows) or blk.keep_next
                pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
                self.inline(last, value)
                if size != 10.5:
                    pr = put(last._p.get_or_add_pPr(), "w:rPr")
                    for tag in ("w:sz", "w:szCs"):
                        put(pr, tag, val=round(size * 2))
                    for r in last.runs:
                        r.font.size = Pt(size)
        spacer = self.doc.add_paragraph(style=SPACER)
        spacer.paragraph_format.keep_with_next = blk.keep_next
        return cap, last

    def _equation(self, blk):
        p = self.doc.add_paragraph(style=EQUATION)
        if blk.numbered:
            p.add_run("\t")
        _math(p, self.renderer, blk.text, True)
        if blk.numbered:
            p.add_run("\t(")
            self.number(p, blk)
            p.add_run(")")
        else:
            node = p._p.find(qn("m:oMath"))
            para = OxmlElement("m:oMathPara")
            put(put(para, "m:oMathParaPr"), "m:jc").set(qn("m:val"), "center")
            para.append(node)
            p._p.append(para)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return p

    def _text_block(self, blk):
        if blk.kind == "heading":
            self.detail_number = 0
            if blk.level == 1:
                self.seen.clear()
                p = self.school.start(blk.text, blk.chapter)
            else:
                p = self.doc.add_paragraph(style=HEADING + str(blk.level))
                self.school.apply_number(p, blk.level)
        elif blk.kind == "back_heading":
            p = self.school.start(blk.text)
        elif blk.kind in ("detail", "subheading"):
            p = self.doc.add_paragraph(style=SUB)
            if blk.kind == "subheading":
                self.detail_number += 1
                p.add_run(f"（{self.detail_number}）")
        elif blk.kind in ("paragraph", "strong", "formula_note", "ordered_list_item"):
            p = self.doc.add_paragraph(style=NOTE if blk.kind == "formula_note" else BODY)
            if blk.kind == "ordered_list_item":
                if self.list_id is None:
                    self.list_id = b.ordered_list_numbering(self.doc)
                num = p._p.get_or_add_pPr().get_or_add_numPr()
                num.get_or_add_ilvl().set(qn("w:val"), "0")
                num.get_or_add_numId().set(qn("w:val"), str(self.list_id))
                put(p._p.get_or_add_pPr(), "w:ind", firstLineChars=0)
        else:
            raise ValueError("Unsupported block kind " + blk.kind)
        self.inline(p, blk.text)
        if blk.kind == "strong":
            for r in p.runs:
                r.bold = True
        return p

    def _references(self):
        if not self.bib:
            return
        self.school.start("参考文献").add_run("参考文献")
        for n, reference in enumerate(self.bib.values(), 1):
            p = self.doc.add_paragraph()
            p._p.insert(0, deepcopy(self.school.paras[467].find(qn("w:pPr"))))
            p.paragraph_format.keep_together = True
            _bookmark(p, f"nwpu_cite_{n}", self.bookmark)
            p.add_run("[")
            b.add_complex_field(p, " SEQ NWPUBibliography \\* ARABIC ", str(n))
            p.add_run("]")
            b.add_bookmark_end(p, self.bookmark)
            self.bookmark += 1
            p.add_run(" " + reference)
            self.log.bump("bibliography")

    def build(self, path, data=None):
        self.school.front(data or {}, self.inline)
        spans = []
        for blk in self.edition.blocks:
            if blk.kind != "ordered_list_item":
                self.list_id = None
            if blk.kind == "figure":
                first, last = self._figure(blk)
            elif blk.kind == "table":
                first, last = self._table(blk)
            else:
                first = last = self._equation(blk) if blk.kind == "equation" else self._text_block(blk)
                if blk.keep_next:
                    last.paragraph_format.keep_with_next = True
                if blk.keep_lines:
                    last.paragraph_format.keep_together = True
            spans.append((first, last))
            self.log.bump(blk.kind)
        for n, (start, end) in enumerate(self.edition.groups, 1):
            first = spans[start][0]
            last = spans[end][1]
            name = f"NWPUgroup{n}"
            _bookmark(first, name, self.bookmark)
            marker = first._p[-1]
            first._p.insert(int(first._p.pPr is not None), marker)
            b.add_bookmark_end(last, self.bookmark)
            self.bookmark += 1
        self._references()
        self.school.save(path)
