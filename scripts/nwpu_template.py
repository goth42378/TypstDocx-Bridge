"""The academic-doctor slots of the local NWPU 2025 Word guide.

This module ships layout code only. No guide, thesis or personal details are
redistributed. The slot map below is bound to one verified guide revision.
"""

from __future__ import annotations

from copy import deepcopy
import re
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.parts.hdrftr import HeaderPart
from docx.text.paragraph import Paragraph
from lxml import etree as ET

import build_docx as b
from resource_cache import file_digest

GUIDE_SHA256 = "ade6fd33713853dfaa93404d14bf305500545895df5bf650ce419c9fe28ae7d8"
GUIDE_NAME = "西北工业大学研究生学位论文写作指南（2025版）"
HEADING = "西工大博士标题"
BODY, CAP, PICTURE = "NUDT正文", "图表题注", "NUDT图"
EQUATION, CELL, SPACER = "学位论文公式", "学位论文表内文字", "学位论文表后间距"
CITATION, NOTE, SUB = "学位论文文献标引", "学位论文公式说明", "学位论文四级标题"
NS = {
    "w": qn("w:p")[1:].split("}")[0],
    "r": qn("r:id")[1:].split("}")[0],
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


def xp(node, query):
    return ET.XPath(query, namespaces=NS)(node)


def remove(el):
    if el is not None and el.getparent() is not None:
        el.getparent().remove(el)


def put(parent, tag, **attrs):
    elem = parent.find(qn(tag))
    if elem is None:
        elem = OxmlElement(tag)
        parent.append(elem)
    for k, v in attrs.items():
        elem.set(qn("w:" + k), str(v))
    return elem


def clone_slot(source):
    item = deepcopy(source)
    for e in xp(
        item,
        ".//mc:AlternateContent|.//w:pict|.//w:drawing|.//w:commentRangeStart|"
        ".//w:commentRangeEnd|.//w:commentReference|.//w:lastRenderedPageBreak|"
        ".//w:bookmarkStart|.//w:bookmarkEnd|.//w:footnoteReference|.//w:endnoteReference|"
        './/w:highlight[not(@w:val="none")]|.//w:shd[@w:fill="FFFF00"]',
    ):
        remove(e)
    return item


def write_slot(container, value):
    nodes = xp(container, ".//w:t")
    if not nodes:
        p = xp(container, ".//w:p")[-1]
        r = OxmlElement("w:r")
        p.append(r)
        nodes = [put(r, "w:t")]
    for i, t in enumerate(nodes):
        t.text = value if i == 0 else ""
        t.set(qn("xml:space"), "preserve")


def install_styles(doc):
    styles = doc.styles
    for name in (BODY, PICTURE, CAP, HEADING + "1", HEADING + "2", HEADING + "3"):
        if name not in styles:
            raise ValueError("Guide missing required Word style: " + name)
    for name in (EQUATION, CELL, SPACER, NOTE, SUB):
        s = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        s.base_style = styles[BODY]
        b.set_style_font(s, "Times New Roman", "宋体", 10.5 if name in (CELL, SPACER) else 12)
        pr = s.element.get_or_add_pPr()
        put(pr, "w:ind", firstLine=0, firstLineChars=0)
        put(pr, "w:spacing", before=0, after=0, line=240, lineRule="auto")
        if name == EQUATION:
            put(pr, "w:jc", val="left")
            put(pr, "w:keepLines")
            put(pr, "w:spacing", before=60, after=60)
            b.set_style_tab_stops(s, [(4535 / 1440, "center"), (9071 / 1440, "right")])
        elif name == SPACER:
            put(pr, "w:spacing", line=80, lineRule="exact")
        elif name == CELL:
            put(pr, "w:jc", val="center")
        else:
            put(pr, "w:spacing", line=400, lineRule="exact")
            if name == SUB:
                put(pr, "w:ind", left=480)
                put(pr, "w:keepNext")
    cite = styles.add_style(CITATION, WD_STYLE_TYPE.CHARACTER)
    b.set_style_font(cite, "Times New Roman", "宋体", 12)
    cite.font.superscript = True
    pr = styles[BODY].element.get_or_add_pPr()
    put(pr, "w:spacing", before=0, after=0, line=400, lineRule="exact")
    put(pr, "w:ind", firstLine=480, firstLineChars=200)
    put(pr, "w:jc", val="both")
    b.set_style_font(styles[BODY], "Times New Roman", "宋体", 12)
    for level, size in enumerate((16, 14, 12), 1):
        style = styles[HEADING + str(level)]
        pr = style.element.get_or_add_pPr()
        put(pr, "w:spacing", beforeLines=50, afterLines=0, before=0, after=0, line=400, lineRule="exact")
        put(pr, "w:outlineLvl", val=level - 1)
        put(pr, "w:jc", val="center" if level == 1 else "left")
        put(pr, "w:keepNext")
        put(pr, "w:keepLines")
        put(pr, "w:ind", firstLine=0, firstLineChars=0)
        b.set_style_font(style, "黑体", "黑体", size, "000000")
        for k in ("b", "bCs"):
            put(style.element.get_or_add_rPr(), "w:" + k, val=0)
        toc = styles[f"toc {level}"]
        tp = toc.element.get_or_add_pPr()
        put(tp, "w:ind", left=(level - 1) * 480, leftChars=(level - 1) * 200, firstLine=0, firstLineChars=0)
        put(tp, "w:spacing", before=0, after=0, beforeLines=0, afterLines=0, line=400, lineRule="exact")
        b.set_style_font(toc, "Times New Roman", "宋体", 12)
        for k in ("caps", "smallCaps", "b", "bCs", "i", "iCs"):
            put(toc.element.get_or_add_rPr(), "w:" + k, val=0)
        tabs = put(tp, "w:tabs")
        tabs.clear()
        put(tabs, "w:tab", val="right", leader="dot", pos=9061)
    pr = styles[PICTURE].element.get_or_add_pPr()
    put(pr, "w:spacing", before=100, after=0, line=240, lineRule="auto")
    put(pr, "w:keepNext")
    pr = styles[CAP].element.get_or_add_pPr()
    put(pr, "w:spacing", before=0, after=0, beforeLines=0, afterLines=0, line=400, lineRule="exact")
    put(pr, "w:ind", firstLine=0, firstLineChars=0)
    put(pr, "w:keepLines")
    b.set_style_font(styles[CAP], "Times New Roman", "宋体", 10.5)


def _info(data, key):
    value = data.get("info", {}).get(key, "")
    if key == "submit-date" and isinstance(value, dict):
        year, month = value.get("year"), value.get("month")
        return f"{year}年{month}月" if year and month else ""
    if isinstance(value, list):
        return " ".join(str(v) for v in value)
    if not isinstance(value, (int, str)):
        raise ValueError("Unsupported front matter value: " + key)
    return str(value)


class SchoolDocument:
    def __init__(self, guide: Path, first: int):
        if file_digest(guide) != GUIDE_SHA256:
            raise ValueError(
                "NWPU layout needs the verified 2025 academic-doctor guide; no template fallback"
            )
        self.doc = Document(guide)
        self.body = self.doc.element.body
        self.slots = list(self.body)
        self.paras = [p._p for p in self.doc.paragraphs]
        self.sections = [deepcopy(s._sectPr) for s in self.doc.sections]
        if len(self.paras) != 576 or len(self.sections) != 11:
            raise ValueError("Unexpected guide structure")
        for e in self.slots:
            self.body.remove(e)
        # Delete example-only relationships before adding images and headers.
        # The header/footer slots used below are internal to the pinned guide.
        keep = {"rId7", "rId8", "rId9", "rId10", "rId11", "rId12", "rId13", "rId16", "rId22", "rId6"}
        for key, rel in list(self.doc.part.rels.items()):
            if rel.is_external or (
                key not in keep
                and rel.reltype.rsplit("/", 1)[-1] in ("oleObject", "header", "footer", "image", "hyperlink")
            ):
                del self.doc.part.rels[key]
        # Do not inherit the editor IDs, WPS revision records or timestamps of
        # the guide. These properties are not part of the academic layout.
        package = self.doc.part.package
        for key, rel in list(package.rels.items()):
            if rel.reltype.rsplit("/", 1)[-1] in ("custom-properties", "extended-properties"):
                del package.rels[key]
        for key, rel in list(self.doc.part.rels.items()):
            if rel.reltype.rsplit("/", 1)[-1] == "customXml":
                del self.doc.part.rels[key]
        core = package.core_properties
        for node in list(core._element):
            if ET.QName(node).localname in ("lastPrinted", "created", "modified", "revision"):
                core._element.remove(node)
        install_styles(self.doc)
        self.num = b.attach_heading_numbering(self.doc, first, school=True)
        self.current = None
        self.started = False
        self.first = first
        settings = self.doc.settings.element
        put(settings, "w:evenAndOddHeaders")
        put(settings, "w:removePersonalInformation")
        put(settings, "w:view", val="print")
        put(settings, "w:zoom", percent=100)
        m = put(settings, "m:mathPr")
        put(m, "m:mathFont").set(qn("m:val"), "Cambria Math")
        put(settings, "w:updateFields", val="false")
        props = self.doc.core_properties
        props.title = "博士学位论文"
        props.author = props.last_modified_by = props.comments = props.subject = ""

    def _section(self, index, header, footer, number=None, restart=None, cover=False):
        section = deepcopy(self.sections[index])
        for t in ("headerReference", "footerReference", "type", "pgNumType", "titlePg"):
            for el in section.findall(qn("w:" + t)):
                remove(el)
        choices = [
            ("header", header, "default"),
            ("header", "rId22" if cover else "rId10", "even"),
            ("footer", footer, "default"),
            ("footer", footer, "even"),
        ]
        for i, (role, key, which) in enumerate(choices):
            el = OxmlElement("w:" + role + "Reference")
            el.set(qn("w:type"), which)
            el.set(qn("r:id"), key)
            section.insert(i, el)
        typ = OxmlElement("w:type")
        typ.set(qn("w:val"), "nextPage" if cover else "oddPage")
        section.insert(len(choices), typ)
        if number:
            e = OxmlElement("w:pgNumType")
            e.set(qn("w:fmt"), number)
            if restart is not None:
                e.set(qn("w:start"), str(restart))
            section.find(qn("w:cols")).addprevious(e)
        return section

    def _end(self, section):
        p = self.doc.add_paragraph()
        pr = p._p.get_or_add_pPr()
        put(pr, "w:spacing", before=0, after=0, line=20, lineRule="exact")
        pr.append(section)

    def blank(self):
        p = self.doc.add_paragraph()
        pr = p._p.get_or_add_pPr()
        put(pr, "w:spacing", before=0, after=0, line=240, lineRule="auto")
        put(pr, "w:ind", firstLine=0, firstLineChars=0)
        put(put(pr, "w:rPr"), "w:sz", val=24)

    def _header(self, title, chapter=None):
        header = HeaderPart.new(self.doc.part.package)
        original = self.doc.part.related_parts["rId12"].element
        for element in list(header.element):
            header.element.remove(element)
        for element in original:
            header.element.append(deepcopy(element))
        p = Paragraph(header.element.find(qn("w:p")), self.doc)
        p.clear()
        if chapter is not None:
            b.add_complex_field(p, ' STYLEREF "西工大博士标题1" \\n ', f"第{chapter}章")
            p.add_run("  ")
            b.add_complex_field(p, ' STYLEREF "西工大博士标题1" ', title)
        else:
            p.add_run(title)
        return self.doc.part.relate_to(header, RT.HEADER)

    def _cover(self, data):
        # Attachment 1, academic outer cover. Retain blank lines and editable cells.
        cover = [clone_slot(x) for x in self.slots[103:134]]
        tables = [e for e in cover if e.tag == qn("w:tbl")]
        keys = [
            [None, "class-no", "confidentiality", "student-id"],
            ["title", "title-line2"],
            ["author"],
            ["major", "supervisor", "department", "submit-date"],
        ]
        if len(tables) != len(keys):
            raise ValueError("Unexpected academic cover tables")
        for table, fields in zip(tables, keys):
            rows = table.findall(qn("w:tr"))
            if len(rows) != len(fields):
                raise ValueError("Unexpected cover rows")
            for row, k in zip(rows, fields):
                if k is None:
                    continue
                value = _info(data, k)
                title = data.get("info", {}).get("title")
                if k in ("title", "title-line2") and isinstance(title, list):
                    value = " ".join(title[1:]) if k == "title-line2" else title[0]
                write_slot(row.findall(qn("w:tc"))[-1], value or " ")
        for e in cover:
            self.body.append(e)
        self.doc.add_page_break()
        # Attachment 2, academic Chinese/English doctor title pages.
        labels = {
            168: "title",
            176: "major",
            177: "author",
            178: "supervisor",
            181: "submit-date",
            264: "title-en",
            269: "author-en",
            271: "supervisor-en",
            282: "major-en",
            288: "submit-date-en",
        }
        for start, end in [(157, 182), (261, 289)]:
            if start == 261:
                self.doc.add_page_break()
            for i in range(start, end):
                el = clone_slot(self.paras[i])
                key = labels.get(i)
                if key:
                    self._title_slot(el, i, _info(data, key))
                self.body.append(el)
        self._end(self._section(0, "rId22", "rId6", cover=True))

    @staticmethod
    def _title_slot(el, i, value):
        nodes = xp(el, "w:r/w:t")
        if i in (168, 176, 177, 178):
            if value:
                # The label and fill line are separate runs in the native guide.
                start = next((j + 1 for j, t in enumerate(nodes) if "：" in (t.text or "")), len(nodes))
                if start >= len(nodes):
                    raise ValueError("No editable title-page slot at guide paragraph " + str(i))
                for j, t in enumerate(nodes[start:]):
                    t.text = value if j == 0 else ""
                    t.set(qn("xml:space"), "preserve")
            else:
                for t in nodes:
                    t.text = re.sub("[Xx]", " ", t.text or "")
                    t.set(qn("xml:space"), "preserve")
        elif i == 181 and not value:
            return
        elif i in (264, 282):
            replaced = False
            for t in nodes:
                old = t.text or ""
                if re.search("[Xx]", old):
                    t.text = re.sub("[Xx]+(?: +[Xx]+)*", value if not replaced else "", old)
                    replaced = True
                    t.set(qn("xml:space"), "preserve")
        else:
            write_slot(el, value or " ")

    def front(self, data, inline):
        self._cover(data)
        for i, kw, idx, h, reset, key in [
            (332, 345, 1, "rId7", 1, "abstract"),
            (364, 375, 2, "rId9", None, "abstract-en"),
        ]:
            self.blank()
            title = clone_slot(self.paras[i])
            put(title.get_or_add_pPr(), "w:outlineLvl", val=0)
            self.body.append(title)
            self.blank()
            detail = data.get(key, {})
            for text in detail.get("content", "").split("\n\n"):
                inline(self.doc.add_paragraph(style=BODY), text)
            self.blank()
            label = clone_slot(self.paras[kw])
            for t in xp(label, "w:r/w:t")[2 if i == 332 else 1 :]:
                remove(t.getparent())
            self.body.append(label)
            if detail.get("keywords"):
                Paragraph(label, self.doc).add_run(("；" if i == 332 else "; ").join(detail["keywords"]))
            self._end(self._section(idx, h, "rId8", "upperRoman", reset))
        self.blank()
        title = clone_slot(self.paras[395])
        put(title.get_or_add_pPr(), "w:outlineLvl", val=9)
        self.body.append(title)
        self.blank()
        b.add_complex_field(self.doc.add_paragraph(), ' TOC \\o "1-3" \\h \\z \\u ', "目录")
        self._end(self._section(3, "rId11", "rId8", "upperRoman"))

    def start(self, title, chapter=None):
        if self.current is not None:
            self._end(self.current)
        header = self._header(title, chapter)
        self.current = self._section(
            4 if chapter is not None else 6, header, "rId13", "decimal", None if self.started else 1
        )
        self.started = True
        p = self.doc.add_paragraph(style=HEADING + "1")
        if chapter is not None:
            self.active = b.chapter_numbering(self.doc, self.num, chapter)
            self.apply_number(p, 1)
        self.blank()
        return p

    def apply_number(self, p, level):
        num = p._p.get_or_add_pPr().get_or_add_numPr()
        num.get_or_add_ilvl().set(qn("w:val"), str(level - 1))
        num.get_or_add_numId().set(qn("w:val"), str(self.active))

    def save(self, path):
        if self.current is None:
            raise ValueError("Empty document")
        self.body.append(self.current)
        linked = {
            v for el in self.body.iter() for k, v in el.attrib.items() if k.startswith("{" + NS["r"] + "}")
        }
        for key, rel in list(self.doc.part.rels.items()):
            if rel.reltype in (RT.HEADER, RT.FOOTER) and key not in linked:
                del self.doc.part.rels[key]
        self.doc.save(path)
