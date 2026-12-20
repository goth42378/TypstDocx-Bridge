"""Compare the staged edition, the Word file, its live TOC and native PDF."""

from __future__ import annotations

from collections import Counter
from itertools import zip_longest
import json
import re
from zipfile import ZipFile
import hashlib

from lxml import etree as ET
from docx.oxml.ns import qn, nsmap

from formula_batch import _signature
from nwpu_template import BODY, CAP, HEADING, PICTURE, EQUATION, CELL, CITATION
from resource_cache import fingerprint

W = "{" + nsmap["w"] + "}"
M = "{" + nsmap["m"] + "}"
ERROR = re.compile(
    r"错误[！!]\s*(?:未|找|文档|不能|不|引用|没有)|Error!\s*(?:Reference|Bookmark|No |Not |Unknown)", re.I
)


def _ensure(ok, message):
    if not ok:
        raise ValueError(message)


def _tight(text):
    return re.sub(r"[\s\u200b\u200c\u200d\ufeff]+", "", text).replace("‑", "-").replace("‐", "-")


def _text(el):
    return "".join(x.text or "" if x.tag == W + "t" else "-" for x in el.iter(W + "t", W + "noBreakHyphen"))


def _formula(el):
    text, tree, operators = _signature(el)
    # Word normalizes typographical minus/prime and elides *default*
    # separators, integral signs and hats. Compare effective operators in situ.
    text = text.replace("−", "-").replace("′", "'")
    ops = []
    for parent in el.iter(M + "acc", M + "nary", M + "d", M + "groupChr"):
        name = ET.QName(parent).localname
        props = parent.find(M + name + "Pr")
        values = {ET.QName(c).localname: c.get(M + "val") for c in props} if props is not None else {}
        if name == "d":
            ops.append(
                (name, values.get("begChr", "("), values.get("endChr", ")"), values.get("sepChr") or "")
            )
        else:
            default = {"acc": "\u0302", "nary": "∫", "groupChr": "⏟"}[name]
            ops.append((name, values.get("chr", default)))
    return fingerprint(text, repr(tree), repr(ops))


def _fields(root):
    stack = []
    output = []
    for node in root.iter(W + "fldChar", W + "instrText", W + "t", W + "noBreakHyphen"):
        if node.tag == W + "fldChar":
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                stack.append([[], [], False])
            elif kind == "separate":
                _ensure(stack, "Unmatched field separator")
                stack[-1][2] = True
            elif kind == "end":
                _ensure(stack, "Unmatched field end")
                code, result, seen = stack.pop()
                command = " ".join("".join(code).split())
                _ensure(seen and command, "Incomplete Word field")
                output.append((command, _tight("".join(result))))
        elif stack:
            if node.tag == W + "instrText":
                stack[-1][0].append(node.text or "")
            elif stack[-1][2]:
                stack[-1][1].append("-" if node.tag == W + "noBreakHyphen" else node.text or "")
    _ensure(not stack, "Unclosed Word fields")
    return output


def _style_id(p):
    style = p.find("w:pPr/w:pStyle", namespaces=nsmap)
    return style.get(W + "val") if style is not None else None


def _check_styles(styles, records):
    definitions = {s.get(W + "styleId"): s for s in styles.findall(W + "style")}
    names = {name: key for key, name in records.items()}

    def prop(name, group, tag, attr):
        key = names[name]
        chain = set()
        while key in definitions and key not in chain:
            chain.add(key)
            node = definitions[key]
            value = node.find(f"w:{group}/w:{tag}", namespaces=nsmap)
            if value is not None and value.get(W + attr) is not None:
                return value.get(W + attr)
            parent = node.find(W + "basedOn")
            key = parent.get(W + "val") if parent is not None else None
        default = styles.find(f"w:docDefaults/w:{group}Default/w:{group}/w:{tag}", namespaces=nsmap)
        return default.get(W + attr) if default is not None else None

    wanted = {
        BODY: ("Times New Roman", "宋体", 24, "both"),
        CAP: ("Times New Roman", "宋体", 21, "center"),
        CELL: ("Times New Roman", "宋体", 21, "center"),
    }
    for n, size in enumerate((32, 28, 24), 1):
        wanted[HEADING + str(n)] = ("黑体", "黑体", size, "center" if n == 1 else "left")
        wanted[f"toc {n}"] = ("Times New Roman", "宋体", 24, None)
    for name, (latin, chinese, size, align) in wanted.items():
        _ensure(name in names, "Missing style " + name)
        _ensure(
            prop(name, "rPr", "rFonts", "ascii") == latin
            and prop(name, "rPr", "rFonts", "eastAsia") == chinese,
            "Effective fonts changed: " + name,
        )
        _ensure(prop(name, "rPr", "sz", "val") == str(size), "Effective size changed: " + name)
        if align:
            _ensure(prop(name, "pPr", "jc", "val") == align, "Effective alignment changed: " + name)
        if name != CELL:
            _ensure(
                prop(name, "pPr", "spacing", "line") == "400"
                and prop(name, "pPr", "spacing", "lineRule") == "exact",
                "Expected exact 20 pt line spacing: " + name,
            )


def _blank_slots(body, tables, records):
    for index, table in enumerate(tables[:4]):
        for j, row in enumerate(table.findall(W + "tr")):
            if index == 0 and j == 0:
                _ensure(_tight(_text(row.findall(W + "tc")[-1])) == "10699", "Missing school code")
                continue
            _ensure(not _tight(_text(row.findall(W + "tc")[-1])), "Cover data was filled in blank mode")
    labels = []
    for p in body.findall(W + "p"):
        if records.get(_style_id(p), "").startswith("toc "):
            break
        txt = _tight(_text(p))
        if txt == "目录":
            break
        if txt:
            labels.append(txt)
    # Check the ordered, whitespace-normalized labels from the pinned guide.
    # The template and its title-page text are supplied only at runtime.
    expected = "36adedd6a2bb3344628227aaccdda52e2fedd56d351d96b3ffaec6355f9817ed"
    digest = hashlib.sha256("\n".join(labels).encode("utf-8")).hexdigest()
    _ensure(digest == expected, "Blank title or abstract slots no longer match the guide")


def _snapshot(path, info, final):
    with ZipFile(path) as archive:
        r = ET.fromstring(archive.read("word/document.xml"))
        styles = ET.fromstring(archive.read("word/styles.xml"))
        rels = ET.fromstring(archive.read("word/_rels/document.xml.rels"))
        files = {rel.get("Id"): rel.get("Target") for rel in rels}
        _ensure(
            not any(rel.get("TargetMode") == "External" for rel in rels), "Unexpected external relationship"
        )
        _ensure(
            "docProps/custom.xml" not in archive.namelist()
            and not any(n.startswith("customXml/") for n in archive.namelist()),
            "Unexpected template editor metadata",
        )
        _ensure(
            not any(
                n.startswith(("word/embeddings/", "word/comments", "word/vbaProject"))
                for n in archive.namelist()
            ),
            "Unexpected template objects or comments",
        )
        data = {}
        images = []
        for img in r.iter(qn("a:blip")):
            target = files[img.get(qn("r:embed"))]
            if target not in data:
                data[target] = hashlib.sha256(archive.read("word/" + target)).hexdigest()
            images.append(data[target])
    body = r.find(W + "body")
    records = {
        s.get(W + "styleId"): s.find(W + "name").get(W + "val")
        for s in styles.findall(W + "style")
        if s.find(W + "name") is not None
    }
    required = {HEADING + str(n) for n in (1, 2, 3)} | {BODY, PICTURE, CAP, CELL, EQUATION, CITATION}
    _ensure(required.issubset(records.values()), "Missing school template styles")
    _check_styles(styles, records)
    sections = list(body.iter(W + "sectPr"))
    expected_sections = (
        4
        + len(info["chapters"])
        + info["block_counts"].get("back_heading", 0)
        + int(bool(info["citation_keys"]))
    )
    _ensure(len(sections) == expected_sections, "Section count changed")
    for n, sec in enumerate(sections):
        dim = sec.find(W + "pgSz")
        margin = sec.find(W + "pgMar")
        _ensure(dim is not None and margin is not None, "Missing page geometry")
        sizes = [int(dim.get(W + k)) for k in ["w", "h"]] + [
            int(margin.get(W + k)) for k in ("top", "bottom", "left", "right")
        ]
        _ensure(
            all(abs(a - b) <= 2 for a, b in zip(sizes, [11907, 16840, 1440, 1440, 1418, 1418])),
            "Page layout differs from the 2025 guide",
        )
        if n > 0:
            st = sec.find(W + "type")
            _ensure(
                st is not None and st.get(W + "val") == "oddPage",
                "Chapter or front section must start on an odd page",
            )
        for tag in ("headerReference", "footerReference"):
            _ensure(
                {"even", "default"} <= {rel.get(W + "type") for rel in sec.findall(W + tag)},
                "Missing even/odd header or footer",
            )
    tables = body.findall(W + "tbl")
    _ensure(len(tables) == 4 + len(info["table_numbers"]), "Body tables or cover slots missing")
    if info["front"] == "blank":
        _blank_slots(body, tables, records)
    headers = []
    for tbl in tables[4:]:
        width = tbl.find("w:tblPr/w:tblW", namespaces=nsmap)
        _ensure(
            width is not None
            and width.get(W + "type") == "dxa"
            and abs(int(width.get(W + "w")) - 9071) <= 2,
            "Expected a full-width table",
        )
        for edge in ("top", "bottom"):
            rule = tbl.find("w:tblPr/w:tblBorders/w:" + edge, namespaces=nsmap)
            _ensure(
                rule is not None and rule.get(W + "val") == "single" and rule.get(W + "sz") == "12",
                "Missing 1.5 pt table border",
            )
        rows = tbl.findall(W + "tr")
        _ensure(
            rows and rows[0].find("w:trPr/w:tblHeader", namespaces=nsmap) is not None, "Missing table header"
        )
        for cell in rows[0].findall(W + "tc"):
            line = cell.find("w:tcPr/w:tcBorders/w:bottom", namespaces=nsmap)
            _ensure(line is not None and line.get(W + "sz") == "8", "Missing 1 pt table header rule")
        headers.append([len(row.findall(W + "tc")) for row in rows])
    _ensure(len(images) == len(info["figure_numbers"]), "Image occurrence count changed")
    bookmarks = [x.get(W + "name") for x in r.iter(W + "bookmarkStart")]
    _ensure(len(bookmarks) == len(set(bookmarks)), "Duplicate bookmarks")
    actual = set(bookmarks)
    fields = _fields(r)
    counts = Counter(code.split()[0] for code, _ in fields)
    _ensure(counts["TOC"] == 1, "Expected one live TOC")
    _ensure(counts["REF"] == info["resolved_refs"] + info["citation_occurrences"], "Wrong REF count")
    expected_seq = len(info["numbered_equations"]) + len(info["figure_numbers"]) + len(info["table_numbers"])
    _ensure(
        counts["SEQ"] == expected_seq + len(info["citation_keys"]) and counts["STYLEREF"] == expected_seq,
        "Object numbering field count changed",
    )
    for code, value in fields:
        kind, *args = code.split()
        if kind in ("REF", "PAGEREF"):
            _ensure(args and args[0] in actual and value, "Broken bookmark or empty field: " + code)
        _ensure(kind in ("REF", "PAGEREF", "TOC", "STYLEREF", "SEQ"), "Unexpected field: " + kind)
    ps = body.findall(W + "p")
    outline = []
    entries = []
    toc_targets = []
    labels = {"table": [], "figure": [], "equation": []}
    for p in ps:
        style = records.get(_style_id(p), "")
        s = _tight(_text(p))
        if style.startswith(HEADING) and s != "目录":
            outline.append((int(style[-1]), s))
            if final:
                toc_targets.extend(
                    x.get(W + "name")
                    for x in p.iter(W + "bookmarkStart")
                    if x.get(W + "name", "").startswith("_Toc")
                )
        if re.fullmatch(r"toc [123]", style):
            entries.append((int(style[-1]), s))
        if style == CAP:
            match = re.match(r"^(图|表)(\d+-\d+)", _text(p))
            _ensure(match, "Object caption without number: " + s[:20])
            labels["figure" if match[1] == "图" else "table"].append(match[2])
        if style == EQUATION and s:
            m = re.fullmatch(r"\((\d+-\d+)\)", s)
            _ensure(m, "Invalid equation number: " + s[:40])
            labels["equation"].append(m[1])
    for kind, key in [
        ("figure", "figure_numbers"),
        ("table", "table_numbers"),
        ("equation", "numbered_equations"),
    ]:
        _ensure(labels[kind] == info[key], kind + " numbering or order changed")
    _ensure(len(outline) == info["toc_count"], "Unexpected outline size")
    _ensure(
        [s for level, s in outline if level == 1][2 : 2 + len(info["chapters"])]
        == [_tight(t["heading"]) for t in info["chapters"]],
        "Chapter titles or sequence changed",
    )
    pages = [(code.split()[1], value) for code, value in fields if code.startswith("PAGEREF ")]
    if final:
        _ensure(len(entries) == len(pages) == len(outline), "TOC count disagrees with source outline")
        _ensure(toc_targets == [k for k, v in pages], "TOC target order disagrees with chapter headings")
        for i, ((level, title), (other, row), (_, num)) in enumerate(zip(outline, entries, pages), 1):
            _ensure(level == other and row.endswith(title + num), f"TOC text or level differs at entry {i}")
    else:
        _ensure(not entries and not pages, "Unexpected guide TOC sample entries")
    # Include cover fields, captions, bibliography and every table cell.
    texts = [
        _text(p)
        for p in body.iter(W + "p")
        if not records.get(_style_id(p), "").startswith("toc ")
        and not any(" TOC " in (x.text or "") for x in p.iter(W + "instrText"))
        and not (not _text(p) and [x.get(W + "fldCharType") for x in p.iter(W + "fldChar")] == ["end"])
    ]
    _ensure(not any(ERROR.search(t) for t in texts), "Word error text found")
    formula = [
        _formula(o)
        for o in body.iter(M + "oMath")
        if not any(records.get(_style_id(p), "").startswith("toc ") for p in o.iterancestors(W + "p"))
    ]
    _ensure(len(formula) == info["editable_math"], "Editable math count differs from source")
    stable = [(code, value) for code, value in fields if not code.startswith(("TOC ", "PAGEREF "))]
    summary = dict(
        math=len(formula),
        tables=len(headers),
        figures=len(images),
        outline=len(outline),
        entries=len(entries),
        sections=len(sections),
        text_paragraphs=len(texts),
        fields=dict(counts),
    )
    return (
        dict(
            text=texts, formulas=formula, media=images, table_shape=headers, fields=stable, outline=outline
        ),
        summary,
        entries,
        pages,
    )


def audit_draft(path, info):
    return _snapshot(path, info, False)[1]


def compare_saved(draft, saved, info):
    before = _snapshot(draft, info, False)[0]
    after, summary, entries, pages = _snapshot(saved, info, True)
    for area in before:
        if before[area] != after[area]:
            idx = next(i for i, (a, b) in enumerate(zip_longest(before[area], after[area]), 1) if a != b)
            raise ValueError(f"Word changed {area} at item {idx}. Verify the saved copy.")
    return summary, entries, pages


def _chars(raw):
    for block in raw["blocks"]:
        for line in block.get("lines", []):
            for span in line["spans"]:
                for c in span["chars"]:
                    if c["c"].strip() and c["c"] not in "\u200b\u200d\u00ad\ufeff":
                        yield c["c"], c["bbox"], span["font"], c["origin"]


def _ids(items):
    return Counter((c, round(x, 2), round(y, 2)) for c, _, _, (x, y) in items)


def _layout(doc, info, word):
    import pymupdf

    captions = {"图": [], "表": []}
    images = []
    gaps = {}
    clips = []
    geometry = []
    for page in doc:
        n = page.number + 1
        raw = page.get_text("rawdict", flags=0)
        chars = list(_chars(raw))
        lost = _ids(chars) - _ids(_chars(page.get_text("rawdict", flags=pymupdf.TEXT_CLIP)))
        if lost:
            clips.append((n, len(lost)))
        if ERROR.search(page.get_text()):
            raise ValueError(f"Word field error on proof page {n}")
        for item in page.get_image_info():
            x0, y0, x1, y1 = item["bbox"]
            _ensure(x0 >= 68 and x1 < 528 and y0 > 60 and y1 < 782, f"Figure outside body on page {n}")
            images.append((n, y1))
        for block in raw["blocks"]:
            for line in block.get("lines", []):
                letters = [c for span in line["spans"] for c in span["chars"]]
                text = "".join(c["c"] for c in letters)
                label = re.match(r"^\s*(图|表)\s*(\d+)[-‐‑](\d+)\s+", text)
                if label and abs(line["spans"][0]["size"] - 10.5) < 0.3:
                    captions[label[1]].append((label[2] + "-" + label[3], n, line["bbox"][1]))
                compact = [c for c in letters if c["c"].strip()]
                eq = re.search(r"\((\d+)[-‐‑](\d+)\)$", "".join(c["c"] for c in compact))
                if not eq:
                    continue
                box = pymupdf.Rect(compact[eq.start()]["bbox"]) | pymupdf.Rect(compact[eq.end() - 1]["bbox"])
                if not 518 <= box.x1 <= 530:
                    continue
                key = eq[1] + "-" + eq[2]
                right = [
                    r[2]
                    for _, r, font, _ in chars
                    if "Math" in font
                    and r[1] < box.y1 - 1
                    and r[3] > box.y0 + 1
                    and r[0] < box.x0 + 3
                    and r[2] < box.x1 + 10
                ]
                if not right:
                    continue
                _ensure(key not in gaps, "Duplicate equation number in PDF: " + key)
                gaps[key] = (round(box.x0 - max(right), 2), n)
                geometry.append(round(box.x1, 2))
    _ensure(not clips, "Clipped characters on PDF pages (page,count): " + str(clips[:12]))
    _ensure(
        list(gaps) == info["numbered_equations"],
        "Equation numbers displaced or missing in the proof: "
        + str(sorted(set(info["numbered_equations"]) - gaps.keys())[:8]),
    )
    close = [(key, n, gap) for key, (gap, n) in gaps.items() if gap < 4]
    _ensure(not close, "Check spacing between formula and number (number,page,pt): " + str(close[:10]))
    _ensure(len(images) == len(info["figure_numbers"]), "PDF image count differs from source")
    for kind, key in [("图", "figure_numbers"), ("表", "table_numbers")]:
        _ensure(
            [r[0] for r in captions[kind]] == info[key],
            "Missing, displaced or wrongly styled captions: " + kind,
        )
    for (num, page, y), (img, bottom) in zip(captions["图"], images):
        _ensure(img == page and bottom <= y + 5, f"Figure and caption separated or overlapping: {num}")
    for (num, page, _), table in zip(captions["表"], word["tables"]):
        _ensure(table["start"] == page, f"Table and caption separated: {num}")
    return dict(
        equation_labels=len(gaps),
        min_label_gap_pt=min((t[0] for t in gaps.values()), default=None),
        equation_right_edge_pt=[min(geometry), max(geometry)] if geometry else [],
        clipped_characters=0,
        figure_pairs=len(images),
        table_pairs=len(word["tables"]),
    )


def _page_number(doc, page):
    at = doc[page - 1]
    nums = [_tight(b[4]) for b in at.get_text("blocks", flags=0) if b[1] > 770 and _tight(b[4])]
    _ensure(
        len(nums) == 1 and re.fullmatch(r"\d+|[IVXLCDM]+", nums[0]),
        f"Cannot verify footer on PDF page {page}",
    )
    return nums[0]


def verify_word(draft, job, info):
    import pymupdf

    word = json.loads((job / "word.json").read_text("utf-8-sig"))
    _ensure(
        word["field_results"] and word["field_results"][-1] == 0,
        "Word reported an error updating its fields",
    )
    summary, entries, pages = compare_saved(draft, job / "candidate.docx", info)
    _ensure(word["sections"] == summary["sections"], "Wrong Word section count")
    for kind, count in [("tables", summary["tables"]), ("groups", info["same_page_groups"])]:
        items = word[kind]
        _ensure(len(items) == count, f"Missing Word page ranges: {kind}")
        split = [i for i in items if i["start"] != i["end"]]
        _ensure(not split, f"Split {kind}: {split[:10]}")
    checked = []
    with pymupdf.open(job / "proof.pdf") as doc:
        _ensure(len(doc) == word["pages"], "Word and proof page counts differ")
        bookmarks = doc.get_toc()
        extra = word["toc"]
        _ensure(len(bookmarks) == len(entries), "Native Word PDF outline is incomplete")
        if extra:
            _ensure(len(extra) == len(entries), "Word did not return every TOC bookmark")
        for i, ((level, entry), (name, shown), (depth, title, physical)) in enumerate(
            zip(entries, pages, bookmarks)
        ):
            _ensure(1 <= physical <= len(doc) and depth == level, f"PDF outline mismatch at entry {i+1}")
            # Word's PDF outline may omit symbols (notably the degree sign).
            # Use the actual printed heading, without the running header.
            title = entry[: -len(shown)]
            page_text = _tight(
                "".join(
                    block[4]
                    for block in doc[physical - 1].get_text("blocks", flags=0)
                    if block[3] > 72 and block[1] < 760
                )
            )
            _ensure(title and title in page_text, f"Heading not visible on its target page at entry {i+1}")
            _ensure(_page_number(doc, physical) == shown, f"Printed page mismatch at TOC entry {i+1}")
            if extra:
                rec = extra[i]
                _ensure(
                    rec["bookmark"] == name
                    and rec["shown"] == rec["actual"]
                    and rec["physical"] == physical,
                    f"Word bookmark mismatch at TOC entry {i+1}",
                )
            checked.append(dict(bookmark=name, title=title, page=shown, physical=physical, level=level))
        _ensure(
            all(c["physical"] % 2 == 1 for c in checked if c["level"] == 1),
            "A chapter starts on an even page",
        )
        _ensure(
            checked[0]["page"] == "I" and checked[2]["page"] == "1", "Unexpected Roman or decimal restart"
        )
        layout = _layout(doc, info, word)
    (job / "toc-verified.json").write_text(json.dumps(checked, ensure_ascii=False, indent=2), "utf8")
    return dict(
        docx=summary,
        layout=layout,
        pages=word["pages"],
        word_version=word["version"],
        timings=word["timings"],
        toc_verified=len(checked),
        independent_com_checks=len(extra),
        page_mismatches=0,
        table_splits=0,
        same_page_groups=len(word["groups"]),
        group_splits=0,
    )
