"""Behavioral tests for the native NWPU route. Use only temporary, fictional input."""

from __future__ import annotations

import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from docx import Document

SKILL = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL / "scripts"))
import build_docx as b
from export_nwpu import DRAFT, publish
from formula_batch import FormulaRenderer
from nwpu_audit import audit_draft
from nwpu_job import check_locations, combine, compare_sources, resolve_guide
from nwpu_writer import column_twips
from resource_cache import Resources, file_digest, fingerprint
from stage_project import stage_project
from thesis_source import Edition, Reader, check_edition
from verify_source_manifest import verify_manifest

HAS_MATH = all(os.getenv(k) for k in ("TYPSTDOCX_TINYMIST", "TYPSTDOCX_MML2OMML"))
HAS_NATIVE = HAS_MATH and os.getenv("TYPSTDOCX_NODE") and os.getenv("TYPSTDOCX_GUIDE")


class NativeTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name).resolve()
        self.root = self.folder / "sources"
        self.root.mkdir()
        self.entry = self.root / "main.typ"

    def read(self, source):
        self.entry.write_text(source, encoding="utf-8")
        return Reader(self.root).read(self.entry)

    def invoke(self, *args, code=0):
        command = [sys.executable, "-B", str(SKILL / "scripts/export_nwpu.py"), *map(str, args)]
        proc = subprocess.run(
            command,
            cwd=self.folder,
            capture_output=True,
            encoding="utf-8",
            errors="replace",
            env={**os.environ, "PYTHONUTF8": "1", "PYTHONDONTWRITEBYTECODE": "1"},
            timeout=140,
        )
        self.assertEqual(proc.returncode, code, proc.stdout + proc.stderr)
        return proc

    def test_layout_and_content_between_nested_includes(self):
        (self.root / "intro.typ").write_text("= Test\n\nFirst.", encoding="utf8")
        (self.root / "body.typ").write_text("== Another\n\nBody.", encoding="utf8")
        ed = self.read(
            '#show: nwpu-thesis.with(degree: "doctor")\n#counter(heading).update(1)\n'
            '#include "intro.typ"\n\nMiddle.\n\n#include "body.typ"\n\nLast.'
        )
        self.assertEqual(ed.heading_start, 2)
        self.assertEqual(
            [x.text for x in ed.blocks], ["Test", "First.", "Middle.", "Another", "Body.", "Last."]
        )
        self.assertEqual(ed.blocks[2].source, self.entry)

    def test_equation_label_on_following_line_and_repeated_unnumbered(self):
        ed = self.read(
            "= Test\n\n$ a = 1 $\n<first>\n\n$ b = 2 $ <->\n\n$ c = 3 $\n<->\n\n"
            "$ d = 4 $ <last>\n\nSee @eqt:first and @last."
        )
        summary = check_edition(ed, 4)
        self.assertEqual(summary["resolved_refs"], 2)
        self.assertEqual([x.number for x in ed.blocks if x.kind == "equation"], ["4-1", "", "", "4-2"])
        self.assertEqual([x.numbered for x in ed.blocks if x.kind == "equation"], [True, False, False, True])

    def test_join_preserves_block_groups_and_cross_references(self):
        joined = Edition()
        combine(joined, self.read("= One\n\nSee @eqt:second."))
        combine(joined, self.read("= Two\n\n#block(breakable: false)[\nText\n\n$ y = 3 $ <second>\n]"))
        r = check_edition(joined, 2)
        self.assertEqual(joined.groups, [(3, 4)])
        self.assertEqual(joined.blocks[-1].number, "3-1")
        self.assertEqual(r["resolved_refs"], 1)
        self.assertTrue(joined.blocks[3].keep_next)

    def test_unknown_content_and_bad_structure_block(self):
        for source in (
            "#unknown[body]",
            'Text #eval("a")',
            "- unsupported",
            "=== Deep\n\n===== Text",
            "#include someVariable",
            "#block(breakable: false)[Open",
            "#captab(caption:[A],label:<tab:a>)[\n|A|B|\n|1|\n]",
            "#captab(caption:[A],label:<tab:a>,body:[lost])[\n|A|\n]",
            '#bibliography("a.bib", style:"apa")',
            "Unpaired $x",
            "a /* comments */ b",
            "#show: doc.with(graduate: false)",
        ):
            with self.subTest(source=source), self.assertRaises(ValueError):
                self.read("= Test\n\n" + source)

    def test_mixed_paths_missing_or_outside(self):
        (self.folder / "outside.typ").write_text("= Outside", "utf8")
        for text in (
            '#include "../outside.typ"',
            '#include "main.typ"',
            '#capfig(image("missing.svg"),caption:[Chart], label:<fig:t>)',
        ):
            with self.subTest(text=text), self.assertRaises(ValueError):
                self.read("= Inside\n\n" + text)

    def test_unknown_or_duplicate_targets_are_not_bibliography(self):
        for text in ("$ a $ <key>\n\n$ b $ <eqt:key>", "See @fig:absent", "See @eqt:absent"):
            with self.subTest(text=text), self.assertRaises(ValueError):
                check_edition(self.read("= Test\n\n" + text), 1)

    def test_read_only_snapshot_detects_source_or_stage_change(self):
        self.entry.write_text('= Original\n// #include "bad.typ"', "utf8")
        dest = self.folder / "job"
        manifest = stage_project(self.root, self.entry, dest)
        self.assertFalse(manifest["missing_static_dependencies"])
        mp = dest / "export-manifest.json"
        self.assertEqual(verify_manifest(mp)["status"], "passed")
        (dest / "main.typ").write_text("= Modified", "utf8")
        self.assertEqual(verify_manifest(mp)["staged_copy"]["status"], "failed")
        self.entry.write_text("= New", "utf8")
        self.assertEqual(verify_manifest(mp)["source"]["status"], "failed")

    def test_refuse_embedded_outputs_and_existing_files(self):
        output = self.folder / "final.docx"
        work = self.folder / "new"
        for values in (
            (self.root / "tmp", output, None),
            (work, self.root / "out.docx", None),
            (work, output, self.root / "cache"),
            (SKILL / "run", output, None),
            (work, work / "draft.docx", None),
            (work, output, work / "cache"),
        ):
            with self.subTest(values=values), self.assertRaises(ValueError):
                check_locations([self.root], *values)
        output.write_bytes(b"original")
        self.entry.write_bytes(b"updated")
        with self.assertRaises(FileExistsError):
            publish(self.entry, output, file_digest(self.entry))
        self.assertEqual(output.read_bytes(), b"original")

    def test_mismatched_guide_is_never_substituted(self):
        path = self.folder / "guide.docx"
        Document().save(path)
        with self.assertRaises(ValueError):
            resolve_guide(path)

    def test_cache_detects_broken_entry_and_key_boundaries(self):
        cache = self.folder / "cache"
        self.assertNotEqual(fingerprint("a", "bc"), fingerprint("ab", "c"))
        store = Resources(cache)
        store.put("svg", "id", b"one")
        store.db.execute("UPDATE resources SET content=?", (b"corrupt",))
        store.close()
        store = Resources(cache)
        self.addCleanup(store.close)
        self.assertIsNone(store.get("svg", "id"))
        self.assertEqual(store.stats["svg_invalid"], 1)

    def test_changed_edition_is_explicit(self):
        def record(root, sha):
            return dict(
                parts=[dict(root=str(root))],
                contents=[dict(part=1, path="chapter.typ", sha256=sha)],
                source_fingerprint=sha,
            )

        a = record(self.root, "a")
        b1 = record(self.root, "b")
        c = record(self.folder / "other", "a")
        self.assertEqual(len(compare_sources(a, b1)["changed"]), 1)
        self.assertEqual(len(compare_sources(a, c)["added"]), 1)
        self.assertEqual(len(compare_sources(a, c)["removed"]), 1)

    def test_auto_columns_and_explicit_widths(self):
        table = b.Block(
            "table", rows=[["名称", "数值", "单位"], ["很长很长很长的参数名称以及详细说明", "12", "m"]]
        )
        widths = column_twips(table)
        self.assertEqual(sum(widths), 9071)
        self.assertGreater(widths[0], widths[2])
        table.widths = ("50%", "25%", "25%")
        self.assertAlmostEqual(column_twips(table)[0] / 9071, 0.5, places=3)
        table.widths = ("100%", "2fr", "1fr")
        with self.assertRaises(ValueError):
            column_twips(table)

    @unittest.skipUnless(HAS_MATH, "Requires Tinymist and an Office transform")
    def test_batch_error_isolation_cache_and_distinct_modes(self):
        def renderer(job):
            store = Resources(self.folder / "cache")
            self.addCleanup(store.close)
            return FormulaRenderer(
                os.environ["TYPSTDOCX_TINYMIST"],
                os.environ["TYPSTDOCX_MML2OMML"],
                self.folder / job,
                b.BuildLog(),
                store,
            )

        r = renderer("first")
        r.prepare([("I", "x+1"), ("I", "undefinedVariableForTest(x)"), ("D", "x+1"), ("I", "x+1")])
        self.assertEqual([item["math"] for item in r.log.formula_failures], ["undefinedVariableForTest(x)"])
        self.assertEqual(len(r.ready), 2)
        self.assertIsNot(r.render("x+1", False), r.render("x+1", False))
        r.resources.close()
        r = renderer("second")
        r.prepare([("I", "x+1"), ("D", "x+1")])
        self.assertEqual(r.log.counts["formula_cache_hits"], 2)
        self.assertNotIn("tinymist_formula_processes", r.log.counts)
        r.prepare([("D", "x+2")])
        self.assertEqual(r.log.counts["tinymist_formula_processes"], 1)

    @unittest.skipUnless(os.getenv("TYPSTDOCX_NODE"), "Requires Node and sharp")
    def test_image_cache_is_bound_to_bytes(self):
        from figure_batch import prepare_svgs

        root = self.folder
        pic = root / "图.svg"
        results = []
        for i, color in enumerate(("red", "red", "blue")):
            pic.write_text(
                f'<svg xmlns="http://www.w3.org/2000/svg" width="50" height="30">'
                f'<rect width="40" height="20" fill="{color}"/></svg>',
                encoding="utf8",
            )
            store = Resources(root / "cache")
            try:
                outcome = prepare_svgs(
                    [pic],
                    root / f"job{i}",
                    Path(os.environ["TYPSTDOCX_NODE"]),
                    SKILL / "scripts/svg_to_png.mjs",
                    store,
                    b.BuildLog(),
                )
                results.append(file_digest(outcome[pic]))
                self.assertEqual(store.stats["svg_disk_hits"], int(i == 1))
            finally:
                store.close()
        self.assertEqual(results[0], results[1])
        self.assertNotEqual(results[0], results[2])

    @unittest.skipUnless(HAS_NATIVE, "Requires local 2025 guide and render tools")
    def test_preview_receipt_fail_closed_and_resume_drift(self):
        self.entry.write_text("= Fictional\n\n$ u + v $ <first>\n\nSee @eqt:first.\n", "utf8")
        job = self.folder / "new-job"
        base = ["--source-root", self.root, "--entry", "main.typ", "--work-dir", job, "--mode", "prepare"]
        self.invoke(*base, "--expect-chapters", "1")
        self.assertTrue((job / DRAFT).is_file())
        report = json.loads((job / "prepared.json").read_text("utf8"))
        self.assertEqual(report["status"], "prepared")
        self.assertEqual(report["draft_audit"]["math"], 1)
        self.assertEqual(report["draft_audit"]["entries"], 0)
        self.assertEqual(report["draft_audit"]["outline"], 3)
        report["preflight"]["editable_math"] = 2
        with self.assertRaises(ValueError):
            audit_draft(job / DRAFT, report["preflight"])
        self.entry.write_text("= Changed after preview", "utf8")
        out = self.folder / "not-published.docx"
        p = self.invoke("--mode", "finish", "--work-dir", job, "--output", out, code=2)
        self.assertIn("changed", p.stderr.lower())
        self.assertFalse(out.exists())
        self.assertFalse(list(job.glob("word-*")))
        self.assertEqual([f.name for f in self.root.iterdir()], ["main.typ"])

    @unittest.skipUnless(HAS_NATIVE, "Requires local 2025 guide and render tools")
    def test_wrong_range_or_unrecognized_input_blocks_publication(self):
        for i, source in enumerate(
            (
                "= Single",
                "= Single\n\n#notSupported[]",
                "= Single\n\nSee @fig:lost.",
                "= Single\n\nSee @UnverifiedReference.",
            )
        ):
            self.entry.write_text(source, "utf8")
            out = self.folder / f"bad{i}.docx"
            self.invoke(
                "--source-root",
                self.root,
                "--entry",
                "main.typ",
                "--output",
                out,
                "--work-dir",
                self.folder / f"job{i}",
                "--mode",
                "final",
                "--expect-chapters",
                "2-5" if i == 0 else "1",
                code=2,
            )
            self.assertFalse(out.exists())
            self.assertFalse(list((self.folder / f"job{i}").glob("word-*")))

    @unittest.skipUnless(HAS_NATIVE, "Requires local 2025 guide and render tools")
    def test_school_default_blank_and_opt_in_front(self):
        for fill in (False, True):
            job = self.folder / ("filled" if fill else "blank")
            self.invoke(
                "--mode",
                "prepare",
                "--source-root",
                SKILL / "examples",
                "--entry",
                "synthetic-thesis/main.typ",
                "--work-dir",
                job,
                "--cache-dir",
                self.folder / "reuse",
                "--expect-chapters",
                "1-2",
                *(["--populate-front-matter"] if fill else []),
            )
            doc = Document(job / DRAFT)
            self.assertEqual(len(doc.sections), 6)
            self.assertEqual(len(doc.tables), 6)
            self.assertEqual(len(doc.inline_shapes), 3)
            self.assertEqual(
                [shape._inline.docPr.get("descr") for shape in doc.inline_shapes],
                ["Nested synthetic pipeline", "First synthetic pipeline", "Second synthetic pipeline"],
            )
            self.assertEqual(doc.tables[0].rows[-1].cells[-1].text.strip(), "SYNTHETIC" if fill else "")
            self.assertEqual(doc.tables[1].rows[0].cells[-1].text.strip(), "虚构信号系统" if fill else "")
            self.assertEqual(any("Example Author" in p.text for p in doc.paragraphs), fill)
            self.assertEqual(any("This fictional abstract" in p.text for p in doc.paragraphs), fill)
            self.assertIn("西工大博士标题1", doc.styles)
            self.assertTrue(
                any(p.style.name == "西工大博士标题1" and p.text == "Signal mapping" for p in doc.paragraphs)
            )
            texts = [p.text for p in doc.paragraphs]
            self.assertLess(
                texts.index("First-level included text."), texts.index("Second-level included text.")
            )
            self.assertLess(texts.index("Second-level included text."), texts.index("After nested include."))
            report = json.loads((job / "prepared.json").read_text("utf8"))
            self.assertEqual(report["preflight"]["resolved_refs"], 6)
            self.assertEqual(report["preflight"]["same_page_groups"], 1)
            if fill:
                self.assertGreater(report["rendered"]["resources"]["formula_disk_hits"], 0)

    def test_review_detects_changed_and_removed_pages(self):
        import pymupdf
        from review_pages import sheets

        for n, labels in enumerate((("one", "two", "three"), ("one", "second"))):
            path = self.folder / f"edition-{n}.pdf"
            with pymupdf.open() as proof:
                for label in labels:
                    proof.new_page().insert_text((80, 150), label, fontsize=15)
                proof.save(path)
            before = self.folder / "review-0" / "review-index.json" if n else None
            report = sheets(path, self.folder / f"review-{n}", 60, before)
        self.assertEqual(report["changed_pages"], [2])
        self.assertEqual(report["removed_pages"], [3])
        self.assertTrue((self.folder / "review-1" / "sheet-01.jpg").is_file())

    @unittest.skipUnless(HAS_NATIVE, "Requires local 2025 guide and render tools")
    def test_template_and_cover_drift_are_caught(self):
        self.entry.write_text("= Testing template audit\n\nBody text.", "utf8")
        job = self.folder / "preview"
        self.invoke(
            "--mode", "prepare", "--work-dir", job, "--source-root", self.root, "--entry", "main.typ"
        )
        info = json.loads((job / "prepared.json").read_text("utf8"))["preflight"]
        for mode in ("font", "sample"):
            doc = Document(job / DRAFT)
            if mode == "font":
                doc.styles["西工大博士标题1"].font.name = "Arial"
            else:
                doc.tables[2].cell(0, 1).text = "Example name"
            out = self.folder / f"{mode}.docx"
            doc.save(out)
            with self.assertRaises(ValueError):
                audit_draft(out, info)

    @unittest.skipUnless(HAS_NATIVE, "Requires local 2025 guide and render tools")
    def test_repeated_citations_use_one_number_and_missing_key_stops(self):
        self.entry.write_text(
            "= Citations\n\nFirst @ExampleTest.\n\nSecond @ExampleTest.\n\n"
            '#bibliography("books.bib", style: "gb-7714-2015-numeric")',
            "utf8",
        )
        bib = self.root / "books.bib"
        bib.write_text(
            "@book{ExampleTest, title={Fictional Title},author={Example, A},year={2020},publisher={Example Press}}",
            "utf8",
        )
        opts = [
            "--mode",
            "prepare",
            "--source-root",
            self.root,
            "--entry",
            "main.typ",
            "--cache-dir",
            self.folder / "resources",
        ]
        self.invoke(*opts, "--work-dir", self.folder / "preview")
        job = self.folder / "preview"
        info = json.loads((job / "prepared.json").read_text("utf8"))
        self.assertEqual(info["preflight"]["citation_keys"], ["ExampleTest"])
        self.assertEqual(info["draft_audit"]["fields"]["REF"], 2)
        self.assertEqual(info["draft_audit"]["fields"]["SEQ"], 1)
        self.assertTrue(any("Fictional Title" in p.text for p in Document(job / DRAFT).paragraphs))
        bib.write_text(bib.read_text("utf8").replace("ExampleTest", "OtherKey"), "utf8")
        self.invoke(*opts, "--work-dir", self.folder / "broken", code=2)
        self.assertFalse((self.folder / "broken" / DRAFT).exists())


if __name__ == "__main__":
    unittest.main()
