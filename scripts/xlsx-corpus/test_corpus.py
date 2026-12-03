"""Exercise fixture provenance, reference verification and comparison gates offline."""

from collections import Counter
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import fitz

from manifest import DEFAULT_MANIFEST, ROOT, checked_path, digest_file, fetch, fixture_path, read_manifest
from references import read_reference
from run import compare_pdfs, regressions, summarize


def write_pdf(path, text):
    with fitz.open() as pdf:
        page = pdf.new_page(width=160, height=200)
        page.insert_text((10, 15), text)
        pdf.save(path)


class CorpusTests(unittest.TestCase):
    def test_manifest_pins_both_sources_and_checks_local_bytes(self):
        revision, rows = read_manifest(DEFAULT_MANIFEST)
        self.assertEqual(Counter(row["source"] for row in rows), {"calc": 54, "excel": 12})
        self.assertEqual(len(revision), 40)
        for row in rows:
            if row["source"] == "excel":
                self.assertEqual(digest_file(ROOT / fixture_path(row)), row["sha256"])
        with self.assertRaises(ValueError):
            fixture_path(rows[0] | {"path": "sc/qa/unit/../untrusted.xlsx"})
        with self.assertRaises(ValueError):
            read_manifest(DEFAULT_MANIFEST, 0)

    def test_cached_workbook_and_reference_require_the_pinned_bytes(self):
        revision, rows = read_manifest(DEFAULT_MANIFEST)
        row = next(row for row in rows if row["source"] == "excel")
        with TemporaryDirectory() as temp:
            directory = Path(temp)
            workbook = fetch(directory, revision, row)
            self.assertEqual(checked_path(directory, row), workbook)
            workbook.write_bytes(b"changed")
            with self.assertRaisesRegex(ValueError, "pinned workbook"):
                fetch(directory, revision, row)
            pdf = workbook.with_suffix(".pdf")
            write_pdf(pdf, "reference")
            facts = {"engine": "calc", "version": "LibreOffice test", "sourceSha256": row["sha256"],
                     "pdfSha256": digest_file(pdf)}
            metadata = pdf.with_suffix(".json")
            metadata.write_text(json.dumps(facts), encoding="utf-8")
            self.assertEqual(read_reference(directory, row, "calc"), (pdf, facts))
            facts["displayDpi"] = 144
            metadata.write_text(json.dumps(facts), encoding="utf-8")
            self.assertEqual(read_reference(directory, row, "calc"), (pdf, facts))
            metadata.write_text(json.dumps(facts | {"displayDpi": 0}), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "invalid Calc display DPI"):
                read_reference(directory, row, "calc")
            metadata.write_text(json.dumps(facts), encoding="utf-8")
            pdf.write_bytes(b"changed")
            with self.assertRaisesRegex(ValueError, "recorded PDF bytes"):
                read_reference(directory, row, "calc")

    def test_zero_printable_pages_is_a_page_count_difference_only(self):
        with TemporaryDirectory() as temp:
            reference = Path(temp) / "one.pdf"
            write_pdf(reference, "reference")
            mismatch = compare_pdfs(reference, None, allow_empty=True)
            self.assertEqual((mismatch["referencePages"], mismatch["outputPages"]), (1, 0))
            self.assertIsNone(mismatch["pixelDifference"])
            self.assertEqual(mismatch["pages"], [])
            summary = summarize([{"errors": {}, "pdf": {"pages": 0}, "comparisons": {"calc": mismatch}}])
            self.assertEqual(summary["headlessNoPrintablePages"], 1)

    def test_regression_gate_flags_lost_comparisons_and_worsening_metrics(self):
        with TemporaryDirectory() as temp:
            ref, candidate = [Path(temp) / f"{name}.pdf" for name in ("ref", "candidate")]
            write_pdf(ref, "original text")
            write_pdf(candidate, "different text")
            metadata = {"referenceSha256": digest_file(ref), "version": "Excel test"}

            def report(pdf, counts):
                return {"profile": {}, "cases": {"test": {"errors": {}, "roundtrip": {"byKind": counts},
                            "comparisons": {"excel": metadata | compare_pdfs(ref, pdf)}}}}

            before = report(ref, {})
            after = report(candidate, {"formula": 1})
            self.assertEqual(regressions(before, before), [])
            self.assertEqual(regressions(before, after), [
                "test: more formula differences after saving.",
                "test: excel: text, size or raster fidelity worsened on page 1.",
            ])
            after["cases"]["test"]["comparisons"].clear()
            self.assertIn("test: excel: comparison missing or reference changed.", regressions(before, after))
            with self.assertRaises(ValueError):
                regressions(before, after | {"profile": {"dpi": 200}})
