"""Verify PowerPoint provenance and PDF regression reporting."""

import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import fitz

from run import HERE, checked_reference, digest, page_regressions, read_manifest
from manifest import document_url
from pdf_metrics import compare_pdfs
from text_differences import explain_text_difference


def write_pdf(path, pages, width=300):
    with fitz.open() as document:
        for text in pages:
            page = document.new_page(width=width, height=200)
            page.insert_text((30, 30), text)
        document.save(path)


class PowerPointCorpusTests(unittest.TestCase):
    def test_manifest_pins_impress_qa_decks(self):
        sample = read_manifest(HERE / "sample.json")
        self.assertEqual(sample["format"], "pptx")
        for fixture in sample["documents"]:
            self.assertRegex(fixture["sha256"], r"^[a-f0-9]{64}$")
            self.assertIn(f'/{sample["libreOffice"]["revision"]}/sd/qa/unit/data/pptx/',
                          document_url(sample, fixture))
            with self.assertRaises(ValueError):
                document_url(sample, fixture | {"path": "sd/qa/unit/data/pptx/../other.pptx"})

    def test_reference_rejects_wrong_source_pdf_and_engine(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "reference.pdf"
            write_pdf(path, ["Slide title"])
            entry = {"sha256": "a" * 64}
            facts = {"sourceSha256": entry["sha256"], "pdfSha256": digest(path),
                     "engine": "powerpoint", "version": "16.0.1"}
            path.with_suffix(".json").write_text(json.dumps(facts), encoding="utf-8")
            self.assertEqual(checked_reference(path, entry, "powerpoint"), facts)
            with self.assertRaises(ValueError):
                checked_reference(path, entry, "libreoffice")
            with self.assertRaises(ValueError):
                checked_reference(path, {"sha256": "b" * 64}, "powerpoint")
            path.write_bytes(b"wrong PDF")
            with self.assertRaises(ValueError):
                checked_reference(path, entry, "powerpoint")

    def test_known_powerpoint_rejection_requires_the_exact_open_error(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "reference.pdf"
            entry = {"sha256": "a" * 64, "powerpointOpenError": "0x80CB8002"}
            facts = {"sourceSha256": entry["sha256"], "engine": "powerpoint",
                     "version": "16.0.1", "openError": "0x80CB8002"}
            path.with_suffix(".json").write_text(json.dumps(facts), encoding="utf-8")
            self.assertEqual(checked_reference(path, entry, "powerpoint"), facts)
            with self.assertRaises(ValueError):
                checked_reference(path, entry | {"powerpointOpenError": "0x80004005"}, "powerpoint")
            write_pdf(path, ["Stale reference"])
            with self.assertRaises(ValueError):
                checked_reference(path, entry, "powerpoint")

    def test_a_changed_pdf_counts_as_a_regression(self):
        with TemporaryDirectory() as folder:
            reference = Path(folder) / "reference.pdf"
            candidate = Path(folder) / "candidate.pdf"
            write_pdf(reference, ["Slide title", "Second slide"])
            write_pdf(candidate, ["Different title"], width=400)
            facts = {"pdfSha256": digest(reference), "version": "16.0.1"}
            prior = {"reference": facts, "metrics": compare_pdfs(reference, reference)}
            current = {"reference": facts, "metrics": compare_pdfs(reference, candidate)}
            self.assertEqual(page_regressions(prior, prior), [])
            self.assertEqual(page_regressions(prior, current), [
                "The page count moved farther from the reference.", "Page 1 size changed.",
                "Page 1 has more different text lines.", "Page 1 pixel difference increased.",
            ])
            current["reference"] = facts | {"version": "16.0.2"}
            self.assertEqual(page_regressions(prior, current), ["Reference PDF or app version changed."])

    def test_text_diagnostics_leave_exact_comparison_and_missing_words_visible(self):
        with TemporaryDirectory() as folder:
            native = Path(folder) / "native.pdf"
            write_pdf(native, [["Heading", "A re-", "generation"]])
            for index, (rows, difference) in enumerate([
                (["Heading", "A re-generation"], "hyphenatedLineWrapping"),
                (["Heading A", "re-", "generation"], "lineWrapping"),
                (["A re-", "generation", "Heading"], "lineOrder"),
                (["Heading", "A re-"], "content"),
            ]):
                candidate = Path(folder) / f"candidate-{index}.pdf"
                write_pdf(candidate, [rows])
                metrics = compare_pdfs(native, candidate, explain_text=explain_text_difference)
                self.assertFalse(metrics["sameLines"])
                self.assertGreater(metrics["pages"][0]["differentLines"], 0)
                self.assertEqual(metrics["pages"][0]["textDifference"], difference)

    def test_private_use_circle_requires_a_known_symbol_font(self):
        def spans(text, font):
            return [[{"text": text, "font": font}]]

        candidate = spans("\u25cf", "ZapfDingbats")
        self.assertEqual(explain_text_difference(spans("\uf06c", "OpenSymbol"), candidate),
                         "circleMarkerEncoding")
        self.assertEqual(explain_text_difference(spans("\u26ab", "Wingdings"), candidate),
                         "circleMarkerEncoding")
        self.assertEqual(explain_text_difference(spans("\uf06c", "Custom"), candidate),
                         "content")
