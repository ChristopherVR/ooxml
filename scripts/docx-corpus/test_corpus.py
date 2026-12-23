"""Exercise the comparison gate with small PDFs and the real sample manifest."""

from collections import Counter
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

import fitz
from PIL import Image

from compare import (
    CORRECTED_FIRST_PAGES, CORRECTED_REVISION, STRICT_CASE_ID, STRICT_LOAD_ERROR, STRICT_OPEN_MANIFEST, STRICT_REJECTED_MANIFEST,
    baseline_recoveries, browser_font_digest, compare, correct_first_pages, digest_file,
    regressions,
)
from manifest import DEFAULT_MANIFEST, document_url, read_manifest
from pdf_metrics import different_pixels, exact_pixels


def write_pdf(path, pages):
    with fitz.open() as doc:
        for lines in pages:
            page = doc.new_page(width=160, height=200)
            for index, text in enumerate(lines, 1):
                page.insert_text((10, 15 * index), text)
        doc.save(path)


class CorpusTests(unittest.TestCase):
    def test_exact_raster_counts_single_channel_changes_and_missing_pixels(self):
        reference = Image.new("RGB", (3, 2), "white")
        candidate = reference.copy()
        candidate.putpixel((1, 1), (255, 254, 255))
        self.assertEqual(different_pixels(reference, candidate), (0, 6))
        self.assertEqual(exact_pixels(reference, candidate), (1, 6))
        self.assertEqual(exact_pixels(reference, candidate.crop((0, 0, 2, 2))), (3, 6))
        self.assertEqual(exact_pixels(reference, reference), (0, 6))

    def test_exact_gate_rejects_subtle_visual_differences_even_with_matching_text(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            id_ = "c" * 64
            manifest = root / "sample.json"
            manifest.write_text(json.dumps({"documents": [{"id": id_, "sha256": id_}]}))
            references, candidates = root / "references", root / "candidates"
            references.mkdir()
            candidates.mkdir()
            reference = references / f"{id_}.pdf"
            candidate = candidates / reference.name
            write_pdf(reference, [["One"]])
            candidate.write_bytes(reference.read_bytes())
            facts = {"sourceSha256": id_, "pdfSha256": digest_file(reference),
                     "wordVersion": "16.0", "wordBuild": "16.0.20625"}
            reference.with_suffix(".json").write_text(json.dumps(facts))
            report = root / "report.json"
            cmd = [sys.executable, str(DEFAULT_MANIFEST.with_name("compare.py")), str(references),
                   str(candidates), str(report), "--manifest", str(manifest), "--require-exact"]
            run = subprocess.run(cmd, capture_output=True, text=True)
            self.assertEqual(run.returncode, 0, run.stderr)
            baseline = root / "exacts.json"
            baseline.write_bytes(report.read_bytes())
            with fitz.open(candidate) as doc:
                doc[0].draw_rect((50, 50, 60, 60), color=None, fill=(0.98, 0.98, 0.98))
                doc.saveIncr()
            run = subprocess.run([*cmd, "--baseline", str(baseline)], capture_output=True, text=True)
            self.assertEqual(run.returncode, 1, run.stderr)
            data = json.loads(report.read_text())
            self.assertEqual(data["sameLines"], 1)
            self.assertEqual(data["meanPixelDifference"], 0)
            self.assertEqual(data["sameExactRaster"], 0)
            self.assertGreater(data["exactDifferentPixels"], 0)
            self.assertIn("A pixel-exact raster match with Word was lost", run.stderr)

    def test_pinned_manifest_covers_all_four_sources(self):
        sample = read_manifest(DEFAULT_MANIFEST)
        rows = sample["documents"]
        self.assertEqual(Counter(row.get("source", "superdoc") for row in rows), {
            "superdoc": 240, "libreoffice-layout": 48, "libreoffice-ooxmlimport": 48,
            "libreoffice-ooxmlexport": 48,
        })
        for row in rows:
            self.assertRegex(row["sha256"], r"^[a-f0-9]{64}$")
        self.assertIn(sample["libreOffice"]["revision"], document_url(sample, rows[-1]))
        with self.assertRaises(ValueError):
            document_url(sample, rows[-1] | {"path": "../../outside.docx"})

    def test_writer_regressions_are_pinned_and_extend_the_release_sample(self):
        release = read_manifest(DEFAULT_MANIFEST)
        sample = read_manifest(DEFAULT_MANIFEST.with_name("writer-regressions.json"))
        rows = sample["documents"]
        self.assertEqual(Counter(row["source"] for row in rows), {
            "libreoffice-layout": 24, "libreoffice-ooxmlimport": 20, "libreoffice-ooxmlexport": 24,
            "libreoffice-uiwriter": 16, "libreoffice-ww8export": 8, "libreoffice-globalfilter": 3,
            "libreoffice-cjk": 1,
        })
        self.assertFalse({row["id"] for row in release["documents"]} & {row["id"] for row in rows})
        for row in rows:
            self.assertRegex(row["sha256"], r"^[a-f0-9]{64}$")
            self.assertIn(f'/{sample["libreOffice"]["revision"]}/', document_url(sample, row))

    def test_libreoffice_comparison_verifies_metadata_and_gates_regressions(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            id_ = "a" * 64
            manifest = root / "sample.json"
            manifest.write_text(json.dumps({"documents": [{"id": id_, "sha256": id_}]}))
            references = root / "references"
            candidates = root / "candidates"
            references.mkdir()
            candidates.mkdir()
            reference = references / f"{id_}.pdf"
            candidate = candidates / reference.name
            write_pdf(reference, [["One"]])
            write_pdf(candidate, [["One"]])
            facts = {"sourceSha256": id_, "pdfSha256": digest_file(reference), "libreOfficeVersion": "LibreOffice 26.8.3.1"}
            reference.with_suffix(".json").write_text(json.dumps(facts))
            report = root / "report.json"
            cmd = [sys.executable, str(DEFAULT_MANIFEST.with_name("compare.py")), str(references),
                   str(candidates), str(report), "--manifest", str(manifest), "--reference-engine", "libreoffice"]

            run = subprocess.run(cmd, capture_output=True, text=True)
            self.assertEqual(run.returncode, 0, run.stderr)
            data = json.loads(report.read_text())
            self.assertEqual(data["comparison"]["referenceEngine"], "libreoffice")
            self.assertEqual(data["results"][id_]["libreOfficePages"], 1)
            baseline = root / "baseline.json"
            baseline.write_bytes(report.read_bytes())

            candidate.unlink()
            write_pdf(candidate, [["One"], ["Two"]])
            run = subprocess.run([*cmd, "--baseline", str(baseline)], capture_output=True, text=True)
            self.assertEqual(run.returncode, 1)
            self.assertIn("Page count moved farther from LibreOffice", run.stderr)

            reference.with_suffix(".json").write_text(json.dumps(facts | {"sourceSha256": "b" * 64}))
            run = subprocess.run(cmd, capture_output=True, text=True)
            self.assertEqual(run.returncode, 1)
            self.assertIn("LibreOffice reference metadata does not match", run.stderr)

    def test_gate_detects_a_worsening_existing_line_mismatch(self):
        with TemporaryDirectory() as temp:
            reference, prior, candidate = (Path(temp) / name for name in ("word.pdf", "prior.pdf", "candidate.pdf"))
            write_pdf(reference, [["One", "Two", "Three"], ["Four"]])
            write_pdf(prior, [["One", "Different", "Three"], ["Four"]])
            write_pdf(candidate, [["One", "Different", "More"], ["Four"], ["Five"]])
            before = compare(reference, prior) | {"referenceSha256": digest_file(reference)}
            after = compare(reference, candidate) | {"referenceSha256": digest_file(reference)}
            self.assertEqual(before["pages"][0]["differentLines"], 1)
            self.assertEqual(after["pages"][0]["differentLines"], 2)
            self.assertGreater(after["pages"][0]["pixelDifference"], before["pages"][0]["pixelDifference"])
            reasons = {change["reason"] for change in regressions({"case": before}, {"case": after}, 0)}
            self.assertEqual(reasons, {
                "Page count moved farther from Word.", "More text lines differ from Word.",
                "Pixel difference increased.",
            })

    def test_exact_raster_counts_subtle_colour_changes(self):
        with TemporaryDirectory() as temp:
            reference, candidate = (Path(temp) / name for name in ("word.pdf", "candidate.pdf"))
            write_pdf(reference, [["One"]])
            with fitz.open(reference) as doc:
                doc[0].draw_rect(fitz.Rect(10, 25, 13, 28), color=None, fill=(0.99, 1, 1))
                doc.save(candidate)
            self.assertEqual(compare(reference, candidate)["pages"][0]["differentPixels"], 0)
            exact = compare(reference, candidate, exact=True)
            self.assertTrue(exact["sameLines"])
            self.assertGreater(exact["pages"][0]["differentPixels"], 0)

    def test_strict_fixture_adopts_its_first_measurements_without_resetting_the_baseline(self):
        self.assertEqual(digest_file(DEFAULT_MANIFEST), STRICT_OPEN_MANIFEST)
        self.assertFalse(any("expectedLoadError" in row for row in read_manifest(DEFAULT_MANIFEST)["documents"]))
        previous = {"manifestSha256": STRICT_REJECTED_MANIFEST}
        recoveries = baseline_recoveries(previous, STRICT_OPEN_MANIFEST)
        with self.assertRaisesRegex(ValueError, "different corpus manifest"):
            baseline_recoveries(previous, "another manifest")
        self.assertEqual(baseline_recoveries({"manifestSha256": STRICT_OPEN_MANIFEST}, STRICT_OPEN_MANIFEST), {})

        old = {"knownLoadError": STRICT_LOAD_ERROR, "referenceSha256": "reference"}
        measured = {"outputPages": 1, "wordPages": 1, "referenceSha256": "reference"}
        self.assertEqual(regressions({STRICT_CASE_ID: old}, {STRICT_CASE_ID: measured}, 0, recoveries), [])
        for bad in [{"error": "Load failed"}, measured | {"referenceSha256": "changed"}]:
            self.assertTrue(regressions({STRICT_CASE_ID: old}, {STRICT_CASE_ID: bad}, 0, recoveries))
        self.assertTrue(regressions({"other": old}, {"other": measured}, 0, recoveries))

    def test_only_the_known_wrong_pages_of_one_report_are_corrected(self):
        for id_, (measured, corrected) in CORRECTED_FIRST_PAGES.items():
            def first_page(revision=CORRECTED_REVISION, document=id_, **page):
                pages = [measured | {"pixels": 9} | page, dict(measured)]
                correct_first_pages({"revision": revision, "results": {document: {"pages": pages}}})
                self.assertEqual(pages[1], measured)
                return pages[0]

            self.assertEqual(first_page(), measured | {"pixels": 9} | corrected)
            for other in [{"revision": "later"}, {"document": "other"}]:
                self.assertEqual(first_page(**other), measured | {"pixels": 9})
            self.assertEqual(first_page(pixelDifference=0.5), measured | {"pixels": 9, "pixelDifference": 0.5})

    def test_viewer_cli_binds_candidate_and_reference_to_the_docx(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            source_sha = "a" * 64
            manifest = root / "sample.json"
            manifest.write_text(json.dumps({"documents": [{"id": source_sha, "sha256": source_sha}]}))
            references = root / "references"
            candidates = root / "candidates"
            references.mkdir()
            candidates.mkdir()
            word = references / f"{source_sha}.pdf"
            candidate = candidates / word.name
            write_pdf(word, [["One", " "]])
            write_pdf(candidate, [["One"]])
            word.with_suffix(".json").write_text(json.dumps({
                "sourceSha256": source_sha, "pdfSha256": digest_file(word),
                "wordVersion": "16.0", "wordBuild": "1",
            }))
            viewer = candidate.with_suffix(".json")
            viewer.write_text(json.dumps({"pages": 1, "sourceSha256": source_sha}))
            report = root / "report.json"
            cmd = [sys.executable, str(DEFAULT_MANIFEST.with_name("compare.py")), str(references),
                   str(candidates), str(report), "--manifest", str(manifest),
                   "--viewer-layout", "--require-reference-metadata"]

            run = subprocess.run(cmd, capture_output=True, text=True)
            self.assertEqual(run.returncode, 0, run.stderr)
            baseline = report.with_name("baseline.json")
            baseline.write_bytes(report.read_bytes())
            data = json.loads(baseline.read_text())
            self.assertEqual(data["sources"]["superdoc"]["sameViewerPdfPageCount"], 1)
            self.assertTrue(data["results"][source_sha]["sameLines"])
            self.assertEqual(data["results"][source_sha]["pages"][0]["pixelDifference"], 0)

            exact = subprocess.run([*cmd, "--exact"], capture_output=True, text=True)
            self.assertEqual(exact.returncode, 0, exact.stderr)
            self.assertEqual(json.loads(report.read_text())["exactMatches"], 1)

            font_manifest = root / "fonts.json"
            font_manifest.write_text(json.dumps([{"file": "example.ttf", "family": "Example"}]))
            font_data = root / "example.ttf"
            font_data.write_bytes(b"first font bytes")
            expected_fonts = browser_font_digest(font_manifest)
            viewer.write_text(json.dumps({"pages": 1, "sourceSha256": source_sha, "fontsSha256": expected_fonts}))
            run_with_fonts = [*cmd, "--fonts", str(font_manifest)]
            run = subprocess.run(run_with_fonts, capture_output=True, text=True)
            self.assertEqual(run.returncode, 0, run.stderr)
            self.assertEqual(json.loads(report.read_text())["comparison"]["fontsSha256"], expected_fonts)

            font_data.write_bytes(b"other font bytes")
            run = subprocess.run(run_with_fonts, capture_output=True, text=True)
            self.assertEqual(run.returncode, 1, run.stderr)
            self.assertIn("uses a different font manifest or font files", run.stderr)

            viewer.write_text(json.dumps({"pages": 2, "sourceSha256": source_sha}))
            exact = subprocess.run([*cmd, "--exact"], capture_output=True, text=True)
            self.assertEqual(exact.returncode, 1, exact.stderr)
            self.assertEqual(json.loads(report.read_text())["exactMatches"], 0)
            run = subprocess.run([*cmd, "--baseline", str(baseline)], capture_output=True, text=True)
            self.assertEqual(run.returncode, 1, run.stderr)
            self.assertEqual(len(json.loads(report.read_text())["regressions"]), 2)

            viewer.write_text(json.dumps({"pages": 1, "sourceSha256": "b" * 64}))
            run = subprocess.run(cmd, capture_output=True, text=True)
            self.assertEqual(run.returncode, 1)
            self.assertIn("invalid source metadata", run.stderr)

            viewer.write_text(json.dumps({"pages": 1, "sourceSha256": source_sha}))
            word.unlink()
            write_pdf(word, [["Expired"]])
            run = subprocess.run(cmd, capture_output=True, text=True)
            self.assertEqual(run.returncode, 1)
            self.assertIn("reference metadata does not match", run.stderr)

            data["results"].clear()
            baseline.write_text(json.dumps(data))
            run = subprocess.run([*cmd, "--baseline", str(baseline)], capture_output=True, text=True)
            self.assertEqual(run.returncode, 2)
            self.assertIn("exactly the selected corpus documents", run.stderr)

    def test_known_load_error_needs_the_exact_observed_failure(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            source_sha = "a" * 64
            message = "Known import limitation"
            manifest = root / "sample.json"
            manifest.write_text(json.dumps({"documents": [{
                "id": source_sha, "sha256": source_sha, "expectedLoadError": message,
            }]}))
            candidate = root / f"{source_sha}.json"
            report = root / "report.json"
            cmd = [sys.executable, str(DEFAULT_MANIFEST.with_name("compare.py")), str(root),
                   str(root), str(report), "--manifest", str(manifest), "--viewer-layout", "--without-word"]

            candidate.write_text(json.dumps({"sourceSha256": source_sha, "loadError": message}))
            run = subprocess.run(cmd, capture_output=True, text=True)
            self.assertEqual(run.returncode, 0, run.stderr)
            data = json.loads(report.read_text())
            self.assertEqual(data["knownLoadFailures"], 1)
            self.assertEqual(data["compared"], 0)

            candidate.write_text(json.dumps({"sourceSha256": source_sha, "loadError": "Other error"}))
            run = subprocess.run(cmd, capture_output=True, text=True)
            self.assertEqual(run.returncode, 1)
            self.assertIn("Unexpected document load error", run.stderr)

            candidate.write_text(json.dumps({"sourceSha256": source_sha, "pages": 1}))
            run = subprocess.run(cmd, capture_output=True, text=True)
            self.assertEqual(run.returncode, 1)
            self.assertIn("now opens", run.stderr)


if __name__ == "__main__":
    unittest.main()
