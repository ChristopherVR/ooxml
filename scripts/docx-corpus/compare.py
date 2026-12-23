"""Compare reference PDFs with this checkout and optionally gate regressions."""

import argparse
import hashlib
import json
from pathlib import Path
from shutil import which
import subprocess
import sys

import fitz
from PIL import __version__ as pillow_version

from manifest import DEFAULT_MANIFEST, docs

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "corpus"))
from pdf_metrics import DPI, PIXEL_TOLERANCE, compare_pdfs
REFERENCE_ENGINES = {"word": ("Word", "wordPages"), "libreoffice": ("LibreOffice", "libreOfficePages")}

# These manifests differ only by removing the expected load error for tdf116410.
STRICT_REJECTED_MANIFEST = "e4e12d770313bb3df3b5d7c2b4cadfa98af2786bdc4c54a9802ff14e59debb5b"
STRICT_OPEN_MANIFEST = "1e191380d039b1edf67392eecdf99252a08c9043e1f4dbd084d7bdd6e8ce54bf"
STRICT_CASE_ID = "cfa96f9b60516be337bb7c75bfe5aec1eeb00744b21489007249ba6bbb43c038"
STRICT_LOAD_ERROR = "DOCX document.xml has no w:body"

# First pages that the accepted headless report of this revision measured as closer to Word than they
# were: the measurements it holds, and those to compare with. They apply to this one report only.
CORRECTED_REVISION = "2056ede402b17da9025f54dc9e70448c9d9399da"
CORRECTED_FIRST_PAGES = {
    # Exported without its first chart, as loading the EMF converter had used up that picture's time.
    # A blank area differs less from Word than a chart that is a little lower.
    "cab2aac01d975abae1976dde666277803a33a94f30f833143fd7d8b0e126234e": (
        {"differentPixels": 70220, "pixelDifference": 0.078752, "exactDifferentPixels": 120606},
        {"differentPixels": 77453, "pixelDifference": 0.086864, "exactDifferentPixels": 130457},
    ),
    # The full stop of a right-to-left "1." was drawn at the wrong side of the number. It is now where
    # Word draws it, but Word's file still holds the two characters in reading order.
    "1a92c72bd98df65e75307eaffe96f35e78388b4970c0daf953fe7e11078a3180": (
        {"differentLines": 76, "pixelDifference": 0.091258},
        {"differentLines": 77},
    ),
}


def baseline_recoveries(prior, fingerprint):
    """Admit only the pinned removal of the Strict loader's expected error."""
    previous = prior["manifestSha256"]
    if previous == fingerprint:
        return {}
    if previous == STRICT_REJECTED_MANIFEST and fingerprint == STRICT_OPEN_MANIFEST:
        return {STRICT_CASE_ID: STRICT_LOAD_ERROR}
    raise ValueError("The baseline uses a different corpus manifest.")


def correct_first_pages(prior):
    """Replace the known wrong measurements of the one accepted report that holds them."""
    if prior["revision"] != CORRECTED_REVISION:
        return
    for id_, (measured, corrected) in CORRECTED_FIRST_PAGES.items():
        for page in prior["results"].get(id_, {}).get("pages", [])[:1]:
            if measured.items() <= page.items():
                page.update(corrected)


def compare(reference, candidate, reference_pages_key="wordPages", *, exact=False):
    result = compare_pdfs(reference, candidate, exact=exact, count_exact=True)
    result[reference_pages_key] = result.pop("referencePages")
    result["sameExactRaster"] = result["samePageCount"] and not any(
        page["exactDifferentPixels"] for page in result["pages"]
    )
    return result


def exact_summary(results, viewer):
    size_matches = [
        row for row in results if row.get("samePageCount")
        and all(page["sameSize"] for page in row["pages"])
    ]
    raster_matches = [
        row for row in size_matches if all(page["differentPixels"] == 0 for page in row["pages"])
    ]
    return {
        "samePageGeometry": len(size_matches),
        "zeroRasterDifference": len(raster_matches),
        "exactMatches": sum(
            row["sameLines"] and (not viewer or row["sameViewerPageCount"])
            for row in raster_matches
        ),
    }


def regressions(previous, current, tolerance, recoveries=None, reference_engine="word"):
    engine, pages_key = REFERENCE_ENGINES[reference_engine]
    changes = []
    for id_, old in previous.items():
        if "error" in old:
            continue
        new = current.get(id_)
        if not new or "error" in new:
            changes.append({"id": id_, "reason": "A previously compared document is missing."})
            continue
        if new["referenceSha256"] != old["referenceSha256"]:
            changes.append({"id": id_, "reason": f"The {engine} reference changed."})
            continue
        if (recoveries and id_ in recoveries and old.get("knownLoadError") == recoveries[id_]
                and "knownLoadError" not in new and "outputPages" in new):
            # There are no prior layout measurements for this case. Its verified
            # candidate becomes the first comparison when the baseline advances.
            continue
        if "knownLoadError" in old or "knownLoadError" in new:
            if old.get("knownLoadError") != new.get("knownLoadError"):
                changes.append({"id": id_, "reason": "The known load error changed."})
            continue
        if abs(new[pages_key] - new["outputPages"]) > abs(old[pages_key] - old["outputPages"]):
            changes.append({"id": id_, "reason": f"Page count moved farther from {engine}."})
        if "viewerPages" in old and abs(new[pages_key] - new["viewerPages"]) > abs(old[pages_key] - old["viewerPages"]):
            changes.append({"id": id_, "reason": f"The viewer page count moved farther from {engine}."})
        if old.get("sameViewerPdfPageCount") and not new["sameViewerPdfPageCount"]:
            changes.append({"id": id_, "reason": "The viewer and downloaded PDF page counts no longer agree."})
        for number, (before, after) in enumerate(zip(old["pages"], new["pages"]), 1):
            if before["sameSize"] and not after["sameSize"]:
                changes.append({"id": id_, "page": number, "reason": f"Page size differs from {engine}."})
            if after["differentLines"] > before["differentLines"]:
                changes.append({"id": id_, "page": number, "reason": f"More text lines differ from {engine}."})
            if before.get("exactDifferentPixels") == 0 and after.get("exactDifferentPixels", 0) > 0:
                changes.append({"id": id_, "page": number, "reason": f"A pixel-exact raster match with {engine} was lost."})
            if after["pixelDifference"] > before["pixelDifference"] + tolerance:
                changes.append({"id": id_, "page": number, "reason": "Pixel difference increased."})
    return changes


def digest_file(path):
    with path.open("rb") as data:
        return hashlib.file_digest(data, "sha256").hexdigest()


def font_digest(manifest):
    if not manifest:
        return None
    faces = json.loads(manifest.read_text(encoding="utf-8"))
    for face in faces:
        face["sha256"] = digest_file(manifest.parent / face.pop("file"))
    return hashlib.sha256(json.dumps(faces, sort_keys=True).encode()).hexdigest()


def browser_font_digest(manifest):
    if not manifest:
        return None
    content = manifest.read_bytes()
    digest = hashlib.sha256(content)
    for face in json.loads(content):
        digest.update(bytes.fromhex(digest_file(manifest.parent / face["file"])))
    return digest.hexdigest()


def reference_digest(reference, source_digest, require_metadata, reference_engine="word"):
    digest = digest_file(reference)
    if require_metadata:
        facts = json.loads(reference.with_suffix(".json").read_text(encoding="utf-8-sig"))
        version_fields = ("wordVersion", "wordBuild") if reference_engine == "word" else ("libreOfficeVersion",)
        if (facts.get("sourceSha256") != source_digest or facts.get("pdfSha256") != digest
                or any(not isinstance(facts.get(field), str) or not facts[field].strip() for field in version_fields)):
            engine, _ = REFERENCE_ENGINES[reference_engine]
            raise ValueError(f"The {engine} reference metadata does not match the pinned DOCX and PDF.")
    return digest


def count_pdf_pages(path):
    with fitz.open(path) as pdf:
        if not pdf.is_pdf or not pdf.page_count:
            raise ValueError("Expected a PDF with at least one page.")
        return pdf.page_count


def render_headless(bun, source, candidate, sha256, fonts, timeout, clock=None, short_date_format=None):
    args = [bun, str(HERE / "render.ts"), str(source), str(candidate), sha256]
    if short_date_format or clock or fonts:
        args.append(str(fonts) if fonts else "")
    if short_date_format or clock:
        args.append(clock or "")
    if short_date_format:
        args.append(short_date_format)
    proc = subprocess.run(
        args,
        timeout=timeout, capture_output=True, encoding="utf-8", errors="replace",
    )
    if proc.returncode != 2:
        proc.check_returncode()
        return None
    error = json.loads(proc.stderr)["loadError"]
    candidate.with_suffix(".json").write_text(
        json.dumps({"loadError": error, "sourceSha256": sha256}), encoding="utf-8"
    )
    return error


def summarize(results, without_word, viewer):
    successes = [entry for entry in results if "outputPages" in entry]
    summary = {"total": len(results), "compared": len(successes),
               "outputPages": sum(entry["outputPages"] for entry in successes),
               "knownLoadFailures": sum("knownLoadError" in entry for entry in results)}
    if not without_word:
        exact_changed = sum(page["exactDifferentPixels"] for entry in successes for page in entry["pages"])
        exact_total = sum(page["exactPixels"] for entry in successes for page in entry["pages"])
        summary.update(
            samePageCount=sum(entry["samePageCount"] for entry in successes),
            sameLines=sum(entry["sameLines"] for entry in successes),
            sameExactRaster=sum(entry["sameExactRaster"] for entry in successes),
            exactDifferentPixels=exact_changed,
            exactPixels=exact_total,
            meanPixelDifference=round(sum(entry["pixelDifference"] for entry in successes) / len(successes), 6) if successes else None,
        )
        if viewer:
            summary["sameViewerPageCount"] = sum(entry["sameViewerPageCount"] for entry in successes)
    if viewer:
        summary["sameViewerPdfPageCount"] = sum(entry["sameViewerPdfPageCount"] for entry in successes)
    return summary


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("references", type=Path)
    p.add_argument("output", type=Path)
    p.add_argument("report", type=Path)
    p.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST)
    p.add_argument("--documents", type=Path, help="Render candidates from this DOCX cache.")
    p.add_argument("--fonts", type=Path, help="Manifest of TTF files for candidate exports.")
    p.add_argument("--clock", help="ISO date and time for date and time fields in headless exports.")
    p.add_argument("--short-date-format", help="Regional short-date format code for linked chart axes in headless exports.")
    p.add_argument("--viewer-layout", action="store_true", help="Compare PDFs and Print Layout page counts from the browser pass.")
    p.add_argument("--without-word", action="store_true", help="Validate the candidate PDF pipeline without Word references.")
    p.add_argument("--reference-engine", choices=REFERENCE_ENGINES, default="word")
    p.add_argument("--require-reference-metadata", action="store_true", help="Check each reference against its recording metadata.")
    p.add_argument("--require-exact", action="store_true", help="Fail unless every document matches the native page count, text lines and raster pixels.")
    p.add_argument("--baseline", type=Path)
    p.add_argument("--exact", action="store_true",
                   help="Require matching page dimensions, text lines, and every raster pixel.")
    p.add_argument("--pixel-regression", type=float, default=0.001)
    p.add_argument("--timeout", type=int, default=120)
    p.add_argument("--limit", type=int)
    args = p.parse_args()
    if args.limit is not None and args.limit < 1 or args.timeout < 1 or not 0 <= args.pixel_regression <= 1:
        p.error("Invalid document limit, timeout, or pixel tolerance.")
    if args.viewer_layout and (args.documents or args.clock or args.short_date_format):
        p.error("The browser pass supplies its own PDFs and regional settings.")
    if args.without_word and (args.baseline or args.require_reference_metadata or args.require_exact or args.exact):
        p.error("Baseline and exact comparisons require reference PDFs.")
    if args.require_exact:
        args.require_reference_metadata = True
    if args.reference_engine == "libreoffice":
        if args.without_word:
            p.error("Choose either a LibreOffice comparison or a candidate-only run.")
        args.require_reference_metadata = True
    engine, reference_pages_key = REFERENCE_ENGINES[args.reference_engine]
    revision = subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=HERE, text=True).strip()
    fingerprint = hashlib.sha256(args.manifest.read_bytes()).hexdigest()
    fonts_sha256 = browser_font_digest(args.fonts) if args.viewer_layout else font_digest(args.fonts)
    profile = {"version": 2, "dpi": DPI, "pixelTolerance": PIXEL_TOLERANCE, "renderer": fitz.VersionBind, "pillow": pillow_version, "fontsSha256": fonts_sha256,
               "candidateSource": "viewer" if args.viewer_layout else "headless",
               "verifiedReferenceMetadata": args.require_reference_metadata}
    if args.reference_engine == "word":
        profile["wordReferences"] = not args.without_word
    else:
        profile["referenceEngine"] = args.reference_engine
    if args.exact:
        profile.update(pixelTolerance=0, rasterMode="exact")
    if args.clock:
        profile["clock"] = args.clock
    if args.short_date_format:
        profile["shortDateFormat"] = args.short_date_format
    entries = docs(args.manifest)[:args.limit]
    prior = json.loads(args.baseline.read_text(encoding="utf-8")) if args.baseline else None
    recoveries = {}
    if prior is not None:
        if prior["comparison"] != profile:
            p.error("The baseline uses a different comparison profile.")
        try:
            recoveries = baseline_recoveries(prior, fingerprint)
        except ValueError as error:
            p.error(str(error))
        if prior["results"].keys() != {entry["id"] for entry in entries} or any(
            "error" in result for result in prior["results"].values()
        ):
            p.error("The baseline needs successful results for exactly the selected corpus documents.")
        correct_first_pages(prior)
    args.output.mkdir(parents=True, exist_ok=True)
    bun = which("bun")
    if args.documents and not bun:
        p.error("Bun is required to render the candidate PDFs.")
    results = {}
    for entry in entries:
        id_ = entry["id"]
        reference = args.references / f"{id_}.pdf"
        candidate = args.output / f"{id_}.pdf"
        try:
            if not args.without_word:
                reference_sha = reference_digest(
                    reference, entry["sha256"], args.require_reference_metadata, args.reference_engine,
                )
            expected_error = entry.get("expectedLoadError")
            facts = {}
            if args.documents:
                observed_error = render_headless(
                    bun, args.documents / f"{id_}.docx", candidate, entry["sha256"], args.fonts, args.timeout,
                    args.clock, args.short_date_format,
                )
            elif args.viewer_layout or expected_error:
                facts = json.loads(candidate.with_suffix(".json").read_text(encoding="utf-8"))
                if facts["sourceSha256"] != entry["sha256"]:
                    raise ValueError("The candidate has invalid source metadata.")
                if args.viewer_layout and facts.get("fontsSha256") != fonts_sha256:
                    raise ValueError("The browser export uses a different font manifest or font files.")
                observed_error = facts.get("loadError")
            else:
                observed_error = None
            if observed_error != expected_error:
                if observed_error is None:
                    raise ValueError("This document now opens. Remove its expected load error.")
                raise ValueError(f"Unexpected document load error: {observed_error}")
            if expected_error:
                result = {"knownLoadError": expected_error}
                if not args.without_word:
                    result.update({"referenceSha256": reference_sha, reference_pages_key: count_pdf_pages(reference)})
                results[id_] = result
                continue
            if args.without_word:
                result = {"outputPages": count_pdf_pages(candidate)}
            else:
                result = compare(reference, candidate, reference_pages_key, exact=args.exact) | {"referenceSha256": reference_sha}
            if args.viewer_layout:
                pages = facts["pages"]
                if type(pages) is not int or pages < 1:
                    raise ValueError("The viewer recorded an invalid Print Layout page count.")
                result.update(viewerPages=pages, sameViewerPdfPageCount=pages == result["outputPages"])
                if not args.without_word:
                    result["sameViewerPageCount"] = pages == result[reference_pages_key]
            results[id_] = result
        except (OSError, RuntimeError, ValueError, KeyError, subprocess.SubprocessError) as error:
            results[id_] = {"error": str(error)}
            print(f"{id_}: {error}", file=sys.stderr)
    by_source = {}
    for entry in entries:
        result = results[entry["id"]]
        result["source"] = entry.get("source", "superdoc")
        result.update({key: entry[key] for key in ("language", "type", "path", "bug") if key in entry})
        by_source.setdefault(result["source"], []).append(result)
    changes = regressions(prior["results"], results, args.pixel_regression, recoveries, args.reference_engine) if prior else []
    summary = summarize(list(results.values()), args.without_word, args.viewer_layout)
    if args.exact:
        summary.update(exact_summary(results.values(), args.viewer_layout))
    report = {
        "revision": revision,
        "manifestSha256": fingerprint,
        "comparison": profile,
        "baselineRevision": prior["revision"] if prior else None,
        **summary,
        "sources": {source: summarize(rows, args.without_word, args.viewer_layout) for source, rows in by_source.items()},
        "regressions": changes,
        "results": results,
    }
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    print(f'Validated {report["compared"]} PDF exports and {report["knownLoadFailures"]} known load '
          f'failures across {report["total"]} documents. Exported pages: {report["outputPages"]}.')
    if not args.without_word:
        print(f'{report["samePageCount"]} match {engine}\'s page count. '
              f'{report["sameLines"]} match line by line. {len(changes)} regressions.')
        print(f'{report["sameExactRaster"]} match every raster pixel. '
              f'{report["exactDifferentPixels"]} of {report["exactPixels"]} compared pixels differ exactly.')
    if args.viewer_layout:
        print(f'{report["sameViewerPdfPageCount"]} PDFs match the viewer page count.')
        if not args.without_word:
            print(f'{report["sameViewerPageCount"]} match {engine}\'s page count on screen.')
    if args.exact:
        print(f'{report["exactMatches"]}/{report["total"]} exact matches. '
              f'{report["zeroRasterDifference"]} have identical rasters.')
    for change in changes:
        id_ = change["id"]
        name = results.get(id_, {}).get("path", id_)
        page = f' (page {change["page"]})' if "page" in change else ""
        print(f'{profile["candidateSource"]}: {name}{page}: {change["reason"]}', file=sys.stderr)
    exact_failure = args.require_exact and (
        summary["compared"] != len(results)
        or summary["sameLines"] != len(results)
        or summary["sameExactRaster"] != len(results)
    )
    return int(summary["compared"] + summary["knownLoadFailures"] != len(results) or bool(changes)
               or exact_failure or (args.exact and summary["exactMatches"] != len(results)))


if __name__ == "__main__":
    sys.exit(main())
