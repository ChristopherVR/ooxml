"""Measure XLSX round-trip preservation and PDF parity with independent Office references."""

import argparse
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
import hashlib
import json
from pathlib import Path
from shutil import which
import subprocess
import sys

import fitz
from PIL import __version__ as pillow_version

from manifest import DEFAULT_MANIFEST, HERE, ROOT, checked_path, digest_file, read_manifest
from references import calc_pdf, calc_version, read_reference

sys.path.insert(0, str(HERE.parent / "corpus"))
from pdf_metrics import DPI, PIXEL_TOLERANCE, compare_pdfs

MAX_PDF_PAGES = 200
PIXEL_REGRESSION = 0.001


def compare_case(args, row, references):
    result = {**row, "errors": {}, "comparisons": {}}
    errors = result["errors"]
    try:
        source = checked_path(args.documents, row)
    except (OSError, ValueError) as error:
        errors["input"] = str(error)
        return result

    native = {}
    reference_errors = {}
    for engine, directory in references.items():
        try:
            native[engine] = read_reference(directory, row, engine)
        except FileNotFoundError:
            reference_errors[f"{engine}Reference"] = "The recorded PDF or reference metadata is missing."
        except (OSError, ValueError, KeyError) as error:
            reference_errors[f"{engine}Reference"] = str(error)

    output = args.output / row["id"]
    output.mkdir()
    command = [args.bun, str(HERE / "render.ts"), str(source.resolve()), str(output.resolve()), row["sha256"]]
    command.extend([str(args.fonts.resolve()) if args.fonts else "", args.print_profile])
    calc_reference = native.get("calc")
    if args.print_profile == "calc" and calc_reference and "displayDpi" in calc_reference[1]:
        command.append(str(calc_reference[1]["displayDpi"]))
    try:
        proc = subprocess.run(command, cwd=ROOT, capture_output=True, encoding="utf-8", errors="replace", timeout=args.timeout)
        if proc.returncode:
            raise ValueError((proc.stderr or proc.stdout).strip()[-2000:])
        result.update(json.loads(proc.stdout))
    except (OSError, ValueError, subprocess.SubprocessError) as error:
        errors["core"] = str(error)
    errors = result["errors"]
    errors.update(reference_errors)

    candidate = output / "output.pdf"
    for engine, (reference, facts) in native.items():
        reference_stamp = {"referenceSha256": facts["pdfSha256"], "version": facts["version"]}
        if engine == "calc" and "displayDpi" in facts:
            reference_stamp["referenceDisplayDpi"] = facts["displayDpi"]
        if engine == "excel" and "sheets" in result:
            result["excelSheets"] = facts.get("sheets")
            if result["excelSheets"] != result["sheets"]:
                errors["excelSheets"] = "Loaded worksheet names, order or visibility differ from Excel."
        if "pdf" in result:
            try:
                candidate_pdf = candidate if result["pdf"]["pages"] else None
                metrics = compare_pdfs(reference, candidate_pdf, max_pages=MAX_PDF_PAGES, allow_empty=True)
                result["comparisons"][engine] = {**reference_stamp, **metrics}
            except (OSError, ValueError, RuntimeError) as error:
                errors[f"{engine}Comparison"] = str(error)
        if engine == "calc" and args.soffice and "roundtrip" in result:
            try:
                if facts["version"] != args.calc_version:
                    raise ValueError("Calc round-trip needs the same version as the reference.")
                saved_pdf = output / "calc-roundtrip.pdf"
                calc_pdf(args.soffice, output / source.name, saved_pdf, args.timeout)
                metrics = compare_pdfs(reference, saved_pdf, max_pages=MAX_PDF_PAGES, allow_empty=True)
                result["comparisons"]["calcRoundtrip"] = {**reference_stamp, **metrics}
            except (OSError, ValueError, RuntimeError, subprocess.SubprocessError) as error:
                errors["calcRoundtrip"] = str(error)
    return result


def summarize(cases):
    comparisons = {}
    for name in sorted({key for case in cases for key in case["comparisons"]}):
        measurements = [case["comparisons"][name] for case in cases if name in case["comparisons"]]
        comparisons[name] = {
            "compared": len(measurements),
            "samePageCount": sum(item["samePageCount"] for item in measurements),
            "bothEmpty": sum(item["referencePages"] == item["outputPages"] == 0 for item in measurements),
            "sameLines": sum(bool(item["pages"]) and item["sameLines"] for item in measurements),
            "sameRaster": sum(bool(item["pages"]) and item["samePageCount"] and all(
                p["sameSize"] and p["differentPixels"] == 0 for p in item["pages"]
            ) for item in measurements),
        }
    return {
        "workbooks": len(cases),
        "roundTripped": sum("roundtrip" in case for case in cases),
        "roundTripsWithDifferences": sum(case.get("roundtrip", {}).get("count", 0) > 0 for case in cases),
        "headlessPdfs": sum(case.get("pdf", {}).get("pages", 0) > 0 for case in cases),
        "headlessNoPrintablePages": sum(case.get("pdf", {}).get("pages") == 0 for case in cases),
        "errorsByStage": dict(Counter(stage for case in cases for stage in case["errors"])),
        "comparisons": comparisons,
    }


def regressions(baseline, current):
    if baseline["profile"] != current["profile"] or list(baseline["cases"]) != list(current["cases"]):
        raise ValueError("The baseline uses a different corpus, PDF profile or reference selection.")
    changes = []
    for case, after in current["cases"].items():
        before = baseline["cases"][case]
        for stage, message in after["errors"].items():
            if before["errors"].get(stage) != message:
                changes.append(f"{case}: {stage}: {message}")
        old_trip = before.get("roundtrip", {})
        new_trip = after.get("roundtrip", {})
        for kind, count in new_trip.get("byKind", {}).items():
            if count > old_trip.get("byKind", {}).get(kind, 0):
                changes.append(f"{case}: more {kind} differences after saving.")
        if new_trip.get("truncated") and not old_trip.get("truncated"):
            changes.append(f"{case}: round-trip comparison exceeded its difference budget.")
        for name, old in before["comparisons"].items():
            new = after["comparisons"].get(name)
            prefix = f"{case}: {name}"
            if not new or new["referenceSha256"] != old["referenceSha256"] or new["version"] != old["version"]:
                changes.append(f"{prefix}: comparison missing or reference changed.")
                continue
            dpi = old.get("referenceDisplayDpi")
            if dpi is not None and new.get("referenceDisplayDpi") != dpi:
                changes.append(f"{prefix}: recorded display DPI changed.")
            if abs(new["referencePages"] - new["outputPages"]) > abs(old["referencePages"] - old["outputPages"]):
                changes.append(f"{prefix}: page count moved farther from the reference.")
            for page, (left, right) in enumerate(zip(old["pages"], new["pages"]), 1):
                if ((left["sameSize"] and not right["sameSize"])
                        or right["differentLines"] > left["differentLines"]
                        or right["pixelDifference"] > left["pixelDifference"] + PIXEL_REGRESSION):
                    changes.append(f"{prefix}: text, size or raster fidelity worsened on page {page}.")
    return changes


def font_fingerprint(path):
    if not path:
        return None
    faces = json.loads(path.read_text(encoding="utf-8"))
    for face in faces:
        face["sha256"] = digest_file(path.parent / face.pop("file"))
    return hashlib.sha256(json.dumps(faces, sort_keys=True).encode()).hexdigest()


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("documents", type=Path)
    p.add_argument("output", type=Path, help="New directory for the report, round-tripped workbooks and PDFs")
    p.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST)
    p.add_argument("--calc", type=Path, help="Recorded Calc references")
    p.add_argument("--excel", type=Path, help="Recorded Excel references")
    p.add_argument("--print-profile", choices=("excel", "calc"), default="excel",
                   help="Print rules for the headless exporter")
    p.add_argument("--soffice", help="Also reopen saved XLSX files and compare their PDF output with the original Calc reference")
    p.add_argument("--fonts", type=Path)
    p.add_argument("--baseline", type=Path)
    p.add_argument("--limit", type=int)
    p.add_argument("--timeout", type=int, default=60)
    p.add_argument("--workers", type=int, default=2, choices=range(1, 5))
    args = p.parse_args()
    args.bun = which("bun")
    if not args.bun:
        p.error("Bun is required to run the XLSX reader, writer and PDF exporter.")
    if args.soffice and not args.calc:
        p.error("--soffice requires --calc references.")
    if args.soffice:
        args.calc_version = calc_version(args.soffice)
    revision, rows = read_manifest(args.manifest, args.limit)
    references = {name: folder for name, folder in (("calc", args.calc), ("excel", args.excel)) if folder}
    profile = {
        "version": 1, "manifestSha256": digest_file(args.manifest), "libreOfficeRevision": revision,
        "referenceEngines": list(references), "calcRoundtrip": bool(args.soffice),
        "dpi": DPI, "pixelTolerance": PIXEL_TOLERANCE, "maxPdfPages": MAX_PDF_PAGES,
        "renderer": fitz.VersionBind, "pillow": pillow_version, "fontsSha256": font_fingerprint(args.fonts),
    }
    if args.print_profile != "excel":
        profile["printProfile"] = args.print_profile
    baseline = json.loads(args.baseline.read_text(encoding="utf-8")) if args.baseline else None
    args.output.mkdir(parents=True, exist_ok=False)
    with ThreadPoolExecutor(max_workers=args.workers) as workers:
        cases = list(workers.map(lambda row: compare_case(args, row, references), rows))
    report = {"profile": profile, "summary": summarize(cases), "cases": {case["id"]: case for case in cases}}
    if baseline is not None:
        try:
            report["regressions"] = regressions(baseline, report)
        except ValueError as error:
            report["regressions"] = [str(error)]
    (args.output / "report.json").write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    print(json.dumps(report["summary"], indent=2))
    if baseline is not None:
        for change in report["regressions"]:
            print(change, file=sys.stderr)
        return int(bool(report["regressions"]))
    return int(bool(report["summary"]["errorsByStage"]))


if __name__ == "__main__":
    raise SystemExit(main())
