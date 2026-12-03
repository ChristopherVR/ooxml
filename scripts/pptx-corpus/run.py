"""Record reference PDFs and measure PowerPoint corpus conversion parity."""

import argparse
from collections import Counter
import hashlib
import json
from pathlib import Path
from shutil import which
import subprocess
import sys
from tempfile import TemporaryDirectory

import fitz
from PIL import __version__ as pillow_version

HERE = Path(__file__).resolve().parent
sys.path[:0] = [str(HERE.parent / directory) for directory in ("docx-corpus", "corpus")]
from manifest import read_manifest
from pdf_metrics import DPI, PIXEL_TOLERANCE, compare_pdfs
from text_differences import explain_text_difference

ENGINES = ("powerpoint", "libreoffice")
MAX_PAGES = 100


def digest(path):
    with path.open("rb") as data:
        return hashlib.file_digest(data, "sha256").hexdigest()


def run(command, timeout):
    result = subprocess.run(command, capture_output=True, encoding="utf-8", errors="replace", timeout=timeout)
    if result.returncode:
        raise RuntimeError((result.stderr.strip() or result.stdout.strip())[-2000:]
                           or f"{Path(command[0]).name} exited with status {result.returncode}.")
    return result.stdout.strip()


def pdf_pages(path):
    with fitz.open(path) as pdf:
        if not pdf.is_pdf or not 1 <= pdf.page_count <= MAX_PAGES:
            raise ValueError(f"Expected a PDF with 1 to {MAX_PAGES} pages.")
        return pdf.page_count


def checked_deck(documents, entry):
    deck = documents / f'{entry["id"]}.pptx'
    if digest(deck) != entry["sha256"]:
        raise ValueError("The PPTX differs from its pinned digest.")
    return deck


def checked_reference(path, entry, engine):
    facts = json.loads(path.with_suffix(".json").read_text(encoding="utf-8-sig"))
    version = facts.get("version")
    expected_error = entry.get("powerpointOpenError") if engine == "powerpoint" else None
    if facts.get("openError") != expected_error:
        raise ValueError(f"The {engine} open result differs from the manifest.")
    if (facts.get("engine") != engine or facts.get("sourceSha256") != entry["sha256"]
            or not isinstance(version, str) or not version.strip()
            or (expected_error and (path.exists() or "pdfSha256" in facts))
            or (not expected_error and facts.get("pdfSha256") != digest(path))):
        raise ValueError(f"The {engine} reference metadata differs from the pinned PPTX or reference PDF.")
    return facts


def write_json(path, value):
    path.write_text(json.dumps(value, indent=2) + "\n", encoding="utf-8")


def record_one(args, deck, target, entry, version):
    with TemporaryDirectory(dir=target.parent) as directory:
        folder = Path(directory)
        pdf = folder / target.name
        open_error = None
        if args.engine == "powerpoint":
            output = run([which("pwsh") or "pwsh", "-NoProfile", "-NonInteractive", "-File",
                          str(HERE / "record-powerpoint.ps1"), "-Deck", str(deck), "-Pdf", str(pdf)], args.timeout)
            capture = json.loads(output)
            captured, open_error = capture["version"], capture["openError"]
            if open_error != entry.get("powerpointOpenError"):
                raise ValueError(f"PowerPoint open result differs from the manifest (observed {open_error or 'opened'}).")
        else:
            profile = (folder / "profile").as_uri()
            run([args.soffice, f"-env:UserInstallation={profile}", "--headless", "--convert-to",
                 "pdf:impress_pdf_Export", "--outdir", str(folder), str(deck)], args.timeout)
            captured = version
        if not captured or (version and captured != version):
            raise ValueError("The reference cache would use more than one app version. Use a fresh directory.")
        facts = {"engine": args.engine, "version": captured, "sourceSha256": entry["sha256"]}
        if open_error:
            facts["openError"] = open_error
        else:
            pdf_pages(pdf)
            facts["pdfSha256"] = digest(pdf)
        metadata = pdf.with_suffix(".json")
        write_json(metadata, facts)
        if not open_error:
            pdf.replace(target)
        metadata.replace(target.with_suffix(".json"))
        return facts


def record(args, entries):
    target = args.references.resolve()
    target.mkdir(parents=True, exist_ok=True)
    version = run([args.soffice, "--version"], args.timeout) if args.engine == "libreoffice" else None
    failed = 0
    for entry in entries:
        try:
            deck = checked_deck(args.documents, entry).resolve()
            pdf = target / f"{deck.stem}.pdf"
            if pdf.with_suffix(".json").exists():
                facts = checked_reference(pdf, entry, args.engine)
            else:
                facts = record_one(args, deck, pdf, entry, version)
            if version and version != facts["version"]:
                raise ValueError("The reference cache uses more than one app version. Use a fresh directory.")
            version = facts["version"]
            print(f'Verified {entry["path"]}', flush=True)
        except (OSError, ValueError, RuntimeError, subprocess.SubprocessError) as error:
            failed += 1
            print(f'{entry["path"]}: {error}', file=sys.stderr, flush=True)
    return int(failed > 0)


def page_regressions(before, after):
    if before["reference"] != after["reference"]:
        return ["Reference PDF or app version changed."]
    if "openError" in after["reference"]:
        return []
    old, new = before["metrics"], after["metrics"]
    changes = []
    if abs(new["outputPages"] - new["referencePages"]) > abs(old["outputPages"] - old["referencePages"]):
        changes.append("The page count moved farther from the reference.")
    for index, (previous, current) in enumerate(zip(old["pages"], new["pages"]), 1):
        if previous["sameSize"] and not current["sameSize"]:
            changes.append(f"Page {index} size changed.")
        if current["differentLines"] > previous["differentLines"]:
            changes.append(f"Page {index} has more different text lines.")
        if current["pixelDifference"] > previous["pixelDifference"] + 0.001:
            changes.append(f"Page {index} pixel difference increased.")
    return changes


def profile_for(args):
    fonts = []
    if args.fonts:
        for face in json.loads(args.fonts.read_text(encoding="utf-8")):
            fonts.append({**{key: value for key, value in face.items() if key != "file"},
                          "sha256": digest(args.fonts.parent / face["file"])})
    return {"schema": 1, "manifestSha256": digest(args.manifest), "dpi": DPI, "pixelTolerance": PIXEL_TOLERANCE,
            "pymupdf": fitz.VersionBind, "pillow": pillow_version, "fonts": fonts}


def compare(args, entries):
    references = {engine: path for engine in ENGINES if (path := getattr(args, engine))}
    if any(path.resolve() == args.output.resolve() for path in references.values()):
        raise ValueError("Candidate PDFs need a separate directory from the reference PDFs.")
    profile = profile_for(args) | {"referenceEngines": list(references)}
    prior = None
    if args.baseline:
        if args.baseline.resolve() == args.report.resolve():
            raise ValueError("The report and accepted baseline need separate paths.")
        prior = json.loads(args.baseline.read_text(encoding="utf-8"))
        if (not references or prior["profile"] != profile or prior["results"].keys() != {row["id"] for row in entries}
                or any("error" in row for row in prior["results"].values())):
            raise ValueError("A baseline needs successful measurements for the same fixtures, engines, fonts and PDF tools.")

    bun = which("bun")
    if not bun:
        raise ValueError("Bun is required to render candidate PDFs.")
    args.output.mkdir(parents=True, exist_ok=True)
    results, changes, versions = {}, [], {}
    for entry in entries:
        id_ = entry["id"]
        row = results[id_] = {"path": entry["path"], "feature": entry["feature"], "comparisons": {}}
        try:
            deck = checked_deck(args.documents, entry)
            candidate = args.output / f"{id_}.pdf"
            candidate.unlink(missing_ok=True)
            output = run([bun, str(HERE / "render.ts"), str(deck), str(candidate), entry["sha256"],
                          *([str(args.fonts)] if args.fonts else [])], args.timeout)
            row["export"] = json.loads(output.splitlines()[-1])
            if pdf_pages(candidate) != row["export"]["pages"]:
                raise ValueError("The candidate page count differs from its export report.")
            compared_references = []
            for engine, folder in references.items():
                reference = folder / candidate.name
                facts = checked_reference(reference, entry, engine)
                if facts["version"] != versions.setdefault(engine, facts["version"]):
                    raise ValueError(f"The {engine} reference cache uses more than one app version.")
                measurement = {"reference": facts}
                if "openError" not in facts:
                    measurement["metrics"] = compare_pdfs(
                        reference, candidate, max_pages=MAX_PAGES, explain_text=explain_text_difference,
                    )
                    compared_references.append(reference)
                row["comparisons"][engine] = measurement
                if prior:
                    old = prior["results"][id_]["comparisons"][engine]
                    changes.extend({"path": entry["path"], "engine": engine, "reason": reason}
                                   for reason in page_regressions(old, measurement))
            if len(compared_references) == 2:
                row["referenceAgreement"] = compare_pdfs(
                    *compared_references, max_pages=MAX_PAGES, explain_text=explain_text_difference,
                )
        except (OSError, ValueError, RuntimeError, subprocess.SubprocessError) as error:
            row["error"] = str(error)
            print(f'{entry["path"]}: {error}', file=sys.stderr, flush=True)
    successful = [row for row in results.values() if "error" not in row]
    summary = {}
    for engine in references:
        metrics = [row["comparisons"][engine]["metrics"] for row in successful
                   if "metrics" in row["comparisons"][engine]]
        summary[engine] = {"version": versions.get(engine), "compared": len(metrics),
                           "knownOpenRejections": len(successful) - len(metrics),
                           "samePageCount": sum(row["samePageCount"] for row in metrics),
                           "sameLines": sum(row["sameLines"] for row in metrics),
                           "textDifferencePages": dict(Counter(
                               page["textDifference"] for row in metrics for page in row["pages"]
                               if "textDifference" in page
                           ))}
    revision = run(["git", "-C", str(HERE.parents[1]), "rev-parse", "HEAD"], args.timeout)
    report = {"revision": revision, "profile": profile,
              "exported": len(successful), "total": len(entries), "summary": summary,
              "regressions": changes, "results": results}
    args.report.parent.mkdir(parents=True, exist_ok=True)
    write_json(args.report, report)
    print(f'Exported {len(successful)}/{len(entries)} decks.')
    if prior:
        print(f"Detected {len(changes)} PDF regressions against the accepted baseline.")
    for engine, counts in summary.items():
        print(f'{engine}: {counts["samePageCount"]}/{counts["compared"]} match page counts, '
              f'{counts["sameLines"]}/{counts["compared"]} match extracted lines. '
              f'{counts["knownOpenRejections"]} known open rejections.')
    return int(len(successful) != len(entries) or bool(changes))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="action", required=True)
    capture = commands.add_parser("record", help="Capture PDFs using one native app.")
    capture.add_argument("engine", choices=ENGINES)
    capture.add_argument("references", type=Path)
    capture.add_argument("--soffice", default="soffice", help="LibreOffice executable (soffice.com on Windows).")
    measure = commands.add_parser("compare", help="Export PPTX with ooxml-core and measure PDF differences.")
    measure.add_argument("output", type=Path)
    measure.add_argument("report", type=Path)
    for engine in ENGINES:
        measure.add_argument(f"--{engine}", type=Path, help=f"Directory of verified {engine} PDFs.")
    measure.add_argument("--fonts", type=Path)
    measure.add_argument("--baseline", type=Path)
    for command in (capture, measure):
        command.add_argument("documents", type=Path)
        command.add_argument("--manifest", type=Path, default=HERE / "sample.json")
        command.add_argument("--limit", type=int)
        command.add_argument("--timeout", type=int, default=120)
    args = parser.parse_args()
    if args.timeout < 1 or (args.limit is not None and args.limit < 1):
        parser.error("The limit and timeout must be positive.")
    try:
        manifest = read_manifest(args.manifest)
        if manifest.get("format") != "pptx":
            raise ValueError("The manifest must describe a PPTX corpus.")
        entries = manifest["documents"][:args.limit]
        if args.action == "record":
            return record(args, entries)
        return compare(args, entries)
    except (KeyError, OSError, ValueError, RuntimeError, subprocess.SubprocessError) as error:
        parser.error(str(error))


if __name__ == "__main__":
    sys.exit(main())
