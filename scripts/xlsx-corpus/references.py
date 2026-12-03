"""Record Calc PDFs in a disposable LibreOffice profile and verify native references."""

import argparse
from concurrent.futures import ThreadPoolExecutor
import json
from pathlib import Path
from shutil import which
import subprocess
from tempfile import TemporaryDirectory

import fitz

from manifest import DEFAULT_MANIFEST, checked_path, digest_file, read_manifest


def read_reference(directory, row, engine):
    pdf = directory / f"{row['id']}.pdf"
    metadata = json.loads(pdf.with_suffix(".json").read_text(encoding="utf-8-sig"))
    if (metadata["engine"] != engine or not metadata["version"]
            or metadata["sourceSha256"] != row["sha256"]):
        raise ValueError(f"{pdf.name} has different reference metadata or workbook bytes.")
    if "error" in metadata:
        raise ValueError(f"{metadata['stage']}: {metadata['error']}")
    if metadata["pdfSha256"] != digest_file(pdf):
        raise ValueError(f"{pdf.name} differs from the recorded PDF bytes.")
    if engine == "calc" and "displayDpi" in metadata and not valid_display_dpi(metadata["displayDpi"]):
        raise ValueError(f"{pdf.name} has an invalid Calc display DPI.")
    return pdf, metadata


def valid_display_dpi(dpi):
    return type(dpi) in (int, float) and 0 < dpi < float("inf")


def calc_version(soffice):
    if not soffice:
        raise ValueError("Provide the LibreOffice soffice executable with --soffice.")
    version = subprocess.check_output([soffice, "--version"], text=True, timeout=20).strip()
    if not version.startswith("LibreOffice "):
        raise ValueError(f"Could not identify the LibreOffice version from {soffice}.")
    return version


def calc_pdf(soffice, source, output, timeout):
    with TemporaryDirectory() as temp:
        directory = Path(temp)
        profile = (directory / "profile").as_uri()
        proc = subprocess.run([
            soffice, f"-env:UserInstallation={profile}", "--headless", "--norestore",
            "--convert-to", "pdf:calc_pdf_Export", "--outdir", str(directory), str(source.resolve()),
        ], capture_output=True, text=True, errors="replace", timeout=timeout)
        pdf = directory / f"{source.stem}.pdf"
        if proc.returncode or not pdf.exists():
            raise ValueError(f"Calc did not export a PDF: {(proc.stderr or proc.stdout).strip()}")
        with fitz.open(pdf) as document:
            if not document.is_pdf:
                raise ValueError("Calc did not produce a valid PDF.")
        output.write_bytes(pdf.read_bytes())


def record(args, row, version):
    case = row["id"]
    try:
        source = checked_path(args.documents, row)
        pdf = args.references / f"{case}.pdf"
        metadata = pdf.with_suffix(".json")
        if metadata.exists():
            _, facts = read_reference(args.references, row, "calc")
            if facts["version"] != version:
                raise ValueError("Use a fresh reference directory for a different Calc version.")
            if args.display_dpi is not None and facts.get("displayDpi") != args.display_dpi:
                raise ValueError("Use a fresh reference directory to record a different display DPI.")
            return True
        print(f"Recording {case}", flush=True)
        calc_pdf(args.soffice, source, pdf, args.timeout)
        facts = {"engine": "calc", "version": version, "sourceSha256": row["sha256"], "pdfSha256": digest_file(pdf)}
        if args.display_dpi is not None:
            facts["displayDpi"] = args.display_dpi
        temporary = metadata.with_suffix(".partial")
        temporary.write_text(json.dumps(facts) + "\n", encoding="utf-8")
        temporary.replace(metadata)
        return True
    except (OSError, ValueError, KeyError, RuntimeError, subprocess.SubprocessError) as error:
        print(f"{case}: {error}", flush=True)
        return False


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("documents", type=Path)
    p.add_argument("references", type=Path)
    p.add_argument("--soffice", default=which("soffice"))
    p.add_argument("--display-dpi", type=float, help="Record the display DPI of this Calc session")
    p.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST)
    p.add_argument("--limit", type=int)
    p.add_argument("--timeout", type=int, default=60)
    p.add_argument("--workers", type=int, default=2, choices=range(1, 5))
    args = p.parse_args()
    if args.display_dpi is not None and not valid_display_dpi(args.display_dpi):
        p.error("--display-dpi must be a positive finite number.")
    _, rows = read_manifest(args.manifest, args.limit)
    version = calc_version(args.soffice)
    args.references.mkdir(parents=True, exist_ok=True)
    with ThreadPoolExecutor(max_workers=args.workers) as workers:
        outcomes = list(workers.map(lambda row: record(args, row, version), rows))
    return int(not all(outcomes))


if __name__ == "__main__":
    raise SystemExit(main())
