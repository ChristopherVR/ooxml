"""Record LibreOffice Writer PDFs from a SHA-256 pinned DOCX cache."""

import argparse
import json
from pathlib import Path
from shutil import which
import subprocess
import sys
from tempfile import TemporaryDirectory

from compare import count_pdf_pages, digest_file, reference_digest
from manifest import DEFAULT_MANIFEST, docs

BATCH_SIZE = 16

# The disposable profile has no trusted document locations. Writer's Link value 2 is Never.
PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry">
  <item oor:path="/org.openoffice.Office.Common/Security/Scripting">
    <prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop>
  </item>
  <item oor:path="/org.openoffice.Office.Writer/Content/Update">
    <prop oor:name="Link" oor:op="fuse"><value>2</value></prop>
  </item>
</oor:items>
"""


def needs_recording(source, reference, source_sha, version):
    if digest_file(source) != source_sha:
        raise ValueError("The DOCX differs from its pinned content.")
    sidecar = reference.with_suffix(".json")
    if sidecar.exists():
        reference_digest(reference, source_sha, True, "libreoffice")
        facts = json.loads(sidecar.read_text(encoding="utf-8"))
        if facts["libreOfficeVersion"] != version:
            raise ValueError("The reference has a different LibreOffice version. Use a new reference directory.")
    return not sidecar.exists()


def render_batch(soffice, sources, references, version, timeout):
    failures = 0
    with TemporaryDirectory(dir=references) as directory:
        output = Path(directory)
        profile = output / "profile"
        (profile / "user").mkdir(parents=True)
        (profile / "user/registrymodifications.xcu").write_text(PROFILE, encoding="utf-8")
        process = subprocess.run(
            [soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless", "--norestore",
             "--convert-to", "pdf:writer_pdf_Export", "--outdir", str(output),
             *(str(source) for source, _ in sources)],
            capture_output=True, text=True, errors="replace", timeout=timeout,
        )
        for source, entry in sources:
            pdf = output / source.with_suffix(".pdf").name
            try:
                if not pdf.is_file():
                    detail = process.stderr.strip() or f"exit code {process.returncode}"
                    raise ValueError(f"LibreOffice did not export a PDF: {detail}")
                count_pdf_pages(pdf)
                facts = {"sourceSha256": entry["sha256"], "pdfSha256": digest_file(pdf), "libreOfficeVersion": version}
                metadata = pdf.with_suffix(".json")
                metadata.write_text(json.dumps(facts, indent=2) + "\n", encoding="utf-8")
                pdf.replace(references / pdf.name)
                metadata.replace(references / metadata.name)
            except (OSError, RuntimeError, ValueError) as error:
                failures += 1
                print(f'{entry.get("path", entry["id"])}: {error}', file=sys.stderr)
    return failures


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("documents", type=Path)
    parser.add_argument("references", type=Path)
    parser.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST)
    parser.add_argument("--soffice", default=which("soffice.com") or which("soffice"))
    parser.add_argument("--limit", type=int)
    parser.add_argument("--timeout", type=int, default=120, help="Timeout in seconds per batch.")
    args = parser.parse_args()
    if not args.soffice:
        parser.error("LibreOffice is required. Pass the path to soffice (soffice.com on Windows).")
    if (args.limit is not None and args.limit < 1) or args.timeout < 1:
        parser.error("The document limit and timeout must be positive.")
    version = subprocess.check_output(
        [args.soffice, "--version"], text=True, errors="replace", timeout=args.timeout,
    ).strip()
    if not version.startswith("LibreOffice "):
        parser.error("Could not identify the LibreOffice version.")
    print(version, flush=True)

    references = args.references.resolve()
    references.mkdir(parents=True, exist_ok=True)
    documents = args.documents.resolve()
    entries = docs(args.manifest)[:args.limit]
    failures = 0
    pending = []
    for entry in entries:
        id_ = entry["id"]
        try:
            source = documents / f"{id_}.docx"
            if needs_recording(source, references / f"{id_}.pdf", entry["sha256"], version):
                pending.append((source, entry))
        except (OSError, ValueError, KeyError) as error:
            failures += 1
            print(f'{entry.get("path", id_)}: {error}', file=sys.stderr)
    for start in range(0, len(pending), BATCH_SIZE):
        batch = pending[start:start + BATCH_SIZE]
        try:
            failures += render_batch(args.soffice, batch, references, version, args.timeout)
        except (OSError, subprocess.SubprocessError) as error:
            failures += len(batch)
            for _, entry in batch:
                print(f'{entry.get("path", entry["id"])}: {error}', file=sys.stderr)
    print(f"Verified {len(entries) - failures}/{len(entries)} LibreOffice reference PDFs.")
    return int(bool(failures))


if __name__ == "__main__":
    sys.exit(main())
