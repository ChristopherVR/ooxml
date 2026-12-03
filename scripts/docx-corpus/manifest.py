"""Select the public Word corpus and verify pinned Office fixture downloads."""

import argparse
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
import hashlib
import json
from pathlib import Path
import re
import sys
from tempfile import NamedTemporaryFile
from urllib.request import HTTPRedirectHandler, Request, build_opener
from zipfile import BadZipFile, ZipFile
from io import BytesIO

import libreoffice

DATASET = "superdoc-dev/docx-corpus"
REVISION = "86593bcc2041f2a134258574d7f368bedc694a02"
PARQUET_SHA = "4b01438bc3c56d1a7d652875fbc9782ca6b88a9b302be302d694fd814ac87b12"
SEED = "ooxml-word-pdf-1"
HOST = "https://docxcorp.us"
MAX_BYTES = 32 * 1024 * 1024
DEFAULT_MANIFEST = Path(__file__).with_name("sample.json")
ID = re.compile(r"[a-f0-9]{64}")
MAIN_PARTS = {"docx": "word/document.xml", "pptx": "ppt/presentation.xml"}


def docs(manifest):
    return read_manifest(manifest)["documents"]


def read_manifest(manifest):
    sample = json.loads(manifest.read_text(encoding="utf-8"))
    extension = sample.get("format", "docx")
    if extension not in MAIN_PARTS:
        raise ValueError("Unsupported corpus format.")
    rows = sample["documents"]
    ids = [row["id"] for row in rows]
    if not ids or len(set(ids)) != len(ids) or any(not ID.fullmatch(id_) for id_ in ids):
        raise ValueError("The manifest needs distinct SHA-256 document IDs.")
    if any("sha256" in row and not ID.fullmatch(row["sha256"]) for row in rows):
        raise ValueError("The manifest contains an invalid download SHA-256.")
    for row in rows:
        if "expectedLoadError" in row and not (
            isinstance(row["expectedLoadError"], str) and row["expectedLoadError"].strip()
        ):
            raise ValueError("An expected load error must be a nonempty message.")
        if row.get("source", "superdoc") != "superdoc":
            document_url(sample, row)
    return sample


def document_url(sample, row):
    extension = sample.get("format", "docx")
    if row.get("source", "superdoc") == "superdoc":
        if extension != "docx":
            raise ValueError("SuperDoc fixtures require a DOCX manifest.")
        return f'{HOST}/documents/{row["id"]}.docx'
    if Path(row.get("path", "")).suffix.lower() != f".{extension}":
        raise ValueError("LibreOffice fixture extension does not match the manifest format.")
    return libreoffice.document_url(sample.get("libreOffice", {}), row)


def write_manifest(path, sample):
    path.write_text(json.dumps(sample, ensure_ascii=False, indent="\t") + "\n", encoding="utf-8", newline="\n")


def rank(value):
    return hashlib.sha256(f"{SEED}:{value}".encode()).digest()


def select(parquet, count):
    from pyarrow.parquet import ParquetFile

    with parquet.open("rb") as data:
        if hashlib.file_digest(data, "sha256").hexdigest() != PARQUET_SHA:
            raise ValueError("Parquet digest differs from the pinned dataset revision.")
    groups = defaultdict(list)
    seen = set()
    for batch in ParquetFile(parquet).iter_batches(
        columns=["id", "type", "language", "word_count", "confidence"]
    ):
        for row in batch.to_pylist():
            id_ = row["id"]
            lang, kind = row["language"], row["type"]
            if not ID.fullmatch(id_) or id_ in seen or not lang or not kind:
                continue
            if not 100 <= row["word_count"] <= 20_000 or row["confidence"] < 0.65:
                continue
            seen.add(id_)
            groups[(lang, kind)].append({"id": id_, "language": lang, "type": kind})
    for rows in groups.values():
        rows.sort(key=lambda row: rank(row["id"]), reverse=True)
    buckets = [groups[key] for key in sorted(groups, key=lambda key: rank("/".join(key)))]
    sample = []
    while buckets and len(sample) < count:
        for bucket in buckets:
            if len(sample) == count:
                break
            sample.append(bucket.pop())
        buckets = [bucket for bucket in buckets if bucket]
    if len(sample) != count:
        raise ValueError("The dataset does not have enough eligible documents.")
    return {"dataset": DATASET, "revision": REVISION, "seed": SEED, "documents": sample}


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def download_package(url, extension):
    request = Request(url, headers={"User-Agent": "ooxml-office-corpus"})
    with build_opener(NoRedirect()).open(request, timeout=20) as response:
        data = response.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise ValueError("Download exceeded 32 MiB.")
    with ZipFile(BytesIO(data)) as package:
        if not {"[Content_Types].xml", MAIN_PARTS[extension]} <= set(package.namelist()):
            raise ValueError(f"The download is missing the {extension.upper()} package parts.")
    return data


def fetch(directory, row, url, pin, extension):
    id_ = row["id"]
    expected = row.get("sha256")
    if not expected and not pin:
        raise ValueError("This document has no pinned download SHA-256.")
    path = directory / f"{id_}.{extension}"
    if path.exists():
        with path.open("rb") as data:
            actual = hashlib.file_digest(data, "sha256").hexdigest()
        if expected == actual:
            return actual
        raise ValueError("Cached file has the wrong SHA-256.")
    data = download_package(url, extension)
    actual = hashlib.sha256(data).hexdigest()
    if expected and expected != actual:
        raise ValueError("Download has the wrong SHA-256.")
    with NamedTemporaryFile(dir=directory, suffix=".part", delete=False) as stream:
        temporary = Path(stream.name)
        try:
            stream.write(data)
            stream.close()
            temporary.replace(path)
        finally:
            stream.close()
            temporary.unlink(missing_ok=True)
    return actual


def fetch_sample(manifest, directory, limit, pin=False):
    sample = read_manifest(manifest)
    extension = sample.get("format", "docx")
    directory.mkdir(parents=True, exist_ok=True)
    rows = sample["documents"][:limit]

    def work(row):
        try:
            row["sha256"] = fetch(directory, row, document_url(sample, row), pin, extension)
            return True
        except (OSError, ValueError, BadZipFile) as error:
            print(f'{row.get("path", row["id"])}: {error}', file=sys.stderr)
            return False

    with ThreadPoolExecutor(max_workers=4) as pool:
        passed = sum(pool.map(work, rows))
    if pin:
        write_manifest(manifest, sample)
    print(f"Verified {passed}/{len(rows)} corpus documents.")
    return int(passed != len(rows))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    actions = parser.add_subparsers(dest="action", required=True)
    selection = actions.add_parser("select")
    selection.add_argument("parquet", type=Path)
    selection.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST)
    selection.add_argument("--count", type=int, default=240)
    fixtures = actions.add_parser("add-libreoffice")
    fixtures.add_argument("--manifest", type=Path, required=True)
    fixtures.add_argument("--count-per-collection", type=int, default=48)
    regressions = actions.add_parser("select-writer-regressions")
    regressions.add_argument("--manifest", type=Path, required=True)
    download = actions.add_parser("fetch")
    download.add_argument("directory", type=Path)
    download.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST)
    download.add_argument("--limit", type=int)
    download.add_argument("--pin", action="store_true", help="Record digests for a new sample.")
    args = parser.parse_args()
    if args.action == "select":
        if args.count < 1:
            parser.error("The sample count must be positive.")
        sample = select(args.parquet, args.count)
        write_manifest(args.manifest, sample)
        return 0
    if args.action == "add-libreoffice":
        sample = read_manifest(args.manifest)
        if "libreOffice" in sample:
            parser.error("Start with a SuperDoc-only manifest.")
        source, rows = libreoffice.select(build_opener(NoRedirect()), args.count_per_collection)
        superdoc = sample.pop("documents")
        write_manifest(args.manifest, sample | {"libreOffice": source, "documents": superdoc + rows})
        return 0
    if args.action == "select-writer-regressions":
        excluded_ids = {row["id"] for row in docs(DEFAULT_MANIFEST)}
        source, rows = libreoffice.select_regressions(build_opener(NoRedirect()), excluded_ids)
        write_manifest(args.manifest, {"libreOffice": source, "documents": rows})
        return 0
    if args.limit is not None and args.limit < 1:
        parser.error("The download limit must be positive.")
    return fetch_sample(args.manifest, args.directory, args.limit, args.pin)


if __name__ == "__main__":
    sys.exit(main())
