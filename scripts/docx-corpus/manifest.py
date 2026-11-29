"""Select a reproducible sample of the public DOCX corpus and verify fetched files."""

import argparse
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
import hashlib
import json
from pathlib import Path
import re
import sys
from urllib.request import HTTPRedirectHandler, Request, build_opener
from zipfile import BadZipFile, ZipFile
from io import BytesIO

DATASET = "superdoc-dev/docx-corpus"
REVISION = "86593bcc2041f2a134258574d7f368bedc694a02"
PARQUET_SHA = "4b01438bc3c56d1a7d652875fbc9782ca6b88a9b302be302d694fd814ac87b12"
SEED = "ooxml-word-pdf-1"
HOST = "https://docxcorp.us"
MAX_BYTES = 32 * 1024 * 1024
DEFAULT_MANIFEST = Path(__file__).with_name("sample.json")
ID = re.compile(r"[a-f0-9]{64}")


def docs(manifest):
    rows = json.loads(manifest.read_text(encoding="utf-8"))["documents"]
    ids = [row["id"] for row in rows]
    if not ids or len(set(ids)) != len(ids) or any(not ID.fullmatch(id_) for id_ in ids):
        raise ValueError("The manifest needs distinct SHA-256 document IDs.")
    if any("sha256" in row and not ID.fullmatch(row["sha256"]) for row in rows):
        raise ValueError("The manifest contains an invalid download SHA-256.")
    return rows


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


def download_docx(id_):
    request = Request(f"{HOST}/documents/{id_}.docx", headers={"User-Agent": "ooxml-docx-corpus"})
    with build_opener(NoRedirect()).open(request, timeout=20) as response:
        data = response.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise ValueError("Download exceeded 32 MiB.")
    with ZipFile(BytesIO(data)) as docx:
        if "[Content_Types].xml" not in docx.namelist() or "word/document.xml" not in docx.namelist():
            raise ValueError("The download is missing the Word package parts.")
    return data


def fetch(directory, row, pin):
    id_ = row["id"]
    expected = row.get("sha256")
    if not expected and not pin:
        raise ValueError("This document has no pinned download SHA-256.")
    path = directory / f"{id_}.docx"
    if path.exists():
        with path.open("rb") as data:
            actual = hashlib.file_digest(data, "sha256").hexdigest()
        if expected == actual:
            return actual
        raise ValueError("Cached file has the wrong SHA-256.")
    data = download_docx(id_)
    actual = hashlib.sha256(data).hexdigest()
    if expected and expected != actual:
        raise ValueError("Download has the wrong SHA-256.")
    temporary = path.with_suffix(".part")
    temporary.write_bytes(data)
    temporary.replace(path)
    return actual


def fetch_sample(manifest, directory, limit, pin=False):
    directory.mkdir(parents=True, exist_ok=True)
    rows = docs(manifest)[:limit]

    def work(row):
        try:
            row["sha256"] = fetch(directory, row, pin)
            return True
        except (OSError, ValueError, BadZipFile) as error:
            print(f'{row["id"]}: {error}', file=sys.stderr)
            return False

    with ThreadPoolExecutor(max_workers=4) as pool:
        passed = sum(pool.map(work, rows))
    if pin:
        sample = json.loads(manifest.read_text(encoding="utf-8"))
        pinned = {row["id"]: row["sha256"] for row in rows if "sha256" in row}
        for row in sample["documents"]:
            if row["id"] in pinned:
                row["sha256"] = pinned[row["id"]]
        manifest.write_text(json.dumps(sample, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Verified {passed}/{len(rows)} corpus documents.")
    return int(passed != len(rows))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    actions = parser.add_subparsers(dest="action", required=True)
    selection = actions.add_parser("select")
    selection.add_argument("parquet", type=Path)
    selection.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST)
    selection.add_argument("--count", type=int, default=240)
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
        args.manifest.write_text(json.dumps(sample, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        return 0
    if args.limit is not None and args.limit < 1:
        parser.error("The download limit must be positive.")
    return fetch_sample(args.manifest, args.directory, args.limit, args.pin)


if __name__ == "__main__":
    sys.exit(main())
