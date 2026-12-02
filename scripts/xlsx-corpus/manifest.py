"""Fetch and verify the pinned XLSX fixtures used by the Excel parity corpus."""

import argparse
from concurrent.futures import ThreadPoolExecutor
import hashlib
from io import BytesIO
import json
from pathlib import Path, PurePosixPath
import re
from tempfile import NamedTemporaryFile
from urllib.parse import quote
from urllib.request import HTTPRedirectHandler, build_opener
from zipfile import ZipFile

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
DEFAULT_MANIFEST = HERE / "sample.json"
RAW = "https://raw.githubusercontent.com/LibreOffice/core"
MAX_DOWNLOAD = 10 * 1024 * 1024


def fixture_path(row):
    path = PurePosixPath(row["path"])
    prefix = ("sc", "qa", "unit") if row["source"] == "calc" else ("src", "core", "xlsx", "__fixtures__")
    if (path.parts[:len(prefix)] != prefix or ".." in path.parts or "\\" in row["path"]
            or path.as_posix() != row["path"] or path.suffix != ".xlsx"):
        raise ValueError(f"Invalid fixture path: {row['path']}")
    return path


def read_manifest(path, limit=None):
    sample = json.loads(path.read_text(encoding="utf-8"))
    if sample["version"] != 1 or not re.fullmatch(r"[a-f0-9]{40}", sample["libreOfficeRevision"]):
        raise ValueError("Expected a version 1 manifest and a pinned LibreOffice revision.")
    ids = set()
    paths = set()
    for row in sample["workbooks"]:
        if (row["source"] not in {"calc", "excel"} or not re.fullmatch(r"[a-z0-9][a-z0-9-]{0,78}", row["id"])
                or row["id"] in ids or row["path"] in paths or not row["feature"]
                or not re.fullmatch(r"[a-f0-9]{64}", row["sha256"])):
            raise ValueError(f"Invalid or duplicate fixture: {row}")
        fixture_path(row)
        ids.add(row["id"])
        paths.add(row["path"])
    rows = sample["workbooks"][:limit]
    if not rows or (limit is not None and limit < 1):
        raise ValueError("Select at least one workbook.")
    return sample["libreOfficeRevision"], rows


def digest_file(path):
    with path.open("rb") as data:
        return hashlib.file_digest(data, "sha256").hexdigest()


def checked_path(directory, row):
    path = directory / f"{row['id']}.xlsx"
    if digest_file(path) != row["sha256"]:
        raise ValueError(f"{path.name} differs from the pinned workbook.")
    return path


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, request, fp, code, msg, headers, newurl):
        return None


def upstream_bytes(revision, path):
    url = f"{RAW}/{revision}/{quote(path.as_posix(), safe='/')}"
    with build_opener(NoRedirect).open(url, timeout=30) as response:
        data = response.read(MAX_DOWNLOAD + 1)
    if len(data) > MAX_DOWNLOAD:
        raise ValueError(f"Fixture exceeds the download budget: {path}")
    return data


def fetch(directory, revision, row):
    target = directory / f"{row['id']}.xlsx"
    if target.exists():
        return checked_path(directory, row)
    source = fixture_path(row)
    data = upstream_bytes(revision, source) if row["source"] == "calc" else (ROOT / source).read_bytes()
    if hashlib.sha256(data).hexdigest() != row["sha256"]:
        raise ValueError(f"Source bytes differ from the pinned workbook: {source}")
    with ZipFile(BytesIO(data)) as archive:
        if "[Content_Types].xml" not in archive.namelist():
            raise ValueError(f"Missing XLSX package content types: {source}")
    file = NamedTemporaryFile(dir=directory, delete=False)
    temporary = Path(file.name)
    try:
        with file:
            file.write(data)
        temporary.replace(target)
    finally:
        temporary.unlink(missing_ok=True)
    return target


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("documents", type=Path)
    p.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST)
    p.add_argument("--limit", type=int)
    args = p.parse_args()
    revision, rows = read_manifest(args.manifest, args.limit)
    args.documents.mkdir(parents=True, exist_ok=True)
    with ThreadPoolExecutor(max_workers=6) as workers:
        for path in workers.map(lambda row: fetch(args.documents, revision, row), rows):
            print(path.name)


if __name__ == "__main__":
    main()
