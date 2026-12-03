"""Locate pinned LibreOffice QA fixtures and sample the Writer collections."""

import hashlib
import json
from pathlib import PurePosixPath
import re
from urllib.parse import quote
from urllib.request import Request

REPOSITORY = "LibreOffice/core"
REVISION = "8d2c7f9d472e7445b58f10df5fb1a365ebbb5573"
SEED = "ooxml-word-pdf-libreoffice-1"
REGRESSION_SEED = "ooxml-writer-regressions-1"
ROOT = "sw/qa/extras"
IMPRESS_DIRECTORY = "sd/qa/unit/data/pptx"
RAW = f"https://raw.githubusercontent.com/{REPOSITORY}"
API = f"https://api.github.com/repos/{REPOSITORY}"
COLLECTIONS = {
    "layout": ("tdf139336_ColumnsWithFootnoteDoNotOccupyEntirePage.docx", "testAreaChartNumberFormat.docx"),
    "ooxmlimport": ("floating-table-section-columns.docx", "tdf87533_bidi.docx", "unbalanced-columns-compat.docx"),
    "ooxmlexport": ("128197_compat14.docx", "EmbeddedExcelChart.docx", "math-matrix.docx", "rtl-gutter.docx", "smartart.docx"),
}
REGRESSION_COUNTS = {
    "layout": 24, "ooxmlimport": 20, "ooxmlexport": 24, "uiwriter": 16,
    "ww8export": 8, "globalfilter": 3, "cjk": 1,
}
# Writer's testMathMalformedXml explicitly expects this package to fail to open.
NEGATIVE_FIXTURES = {f"{ROOT}/ooxmlimport/data/math-malformed_xml.docx"}


def source_id(path):
    return hashlib.sha256(f"{REPOSITORY}:{path}".encode()).hexdigest()


def document_url(source, row):
    revision = source.get("revision", "")
    path = row.get("path", "")
    file = PurePosixPath(path)
    parts = file.parts
    collection = row["source"].removeprefix("libreoffice-")
    extension = file.suffix.lower().removeprefix(".")
    directory = IMPRESS_DIRECTORY if extension == "pptx" else None
    if extension == "docx" and collection in REGRESSION_COUNTS:
        directory = f"{ROOT}/{collection}/data"
    if (
        source.get("repository") != REPOSITORY or not re.fullmatch(r"[a-f0-9]{40}", revision)
        or not directory or file.parent.as_posix() != directory
        or row["source"] != f"libreoffice-{(collection if extension == 'docx' else extension)}"
        or file.as_posix() != path or "\\" in path or ".." in parts
        or row["id"] != source_id(path)
    ):
        raise ValueError("Invalid pinned LibreOffice fixture provenance.")
    return f"{RAW}/{revision}/{quote(path, safe='/')}"


def api_json(opener, path):
    request = Request(f"{API}/{path}", headers={"User-Agent": "ooxml-docx-corpus"})
    with opener.open(request, timeout=20) as response:
        return json.load(response)


def select(opener, count):
    return select_fixtures(opener, dict.fromkeys(COLLECTIONS, count), COLLECTIONS, SEED, set())


def select_regressions(opener, excluded_ids):
    excluded_ids = excluded_ids | {source_id(path) for path in NEGATIVE_FIXTURES}
    return select_fixtures(opener, REGRESSION_COUNTS, {}, REGRESSION_SEED, excluded_ids)


def select_fixtures(opener, counts, required, seed, excluded_ids):
    documents = []
    for collection, count in counts.items():
        anchors = required.get(collection, ())
        parent = f"{ROOT}/{collection}"
        siblings = api_json(opener, f"contents/{parent}?ref={REVISION}")
        tree_id = next(item["sha"] for item in siblings if item["name"] == "data")
        tree = api_json(opener, f"git/trees/{tree_id}")
        if tree["truncated"]:
            raise ValueError(f"Incomplete LibreOffice tree for {collection}.")
        paths = {
            item["path"] for item in tree["tree"]
            if item["mode"] == "100644" and item["path"].lower().endswith(".docx")
            and source_id(f'{parent}/data/{item["path"]}') not in excluded_ids
        }
        if count < len(anchors) or len(paths) < count or not set(anchors) <= paths:
            raise ValueError(f"Cannot sample {count} fixtures from {collection}.")
        ranked = sorted(paths - set(anchors), key=lambda name: hashlib.sha256(
            f"{seed}:{collection}:{name}".encode()
        ).digest())
        for name in [*anchors, *ranked[:count - len(anchors)]]:
            path = f"{parent}/data/{name}"
            row = {"id": source_id(path), "source": f"libreoffice-{collection}", "path": path}
            if match := re.match(r"tdf(\d+)", name, re.IGNORECASE):
                row["bug"] = int(match[1])
            documents.append(row)
    return {"repository": REPOSITORY, "revision": REVISION, "seed": seed}, documents
