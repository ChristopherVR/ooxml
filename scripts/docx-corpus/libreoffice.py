"""Select feature fixtures from the three LibreOffice Writer test collections."""

import hashlib
import json
from pathlib import PurePosixPath
import re
from urllib.parse import quote
from urllib.request import Request

REPOSITORY = "LibreOffice/core"
REVISION = "8d2c7f9d472e7445b58f10df5fb1a365ebbb5573"
SEED = "ooxml-word-pdf-libreoffice-1"
ROOT = "sw/qa/extras"
RAW = f"https://raw.githubusercontent.com/{REPOSITORY}"
API = f"https://api.github.com/repos/{REPOSITORY}"
COLLECTIONS = {
    "layout": ("tdf139336_ColumnsWithFootnoteDoNotOccupyEntirePage.docx", "testAreaChartNumberFormat.docx"),
    "ooxmlimport": ("floating-table-section-columns.docx", "tdf87533_bidi.docx", "unbalanced-columns-compat.docx"),
    "ooxmlexport": ("128197_compat14.docx", "EmbeddedExcelChart.docx", "math-matrix.docx", "rtl-gutter.docx", "smartart.docx"),
}
EXPECTED_LOAD_ERRORS = {
    # This fixture uses the ISO Strict WordprocessingML namespace. See docs/parity-checklist.md.
    f"{ROOT}/ooxmlexport/data/tdf116410.docx": "DOCX document.xml has no w:body",
}


def source_id(path):
    return hashlib.sha256(f"{REPOSITORY}:{path}".encode()).hexdigest()


def document_url(source, row):
    revision = source.get("revision", "")
    path = row.get("path", "")
    file = PurePosixPath(path)
    parts = file.parts
    collection = row["source"].removeprefix("libreoffice-")
    if (
        source.get("repository") != REPOSITORY or not re.fullmatch(r"[a-f0-9]{40}", revision)
        or row["source"] != f"libreoffice-{collection}" or collection not in COLLECTIONS
        or len(parts) != 6 or parts[:5] != ("sw", "qa", "extras", collection, "data")
        or file.as_posix() != path or file.suffix.lower() != ".docx" or "\\" in path
        or row["id"] != source_id(path)
    ):
        raise ValueError("Invalid pinned LibreOffice fixture provenance.")
    return f"{RAW}/{revision}/{quote(path, safe='/')}"


def api_json(opener, path):
    request = Request(f"{API}/{path}", headers={"User-Agent": "ooxml-docx-corpus"})
    with opener.open(request, timeout=20) as response:
        return json.load(response)


def select(opener, count):
    documents = []
    for collection, anchors in COLLECTIONS.items():
        parent = f"{ROOT}/{collection}"
        siblings = api_json(opener, f"contents/{parent}?ref={REVISION}")
        tree_id = next(item["sha"] for item in siblings if item["name"] == "data")
        tree = api_json(opener, f"git/trees/{tree_id}")
        if tree["truncated"]:
            raise ValueError(f"Incomplete LibreOffice tree for {collection}.")
        paths = {
            item["path"] for item in tree["tree"]
            if item["mode"] == "100644" and item["path"].lower().endswith(".docx")
        }
        if count < len(anchors) or len(paths) < count or not set(anchors) <= paths:
            raise ValueError(f"Cannot sample {count} fixtures from {collection}.")
        ranked = sorted(paths - set(anchors), key=lambda name: hashlib.sha256(
            f"{SEED}:{collection}:{name}".encode()
        ).digest())
        for name in [*anchors, *ranked[:count - len(anchors)]]:
            path = f"{parent}/data/{name}"
            row = {"id": source_id(path), "source": f"libreoffice-{collection}", "path": path}
            if error := EXPECTED_LOAD_ERRORS.get(path):
                row["expectedLoadError"] = error
            if match := re.match(r"tdf(\d+)", name, re.IGNORECASE):
                row["bug"] = int(match[1])
            documents.append(row)
    return {"repository": REPOSITORY, "revision": REVISION, "seed": SEED}, documents
