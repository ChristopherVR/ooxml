"""Compare Word reference PDFs with this checkout and optionally gate regressions."""

import argparse
import hashlib
import json
from pathlib import Path
from shutil import which
import subprocess
import sys
import unicodedata

import fitz
from PIL import Image, ImageChops, ImageFilter
from PIL import __version__ as pillow_version

from manifest import DEFAULT_MANIFEST, docs

HERE = Path(__file__).resolve().parent
DPI = 96
PIXEL_TOLERANCE = 24


def text_lines(page):
    return [
        unicodedata.normalize("NFC", "".join(span["text"] for span in line["spans"])).split()
        for block in page.get_text("dict", sort=True, flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES)["blocks"]
        if block["type"] == 0
        for line in block["lines"]
    ]


def image(page):
    if page.rect.width * page.rect.height * (DPI / 72) ** 2 > 20_000_000:
        raise ValueError("A page exceeds the pixel comparison budget.")
    raster = page.get_pixmap(dpi=DPI, colorspace=fitz.csRGB)
    return Image.frombytes("RGB", (raster.width, raster.height), raster.samples)


def different_pixels(left, right):
    size = (max(left.width, right.width), max(left.height, right.height))
    if left.size != right.size:
        expanded = []
        for page in (left, right):
            canvas = Image.new("RGB", size, "white")
            canvas.paste(page, (0, 0))
            expanded.append(canvas)
        left, right = expanded
    mask = Image.new("L", size)
    for reference, candidate in zip(left.split(), right.split()):
        for source, target in ((reference, candidate), (candidate, reference)):
            below = ImageChops.subtract(target.filter(ImageFilter.MinFilter(3)), source)
            above = ImageChops.subtract(source, target.filter(ImageFilter.MaxFilter(3)))
            mask = ImageChops.lighter(mask, ImageChops.lighter(below, above))
    return (size[0] * size[1] - sum(mask.histogram()[: PIXEL_TOLERANCE + 1]), size[0] * size[1])


def compare(reference, candidate):
    with fitz.open(reference) as word, fitz.open(candidate) as ours:
        if not word.page_count or not ours.page_count:
            raise ValueError("The reference or candidate has no pages.")
        pages = []
        for word_page, ours_page in zip(word, ours):
            same_size = (
                abs(word_page.rect.width - ours_page.rect.width) <= 0.1
                and abs(word_page.rect.height - ours_page.rect.height) <= 0.1
            )
            changed, pixels = different_pixels(image(word_page), image(ours_page))
            pages.append({
                "sameSize": same_size,
                "sameLines": text_lines(word_page) == text_lines(ours_page),
                "differentPixels": changed,
                "pixels": pixels,
                "pixelDifference": round(changed / pixels, 6),
            })
        same_count = word.page_count == ours.page_count
        return {
            "wordPages": word.page_count,
            "outputPages": ours.page_count,
            "samePageCount": same_count,
            "sameLines": same_count and all(page["sameLines"] for page in pages),
            "pixelDifference": round(sum(page["differentPixels"] for page in pages) / sum(page["pixels"] for page in pages), 6),
            "pages": pages,
        }


def regressions(previous, current, tolerance):
    changes = []
    for id_, old in previous.items():
        if "error" in old:
            continue
        new = current.get(id_)
        if not new or "error" in new:
            changes.append({"id": id_, "reason": "A previously compared document is missing."})
            continue
        if new["referenceSha256"] != old["referenceSha256"]:
            changes.append({"id": id_, "reason": "The Word reference changed."})
            continue
        if abs(new["wordPages"] - new["outputPages"]) > abs(old["wordPages"] - old["outputPages"]):
            changes.append({"id": id_, "reason": "Page count moved farther from Word."})
        if "viewerPages" in old and abs(new["wordPages"] - new["viewerPages"]) > abs(old["wordPages"] - old["viewerPages"]):
            changes.append({"id": id_, "reason": "The viewer page count moved farther from Word."})
        for number, (before, after) in enumerate(zip(old["pages"], new["pages"]), 1):
            if before["sameSize"] and not after["sameSize"]:
                changes.append({"id": id_, "page": number, "reason": "Page size differs from Word."})
            if before["sameLines"] and not after["sameLines"]:
                changes.append({"id": id_, "page": number, "reason": "Text no longer matches line by line."})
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


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("references", type=Path)
    p.add_argument("output", type=Path)
    p.add_argument("report", type=Path)
    p.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST)
    p.add_argument("--documents", type=Path, help="Render candidates from this DOCX cache.")
    p.add_argument("--fonts", type=Path, help="Manifest of TTF files for candidate exports.")
    p.add_argument("--viewer-layout", action="store_true", help="Compare PDFs and Print Layout page counts from the browser pass.")
    p.add_argument("--baseline", type=Path)
    p.add_argument("--pixel-regression", type=float, default=0.001)
    p.add_argument("--timeout", type=int, default=120)
    p.add_argument("--limit", type=int)
    args = p.parse_args()
    if args.limit is not None and args.limit < 1 or args.timeout < 1 or not 0 <= args.pixel_regression <= 1:
        p.error("Invalid document limit, timeout, or pixel tolerance.")
    if args.viewer_layout and (args.documents or args.fonts):
        p.error("The browser pass supplies the candidate PDFs and uses the fonts installed in the browser environment.")
    revision = subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=HERE, text=True).strip()
    fingerprint = hashlib.sha256(args.manifest.read_bytes()).hexdigest()
    profile = {"dpi": DPI, "pixelTolerance": PIXEL_TOLERANCE, "renderer": fitz.VersionBind, "pillow": pillow_version, "fontsSha256": font_digest(args.fonts)}
    if args.viewer_layout:
        profile["candidateSource"] = "viewer"
    prior = json.loads(args.baseline.read_text(encoding="utf-8")) if args.baseline else None
    if prior and (prior["manifestSha256"] != fingerprint or prior["comparison"] != profile):
        p.error("The baseline uses a different corpus manifest or comparison profile.")
    args.output.mkdir(parents=True, exist_ok=True)
    bun = which("bun")
    if args.documents and not bun:
        p.error("Bun is required to render the candidate PDFs.")
    results = {}
    for entry in docs(args.manifest)[:args.limit]:
        id_ = entry["id"]
        reference = args.references / f"{id_}.pdf"
        candidate = args.output / f"{id_}.pdf"
        try:
            if not reference.is_file():
                raise FileNotFoundError("The Word reference is missing.")
            if args.documents:
                subprocess.run(
                    [bun, str(HERE / "render.ts"), str(args.documents / f"{id_}.docx"),
                     str(candidate), entry["sha256"], *([str(args.fonts)] if args.fonts else [])],
                    check=True, timeout=args.timeout, capture_output=True,
                )
            result = compare(reference, candidate) | {"referenceSha256": digest_file(reference)}
            if args.viewer_layout:
                pages = json.loads(candidate.with_suffix(".json").read_text(encoding="utf-8"))["pages"]
                if type(pages) is not int or pages < 1:
                    raise ValueError("The viewer recorded an invalid Print Layout page count.")
                result.update(viewerPages=pages, sameViewerPageCount=pages == result["wordPages"])
            results[id_] = result
        except (OSError, RuntimeError, ValueError, KeyError, subprocess.SubprocessError) as error:
            results[id_] = {"error": str(error)}
            print(f"{id_}: {error}", file=sys.stderr)
    successes = [entry for entry in results.values() if "error" not in entry]
    changes = regressions(prior["results"], results, args.pixel_regression) if prior else []
    report = {
        "revision": revision,
        "manifestSha256": fingerprint,
        "comparison": profile,
        "total": len(results),
        "compared": len(successes),
        "samePageCount": sum(entry["samePageCount"] for entry in successes),
        "sameLines": sum(entry["sameLines"] for entry in successes),
        "meanPixelDifference": round(sum(entry["pixelDifference"] for entry in successes) / len(successes), 6) if successes else None,
        "regressions": changes,
        "results": results,
    }
    if args.viewer_layout:
        report["sameViewerPageCount"] = sum(entry["sameViewerPageCount"] for entry in successes)
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    print(f'Compared {report["compared"]}/{report["total"]} documents. '
          f'{report["samePageCount"]} match Word\'s page count. '
          f'{report["sameLines"]} match line by line. {len(changes)} regressions.')
    if args.viewer_layout:
        print(f'{report["sameViewerPageCount"]} match Word\'s page count on screen.')
    return int(len(successes) != len(results) or bool(changes))


if __name__ == "__main__":
    sys.exit(main())
