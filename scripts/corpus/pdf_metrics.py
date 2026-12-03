"""Compute page, text and tolerant raster differences for the Office PDF corpora."""

from itertools import zip_longest
import unicodedata

import fitz
from PIL import Image, ImageChops, ImageFilter

DPI = 96
PIXEL_TOLERANCE = 24
MAX_RASTER_PIXELS = 20_000_000


def text_line_spans(page):
    return (
        line["spans"]
        for block in page.get_text("dict", sort=True, flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES)["blocks"]
        if block["type"] == 0
        for line in block["lines"]
    )


def line_words(spans):
    return unicodedata.normalize("NFC", "".join(span["text"] for span in spans)).split()


def text_lines(span_lines):
    lines = map(line_words, span_lines)
    return [words for words in lines if words]


def image(page):
    if page.rect.width * page.rect.height * (DPI / 72) ** 2 > MAX_RASTER_PIXELS:
        raise ValueError("A page exceeds the pixel comparison budget.")
    raster = page.get_pixmap(dpi=DPI, colorspace=fitz.csRGB)
    return Image.frombytes("RGB", (raster.width, raster.height), raster.samples)


def exact_pixels(left, right):
    """Count changed RGB pixels and pixels present in only one raster."""
    width = min(left.width, right.width)
    height = min(left.height, right.height)
    pixels = left.width * left.height + right.width * right.height - width * height
    if left.size != right.size:
        rect = (0, 0, width, height)
        left, right = left.crop(rect), right.crop(rect)
    red, green, blue = ImageChops.difference(left, right).split()
    matches = ImageChops.lighter(ImageChops.lighter(red, green), blue).histogram()[0]
    return pixels - matches, pixels


def different_pixels(left, right, *, exact=False):
    size = (max(left.width, right.width), max(left.height, right.height))
    if size[0] * size[1] > MAX_RASTER_PIXELS:
        raise ValueError("A comparison canvas exceeds the pixel comparison budget.")
    if left.size != right.size:
        expanded = []
        for page in (left, right):
            canvas = Image.new("RGB", size, "white")
            canvas.paste(page, (0, 0))
            expanded.append(canvas)
        left, right = expanded
    if exact:
        red, green, blue = ImageChops.difference(left, right).split()
        mask = ImageChops.lighter(ImageChops.lighter(red, green), blue)
        pixels = size[0] * size[1]
        return pixels - mask.histogram()[0], pixels
    mask = Image.new("L", size)
    for reference, candidate in zip(left.split(), right.split()):
        for source, target in ((reference, candidate), (candidate, reference)):
            below = ImageChops.subtract(target.filter(ImageFilter.MinFilter(3)), source)
            above = ImageChops.subtract(source, target.filter(ImageFilter.MaxFilter(3)))
            mask = ImageChops.lighter(mask, ImageChops.lighter(below, above))
    return (size[0] * size[1] - sum(mask.histogram()[: PIXEL_TOLERANCE + 1]), size[0] * size[1])


def compare_pdfs(reference, candidate, *, max_pages=None, allow_empty=False, explain_text=None,
                 exact=False, count_exact=False):
    with fitz.open(reference) as reference_pdf, fitz.open(candidate) as candidate_pdf:
        if (not reference_pdf.is_pdf or not candidate_pdf.is_pdf
                or (not allow_empty and (not reference_pdf.page_count or not candidate_pdf.page_count))):
            raise ValueError("The reference and candidate must be PDFs with pages.")
        if max_pages is not None and max(reference_pdf.page_count, candidate_pdf.page_count) > max_pages:
            raise ValueError(f"A PDF exceeds the {max_pages}-page comparison budget.")
        pages = []
        for reference_page, candidate_page in zip(reference_pdf, candidate_pdf):
            size_tolerance = 0 if exact else 0.1
            same_size = (
                abs(reference_page.rect.width - candidate_page.rect.width) <= size_tolerance
                and abs(reference_page.rect.height - candidate_page.rect.height) <= size_tolerance
            )
            reference_raster, candidate_raster = image(reference_page), image(candidate_page)
            changed, pixels = different_pixels(reference_raster, candidate_raster, exact=exact)
            reference_spans = list(text_line_spans(reference_page))
            candidate_spans = list(text_line_spans(candidate_page))
            reference_lines = text_lines(reference_spans)
            output_lines = text_lines(candidate_spans)
            different_lines = sum(left != right for left, right in zip_longest(reference_lines, output_lines))
            measures = {
                "sameSize": same_size,
                "sameLines": different_lines == 0,
                "differentLines": different_lines,
                "differentPixels": changed,
                "pixels": pixels,
                "pixelDifference": round(changed / pixels, 6),
            }
            if count_exact:
                exact_changed, exact_total = exact_pixels(reference_raster, candidate_raster)
                measures.update(exactDifferentPixels=exact_changed, exactPixels=exact_total)
            if different_lines and explain_text:
                measures["textDifference"] = explain_text(reference_spans, candidate_spans)
            pages.append(measures)
        same_count = reference_pdf.page_count == candidate_pdf.page_count
        return {
            "referencePages": reference_pdf.page_count,
            "outputPages": candidate_pdf.page_count,
            "samePageCount": same_count,
            "sameLines": same_count and all(page["sameLines"] for page in pages),
            "pixelDifference": round(sum(page["differentPixels"] for page in pages) / sum(page["pixels"] for page in pages), 6) if pages else None,
            "pages": pages,
        }
