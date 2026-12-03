"""Explain exact PDF text mismatches while preserving the original strict measurements."""

from collections import Counter

from pdf_metrics import line_words


def normalized_circle_lines(span_lines):
    lines = []
    for spans in span_lines:
        words = tuple(line_words(spans))
        if words == ("\u26ab",):
            words = ("\u25cf",)
        elif words == ("\uf06c",) and any(
            span["text"].strip() == "\uf06c"
            and span["font"].split("+")[-1].lower() in {
                "wingdings", "wingdings-regular", "opensymbol", "opensymbol-regular",
            }
            for span in spans
        ):
            words = ("\u25cf",)
        if words:
            lines.append(words)
    return lines


def reflowed_words(lines):
    words = []
    for line in lines:
        first, *rest = line
        if words and words[-1].endswith("-") and words[-1][:-1].isalpha() and first.isalpha():
            words[-1] += first
        else:
            words.append(first)
        words.extend(rest)
    return words


def explain_text_difference(reference, candidate):
    left = normalized_circle_lines(reference)
    right = normalized_circle_lines(candidate)
    if left == right:
        return "circleMarkerEncoding"
    if Counter(left) == Counter(right):
        return "lineOrder"
    if [word for line in left for word in line] == [word for line in right for word in line]:
        return "lineWrapping"
    if reflowed_words(left) == reflowed_words(right):
        return "hyphenatedLineWrapping"
    return "content"
