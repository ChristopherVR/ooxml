---
title: Choose what Word's Compare looks at
product: word
date: 2026-12-10
---

`compareDocuments` now takes the same per-part choices as Word's Compare Documents dialog:
`compareHeaders`, `compareFootnotes`, `compareTextBoxes`, `compareComments`, `compareMoves` and
`compareFormatting`, all on by default as in Word. Headers and footers, footnotes and endnotes,
text boxes, comments, moved paragraphs and paragraph, table and section formatting are compared
and recorded as tracked changes that accept to the revised document and reject to the original.
A part you turn off keeps the revised content and is listed in `notCompared`, and `moves` is now
listed only when moved text was left as a deletion and an insertion.

Learn more: [Comparing documents](../../../docx/dev/compare.md)
