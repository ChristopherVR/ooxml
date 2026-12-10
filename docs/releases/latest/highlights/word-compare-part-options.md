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
A part you turn off keeps the revised content and is listed in `notCompared`.

The comparison also handles what used to be left out: text moved within or between paragraphs
and moves that were reformatted are recorded as moves, documents with different numbers of
sections pair their sections by their breaks, a footnote reference without a note compares with
an empty note, a deleted picture, text box, group or WordArt stays in the result as a deletion,
and the comments of both documents are kept with their replies and formatting, as Word does.

Learn more: [Comparing documents](../../../docx/dev/compare.md)
