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

The comparison also handles what used to be left out: moves are recorded where Word records
them (within a paragraph, or to the start of another), documents with different numbers of
sections pair their sections by their breaks, a footnote reference without a note compares with
an empty note, and deleted pictures, charts, diagrams, embedded objects, text boxes, groups and
WordArt stay in the result as deletions, with their parts, in the body, headers, footers and
notes. Formatting inside nested tables, a cell that gains or loses a nested table, every table,
row and cell property, hyperlink changes and headers that are unlinked or relinked are tracked
too, and the comments of both documents are kept with their replies, formatting, links and
pictures, as Word does.

Learn more: [Comparing documents](../../../docx/dev/compare.md)
