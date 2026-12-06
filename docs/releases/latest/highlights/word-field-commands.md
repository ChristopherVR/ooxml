---
title: Update, show and lock fields in Word
product: word
date: 2026-12-06
---

Fields in Word documents now behave as they do in Word. A field keeps the result it was saved
with until you update it: press F9 on the selection (or Ctrl+A, then F9 for the whole document),
or right-click it and choose Update Field. Updating recalculates dates and times, page numbers,
cross-references, document properties, word and character counts (NUMWORDS, NUMCHARS),
SECTION, EDITTIME, FILENAME, IF, COMPARE and QUOTE fields, and formulas, including table formulas
such as `=SUM(ABOVE)` with their number pictures and formulas over bookmarks. Turn on File >
Options > Display > Update fields before printing to update them before printing and PDF export. The new result is saved with the
document. Page numbers in the body (PAGE, NUMPAGES, SECTIONPAGES) now follow the pagination in
Print Layout and PDF export, as they already did in headers and footers.

Shift+F9 shows the code of the selected field and Alt+F9 shows the codes of every field, both on
the editing surface and on the Print Layout pages. Ctrl+F11 locks a field so updates leave it
alone, Ctrl+Shift+F11 unlocks it, and Ctrl+Shift+F9 turns it into plain text. Hyperlinks written
as fields, as in tables of contents and cross-references, are now real links: Ctrl+click follows
them, and Edit Link and Remove Link work on them. Insert > Quick Parts > Field lists the fields
the editor computes, shows their codes for you to complete, and shows the result as soon as the
field is inserted.

The load notice now names only the fields an update cannot recalculate, such as INCLUDETEXT or
DOCVARIABLE.
