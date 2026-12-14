---
title: Use worksheet functions and edit Word text in VBA
product: vba
date: 2026-12-15
---

Excel macros can call `WorksheetFunction.Sum`, `Average` and eleven other functions
on cells and arrays. They can also respond to worksheet and workbook change events
from macro edits. With the current interpreter release these handlers run after the
calling procedure succeeds.

Word macros can type text, insert paragraphs and move the selection. Applications
embedding the macro runner can supply modeless forms or run selected VBA-compatible
Basic modules against Calc, Writer and Impress document objects.

When saving an ODS copy, applications can explicitly select existing plaintext
Basic modules to keep. The default export continues to omit scripts.

See [macro host support and limitations](../../../shared/vba.md).
