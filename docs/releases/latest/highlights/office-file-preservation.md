---
title: Keep macros with the right Office file
product: suite
date: 2026-12-13
---

Saving an Office file now checks more than its filename. For example, when you edit an
Excel add-in, the editor uses the workbook's declared format to keep the add-in extension
and its VBA project together. Conversions that need a separate copy leave the original
file available.

When you edit a document embedded in a presentation, the editor also checks for changes
that would remove a VBA project or invalidate a document signature. If the edit cannot
be applied safely, open the embedded file separately and save a copy.
