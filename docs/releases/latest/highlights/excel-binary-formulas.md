---
title: Save simple formula edits in Excel Binary Workbook copies
product: excel
date: 2026-12-13
---

File > Save As can now keep simple formula edits in an `.xlsb` copy. For example,
you can change `=SUM(B2:B8)` to `=SUM(B2:B9)` when the result has been calculated.
References to another worksheet can reuse the file's existing sheet links.
Recalculate the copy in Excel to rebuild the calculation chain.

The writer refuses unsupported changes such as editing a shared or array formula.
Keep the original file while native compatibility checks are pending.
