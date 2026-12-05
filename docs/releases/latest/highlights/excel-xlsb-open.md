---
title: Open Excel Binary Workbooks
product: excel
date: 2026-12-05
---

Excel opens `.xlsb` files. Values, shared and rich text, formulas, styles and number formats,
merged cells, column widths and row heights, names, hyperlinks, notes, hidden sheets and
protection come across, and saving writes an Excel Workbook (`.xlsx`); the original file is not
changed. The reader is downloaded only when a `.xlsb` is opened.

Parts the reader does not load yet (conditional formatting, data validation, tables, charts and
other drawings, pivot tables) are named in a notice when the file opens, and a formula that refers
to a table or another workbook keeps its last calculated value.

Learn more: [File formats](../../../xlsx/features.md)
