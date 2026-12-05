---
title: Rich text and header pictures in Excel PDF export
product: excel
date: 2026-12-05
---

The headless Excel PDF export (`ooxml-core/xlsx/pdf-export`) now prints rich-text cells run by
run: each keeps its font, size, bold, italic, underline, strikethrough and colour, superscripts
and subscripts print smaller and raised or lowered as in Excel, and wrapped cells break their
lines across runs. Header and footer pictures (`&G`) print in their section at the size Excel
prints them, and header text uses the workbook's Normal font. The sizes and offsets were
measured from PDFs Excel itself exports.

A run with its own formatting no longer inherits the cell's underline or theme font, so the
grid shows such cells as Excel does as well.

Learn more: [PDF export](../../../shared/pdf-export.md#excel-options)
