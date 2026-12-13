---
title: R1C1 reference style in Excel
product: excel
date: 2026-12-07
---

Turn on **R1C1 reference style** under **File > Options > Formulas** to see numbered
columns and edit formulas using row and column numbers. Use `R2C3` to refer to cell
C2 or `RC[-1]` to refer to the cell immediately to the left. The Name Box and Go To
also accept R1C1 addresses.

The formula and range fields of dialogs follow the same style, among them New Name and the Name
Manager, conditional formatting, Data Validation, Page Setup, PivotTables, Goal Seek, Data
Table, Consolidate, Advanced Filter and Create Table. Relative references are read from the
active cell, or from the top left cell of a rule's range.

Save as an Excel workbook to keep the selected style when you reopen it.

![Numbered column headings, the Name Box showing R1C2, and an R1C1 formula in the formula bar](../assets/excel-r1c1-reference-style.webp)
