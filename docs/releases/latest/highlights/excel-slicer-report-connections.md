---
title: One slicer for several PivotTables in Excel workbooks
product: excel
date: 2026-12-06
---

A slicer can now filter several PivotTables built on the same data. Select a slicer and choose
Slicer > Report Connections to pick the PivotTables it filters: every connected PivotTable shows
the slicer's selection, a newly connected one takes it, and a disconnected one shows all its items
again, as in Excel. Workbooks saved by Excel with such slicers, which used to open read-only, can
now be refreshed and edited.

PivotTables that combine a calculated field with number or date groups, and PivotTables whose
report filter is a grouped field, are also editable now, and number groups use Excel's labels
when the last group is not a whole step (`30-39` and `>40` for 0 to 39 by 10).
