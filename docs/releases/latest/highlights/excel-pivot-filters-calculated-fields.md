---
title: PivotTable label, value and Top 10 filters, calculated fields and shared caches
product: excel
date: 2026-12-05
---

PivotTables that use label filters (equals, begins with, contains, greater than, between and
their opposites), value filters on any value field and Top 10 filters (items, percent or sum,
from the top or the bottom) now open as editable reports instead of read-only ones. Filters
work on inner row fields too, within each item of the field above, and PivotTable Analyze >
Label and Value Filters sets them per field. Refresh reproduces what Excel shows, ties at the
cut-off included.

Calculated fields with any formula Excel accepts, such as `=Amount/Quantity` or
`=IF(Amount>20,Amount*0.1,0)`, are evaluated with the workbook's formula engine on each cell's
field totals, the way Excel does, and Calculated Field now takes a formula. Several PivotTables
built on one PivotCache open together, refresh together and keep sharing one cache when saved.

Calculated items, date filters on row fields and shared caches with slicers are still kept
read-only and preserved as they are; the load warning and Feature Status say so.
