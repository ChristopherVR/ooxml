---
title: PivotTable date fields and Date Filters
product: excel
date: 2026-12-06
---

PivotTables with a date field on the rows or columns, or a date field as a value field, now open
as editable reports instead of read-only ones. The dates are kept as dates in the PivotCache and
show in their source column's date format, and a refresh lists them in date order the way Excel
does.

PivotTable Analyze > Filter PivotTable Field offers Date Filters for date fields and date group
fields such as `Months (Date)`: equals, before, after and between (with Whole Days), today,
this week, last month, this quarter, year to date and the other periods relative to today, and
All Dates in the Period (a quarter or a month of any year). A period relative to today is worked
out again on every refresh. Items of a date group, such as one month, can be hidden too.

A date field used as a report filter, label filters on date group fields, calculated items and
shared caches with slicers are still kept read-only and preserved; the load warning and Feature
Status say so.
