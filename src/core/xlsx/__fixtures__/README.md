# Native Excel chart gradient presets

`excel-gradient-presets.json` was captured with Excel 16.0 build 20430 by
`scripts/record-xlsx-gradient-presets.ps1`. Each case applies
`FillFormat.PresetGradient(1, 1, id)`, saves a separate workbook, extracts its
chart XML and reopens it to record the native preset ID, angle and stops.
The corpus covers the 24 standard named Office presets, horizontal style 1,
variant 1. It does not measure theme-dependent presets or other variants.

Production definitions use exact saved OOXML stop positions and sRGB colors.
COM floating-point position getters are evidence, not a reason to round the
saved positions. The fixtures contain no native workbook binary or rendered
image. For the separate native pixel corpus and known paint discrepancies,
see `../../chart/__fixtures__/README.md`.

## chart-surface-band-formats.xml

A surface chart part with `c:bandFmts` (kept verbatim by the shared chart model), copied from
`src/core/pptx/__tests__/fixtures/e2e/three-d-parity/three-d-charts.pptx` (`ppt/charts/chart16.xml`)
with its `c:externalData` removed. `xlsx/edit/chart-space-blocked.test.ts` and the Excel acceptance
script use it to check that band formats survive an edit (and, with an unreadable value injected,
that a part the model cannot carry is saved from its source bytes).

## excel-ink.xlsx, excel-ink-fallback.xlsx

Excel 16's saves of PowerPoint's ink (`pptx/__tests__/fixtures/e2e/ink-contentpart.pptx`):
`excel-ink-fallback.xlsx` is the ink pasted into Excel (an `xdr:contentPart` in `mc:AlternateContent`
with a picture fallback), `excel-ink.xlsx` the same InkML part placed by hand-written markup and
saved again by Excel (an `xdr:contentPart` with `xdr14:` children and no fallback). Excel reports
both as ink (`Shape.Type` 23). See `../../docx/__fixtures__/ink/generate-ink-fixtures.ps1`;
`xlsx/edit/ink.test.ts` and `e2e/xlsx/draw-tab.spec.ts` use them.

`drawings/excel-nested-group.xlsx` was saved by Excel (generator: `scripts/office/xlsx/record-xlsx-group-arrange.ps1`): a nested group of a rectangle, an oval and a picture with a text box, turned 30 degrees and flipped, on the default 14.5 pt rows. It is read only by `edit/group-mixed.test.ts`.

## xlsb/excel-features.xlsb, xlsb/excel-features.xlsx

One workbook saved by Excel 16 twice, as an Excel Binary Workbook (`SaveAs` format 50) and as an
Excel Workbook (format 51), by `xlsb/generate-excel-xlsb.ps1`: values of every type, shared and
rich strings, plain, shared, array and future-function formulas, styles and number formats,
merges, sizes, outline and hidden rows, names (global, local, hidden, a print area), hyperlinks, a
note, conditional formatting, validation, a table and a structured reference, page setup, an
autofilter, a frozen pane, zoom, tab colour, hidden and very hidden sheets and sheet and workbook
protection. `xlsx/xlsb/read.test.ts` reads both and checks that the `.xlsb` reader gives the same
model as the SpreadsheetML reader; `e2e/xlsx/open-sample.spec.ts` opens the `.xlsb` in the editor.

## excel-control-chars.xlsx

Saved by Excel 16 (generator: `scripts/office/xlsx/record-xlsx-control-chars.ps1`): U+0001 (with
U+000B and U+001F in one cell) and a literal `_x0041_` in cells, a note, a threaded comment, a data
validation, a defined name comment, a header, the title property, a chart title and cache, a table
header, a pivot caption, a hyperlink, a shape and a sheet name. It shows where Excel writes
`_xHHHH_` escapes (and `_x005F_` for a literal escape) and where it drops the character (DrawingML
text). `xlsx/write/xstring-round-trip.test.ts` and the Excel acceptance script
(`src/core/scripts/xlsx-acceptance-control-chars.ts`) use it.

## excel-sort-colors.xlsx, excel-sort-colors.json

Saved by Excel 16 (generator: `scripts/office/xlsx/record-xlsx-sort-colors.ps1`): an unsorted
`Data` sheet (direct, tinted theme and conditional-format fills, font colours, an icon set) and ten
copies Excel sorted through `Worksheet.Sort` on cell colour, font colour or icon, On Top or On
Bottom, one or three levels, each with its saved `sortState`. The JSON lists column A's IDs in
Excel's order per sheet. `xlsx/edit/sort-colors-excel.test.ts` and `e2e/xlsx/sort-by-color.spec.ts`
use them.

## excel-query-table.xlsx

A table Get Data loaded through a host's provider (`Provider=OOXML.HostData`), written by
`saveXlsx` and saved again by Excel 16.0 build 20625: a query table in A1:B3 of Rates, its hidden
name `ExternalData_1` and connection 1. `xlsx/write/query-tables.test.ts` and the Excel acceptance
script (`src/core/scripts/xlsx-acceptance-queries.ts`) edit it.

## excel-pivot-items-\*.xlsx, -calc-over-group-\*, -texts\*, -formats\*, -conditions, -page-date, -timeline-date-filter, -timeline-two

PivotTables made and saved by Excel 16.0 build 20625 (generator: `generate-excel-pivot-options.ps1`):
calculated items beside filters, more axis fields and calculated fields, a calculated field over a
number-grouped field, error and empty texts, formats, conditional formats, a date report filter and
timelines. `native-pivot-options-evidence.json` holds the cells Excel computed.
`xlsx/pivot/options.test.ts` and `src/core/scripts/xlsx-acceptance-pivot-options.ts` use them.

## excel-view-behaviour.xlsx, excel-view-behaviour.json

Recorded from Excel 16.0 build 20625 (generator: `scripts/office/xlsx/record-xlsx-view-behaviour.ps1`):
one sheet per value, custom-list and left-to-right sort and per filter criterion over a column of
mixed values, with the row orders and visible rows in the JSON, which also holds the panes Freeze
Panes makes in a scrolled window, how inserts and deletes move them, and the RGB of 240 tinted theme
colours. `xlsx/edit/behaviour-excel.test.ts` uses them.

## excel-filter-shift-up.json

Recorded from Excel 16.0 build 20625 (generator: `scripts/office/xlsx/record-xlsx-filter-shift-up.ps1`):
162 deletes with Shift Cells Up on a sheet with active filter criteria, with the rows that moved, the
rows that stayed hidden and the filter range Excel saved. `xlsx/edit/filter-shift-up-excel.test.ts`
uses it.

## excel-filter-shift-up-objects.json

49 more of those deletes from the same Excel (generator:
`scripts/office/xlsx/record-xlsx-filter-shift-up-objects.ps1`), with a table, a PivotTable, a merged
range or an array formula in the rows, criteria in a table, a hidden header, collapsed rows, a
protected sheet and a selection of several areas. `xlsx/edit/filter-shift-up-objects.test.ts` and
`vba/run/excel-edits/cells.test.ts` use it.
