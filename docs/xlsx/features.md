# Features and limitations

The editor is Stable under the [stability policy](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/stability.md). It is **not Microsoft Excel parity**: content the model does not cover is kept through a save or reported, as described in the [preservation guarantee](./preservation.md). This page lists what the editor is built to handle and what it does not; when a workbook contains something unsupported, the editor reports it (`workbook-warning`) instead of hiding it.

The [current parity status and evidence](https://github.com/ChristopherVR/ooxml/blob/main/docs/xlsx/dev/parity-status.md)
summarize implemented work, native Excel comparisons and the remaining gaps. What survives an edit and a save, and what is dropped or reported, is in [Supported features and preservation guarantee](./preservation.md).

::: tip Test coverage
The browser tests (`e2e/xlsx/*.spec.ts`) cover opening `.xlsx`, `.xls` and `.csv`, typing values and formulas, recalculation, ribbon formatting, row insertion and deletion, sheet tabs, undo and redo, Find and Replace, Format Cells, chart selection, save and reopen, read-only mode, locales and all six framework bindings. The workbook writer, pivots, slicers, sparklines and print formatting are also checked by opening saved files in Excel 16 ([native acceptance](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/releasing.md#native-office-acceptance)). Everything else below is covered by unit tests.
:::

## File formats

| Format             | Open | Save       | Notes                                                                                                                                                                                                                        |
| ------------------ | ---- | ---------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `.xlsx`, `.xltx`   | yes  | yes        | The main format.                                                                                                                                                                                                             |
| `.xlsm`            | yes  | yes        | Open, edit and save VBA projects. Enable Content permits macros to run in the current document session.                                                                                                                      |
| `.xls` (97-2003)   | yes  | as `.xlsx` | Read through the shared ole2 codecs: values, formulas where they decode, basic formatting, merges, column widths, row heights, frozen panes.                                                                                 |
| `.csv`             | yes  | yes        | RFC 4180, delimiter auto-detected; fields beginning with = stay text on import. Export writes the active sheet's displayed values and protects against formula injection.                                                    |
| Password-protected | yes  | yes        | Encrypted .xlsx/.xlsm files prompt for a password. File > Info > Encrypt Workbook sets a password for subsequent Excel saves. Opening an encrypted file does not retain its password for saving; set it again before saving. |
| `.ods`, `.fods`    | yes  | yes        | Save As offers flat XML as a separate copy. Both formats include supported charts, validation, conditional formats and pictures. Neither keeps VBA or Excel add-in behavior.                                                 |
| `.xlsb`            | yes  | copy       | Save As keeps the binary format for supported cell, style, view and existing unsigned VBA edits. Unsupported edits require a converted copy.                                                                                 |

Under **File > Options > Data**, choose whether Excel converts leading zeros, long numbers,
scientific notation and compact dates when opening a text or CSV file or using **Data > Get Data >
From Text/CSV**. Each conversion starts on. Turn one off to keep matching values as text. The
warning switch controls conversion warnings in File > Info for opened files and in the warning
dialog for Get Data imports.

## Ribbon authoring

Insert offers preset shapes, editable text boxes, legacy notes and direct editing of header and
footer bands in Page Layout view. Page Layout offers print scaling, Print Titles, and a tiled
worksheet background for the grid. Sheet backgrounds are excluded from printed pages. Arrange
can reorder and align drawings, select them from a pane, group standalone shapes, and rotate
shapes and pictures. These workbook edits can be undone.

Picture Format offers brightness and contrast, grayscale, local replacement, PNG and JPEG
compression, reset, crop, frame styles, solid borders, drop shadow, alt text and size.
Shape Format offers preset geometry, text boxes, theme-accent styles, solid fills and outlines,
drop shadow, alt text and size. WordArt can be edited wherever it was made: a double-click opens its text, fill, gradient and
transform, and Text Fill, Text Outline and Text Effects change the letters. WordArt made in Excel
keeps its fonts, sizes, outline widths, gradient paths and other parts these commands do not show.
Both tabs include Arrange. Artistic effects and background removal authoring remain open.

## Grid and formatting

- Cell values, shared strings with rich text runs, booleans, errors and dates (1900 and 1904 date systems).
- The Home tab applies font changes to every character in the selected cells. Changing the size
  keeps individual words in bold or italics. One Undo restores the previous sizes across the selection.
- Fonts, fills (solid, pattern, gradient approximated), borders, alignment, wrap, indent, rotation.
- Number formats: sections, conditions, colours, dates and times, fractions, scientific, text. A General number that does not fit its column drops decimals or switches to scientific notation, and other numbers show `###`, measured with the browser's fonts.
- Row heights follow wrapped or enlarged text after an edit unless the row has a custom height.
- Merged cells, column widths and row heights, hidden rows and columns, frozen panes, zoom, gridlines.
- Right-to-left sheets (Page Layout > Sheet Right-to-Left): column A and the row headings are at the right edge, on screen, in Page Layout view, in print and in the PDF. Arrow keys move the way they point; Tab and Home follow the columns.
- Text direction of a cell (Format Cells > Alignment): Context follows the first character of the text, Left-to-Right and Right-to-Left set the order its words, signs and digits are shown in. As in Excel it is the order only: General text is at the side of its first letter whichever direction is set, and numbers, dates, logical values and errors keep their alignment. Wrapping, indents, overflow, rich text, the cell editor, print and the PDF follow. The formula bar does not follow it.
- Conditional formatting icons, the ruler and the left and right header and footer sections stay where they are when a sheet runs right to left.
- Conditional formatting: cell rules, text rules, "A Date Occurring" (today, last 7 days, this month, ...), top and bottom, above average, duplicates, colour scales, data bars, icon sets (with limits that can be on another sheet), with a Rules Manager that edits, reorders and deletes rules.
- Data validation, with the list drop-down offered in the grid.
- Comments and threaded replies (shown, edited, resolved and reopened with undo), hyperlinks.
  Imported @mentions are preserved. With a host people directory (`customization.people`), typing `@` in a comment or reply box offers people to mention; without one `@` is plain text.

## Formulas

The calculation engine lives in `ooxml-core` and recalculates dependents after each edit. Its catalogue holds 523 functions (see the generated list) across math and trigonometry, statistics (including the inverse distributions and the `LINEST`, `LOGEST`, `TREND` and `GROWTH` family), logic, text (including `REGEXTEST`, `REGEXEXTRACT` and `REGEXREPLACE`), dates, lookup (including `XLOOKUP` and dynamic arrays such as `FILTER`, `SORT`, `UNIQUE` and `SEQUENCE`), information, financial (including the bond, coupon, odd-period (`ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`), discount-security and Treasury bill functions, `AMORDEGRC`, `VDB` and `XIRR`), engineering (including `COMPLEX`, the `IM` functions, `CONVERT` and the `BESSEL` functions) and database (`DSUM`, `DCOUNT`, `DGET` and the rest). Insert Function lists them by category. The [supported function list](./functions.md) is generated from the registry and marks which functions have Excel-recorded test values.

Not every Excel function exists: an unknown one shows `#NAME?`. `WEBSERVICE` is not evaluated in the editor: a value saved with the file is kept on load, and the formula returns `#NAME?` when it is calculated (the `ooxml-core` engine runs it only through a provider the host passes in `CalcEngineOptions.providers`). `GETPIVOTDATA` reads the pivots of this editor (worksheet-range pivots) from their cached records and returns `#REF!` for anything it cannot resolve. `GROUPBY` and `PIVOTBY` are a subset: one aggregating function (a function name such as `SUM` or `PERCENTOF`, or a `LAMBDA`), grand totals only (total depth 0, 1 or -1, no subtotals), field headers 0, 1 or 3, no function arrays, and flat group output with the row labels repeated; `PIVOTBY` takes one column field. `TRIMRANGE` returns the trimmed values as an array rather than a reference. `BESSELJ(1.9,2)` returns the exact 0.3299257277, which differs from the 0.329925829 Microsoft documents (Excel itself is about 1e-7 off there). The odd-period security functions use the quasi-coupon method and reproduce Microsoft's examples; long odd first periods are not checked against Excel. External workbook references are kept but not resolved.

[EOMONTH](https://support.microsoft.com/en-us/excel/functions/eomonth-function) checks the start date against the workbook's 1900 or 1904 date system. An out-of-range start returns `#NUM!` even if shifting by the requested months would produce an in-range date.

[WRAPROWS](https://support.microsoft.com/en-us/excel/functions/wraprows-function) and [WRAPCOLS](https://support.microsoft.com/en-us/excel/functions/wrapcols-function) spill just one unpadded row or column when the full input vector fits. A shorter final row or column is still padded when the vector takes more than one.

[TOCOL](https://support.microsoft.com/en-us/excel/functions/tocol-function) and [TOROW](https://support.microsoft.com/en-us/excel/functions/torow-function) return numeric zero for retained blank cells, including when nested inside another formula. The ignore modes still control which blank and error cells are dropped.

Circular references are reported and left at 0 unless iterative calculation is on. Turn it on in File > Options > Formulas (Enable iterative calculation, with Maximum iterations and Maximum change); the setting is saved with the workbook (`calcPr iterate`, `iterateCount`, `iterateDelta`). A circular group is then recalculated up to the maximum iterations and stops once no cell changes by more than the maximum change. Turning it on or off is not an undo step.

Calculation can be switched between Automatic and Manual (Formulas > Calculation Options, or File > Options); the mode is saved with the workbook. Calculate Now (F9) and Calculate Sheet (Shift+F9) recalculate on demand. Show Formulas (Ctrl+\`) displays formula text instead of results.

When an edit makes many slow formulas recalculate, the editor stays usable: after a tenth of a second the rest is calculated in short steps while you go on typing and scrolling, cells show their new values as they are ready, and the status bar shows `Calculating: n%`. Until then the remaining cells keep their previous values. Saving, exporting, printing, copying, running a macro and Goal Seek wait for the final values. A single very slow formula still has to finish on its own, and some edits wait for the calculation first: with iterative calculation or data tables, in manual mode, and while formulas that spill are waiting.

## Editing

Typing into cells (values and formulas), the formula bar and name box, Ctrl+; and Ctrl+Shift+; for the current date and time, fill, copy and paste (with the system clipboard as text and HTML; several areas copy when they share rows or columns, as in Excel), insert and delete rows, columns and cells, sorting, filtering, remove duplicates, find and replace, sheet management (add, rename, move, hide, colour; new sheets are named in the interface language, for example `Tabelle2` in German), the built-in cell styles, tables (style options, header and total rows, resize, convert to range), row and column outline groups, page setup and print options (gridlines, headings, centring), undo and redo with meaningful step names. Formula references follow structural edits.

**Custom AutoFilter** matches a literal **Equals** condition against the displayed text.
For example, **Equals 10** keeps a value of 10.01 rounded to `10` and skips a value displayed
as `10.00`. Choose **Greater Than** or **Less Than** to compare the underlying numbers.
**(Blanks)** includes cells hidden by their number format and formulas that return empty text.
**Date Filters > Equals** selects a calendar day across date formats. Use **Data > Reapply**
after editing a value or changing its format. **Clear Filter** keeps manually hidden matches hidden.

What-If Analysis (Data > Forecast > What-If Analysis) has three tools. **Goal Seek** changes one input cell until a formula cell reaches a value, iterating the recalculation engine (up to the workbook's Maximum iterations, default 100, until within Maximum change, default 0.001); the Goal Seek Status dialog keeps the result with OK and restores it with Cancel, and the whole run is one undo step. **Data Table** turns a selection into a one- or two-variable `{=TABLE(row input, column input)}` table: the results are recomputed by substituting the header values into the input cells (the real inputs are never changed) after every calculation, the table is read and saved as `<f t="dataTable">` and editing part of it is refused ("Cannot change part of a data table."; selecting the whole table and clearing it removes it). **Scenario Manager** adds, edits, deletes and shows scenarios (up to 32 changing cells each, with comment and protection flags) saved as the sheet's `<scenarios>` element. **Forecast Sheet** (Data > Forecast) opens a dialog with the timeline and values ranges, the forecast end, the confidence interval, seasonality (automatic or manual), how to fill missing points and aggregate duplicates, optional statistics and a line or column chart, and builds the forecast on a new sheet with `FORECAST.ETS` and `FORECAST.ETS.CONFINT` formulas; its numbers carry the differences from Excel listed in [functions.md](functions.md). Scenarios and data tables follow row and column inserts and deletes. Scenario Manager's **Summary** builds the standard "Scenario Summary" sheet (values only, laid out and styled as Excel 16 writes it, with the changing cells of every scenario and the result cells you name) before the scenarios' sheet, and **Merge** appends the scenarios of another sheet of the workbook (a taken name becomes `<name> <yyyy-mm-dd>`, as in Excel). Not implemented: the Scenario PivotTable report, merging from other workbooks, Goal Seek's Step and Pause, and data tables on sheets other than the input cells' own.

Sheet and workbook-structure protection can carry a password. It stops accidental edits; it is not security. The editor reads and checks both Excel's legacy 16-bit hash and its newer SHA-512 (also SHA-1, SHA-256 and SHA-384) hash, so Unprotect Sheet and Unprotect Workbook ask for the password whichever hash the file carries. A password set in the editor is written as the legacy hash. A protection whose hash uses a digest the core cannot compute is never unlocked by a password.

Pictures and charts are selected by clicking them: they move and resize with the mouse, nudge with the arrow keys and are removed with Delete; a selected chart shows the Chart Design tab.

## Charts and SmartArt

Common chart families (column, bar, line, area, pie, doughnut, scatter, bubble, stock
(high-low-close and open-high-low-close) and radar), bar/line combinations with a secondary
axis, and waterfall, histogram, treemap and sunburst charts (from their ChartEx parts)
render as SVG from live values. Volume-stock combinations and surface charts show a labelled frame.

**Insert > Chart** opens the shared chart picker, the same one Word and PowerPoint use. Every chart
is edited over its parsed chart model (`ChartSpace`, the shared model in `ooxml-core/chart`):

- **Chart Design tab:** Chart Styles, Change Colors and Chart Layouts (Quick Layout 1 to 11 for
  column, bar, line and area charts) galleries, Chart Title and Legend, Type, Series Options, and
  Delete. The galleries are the shared ones, so they look the same in every product.
- **Format pane:** a docked panel with the shared chart Format pane. It edits the border and
  outline of the chart, axes (bounds, units, scale, crossing, tick marks, labels, number format),
  gridlines, data labels, the legend and series options. Supported controls also cover effects,
  shape 3D, text, pattern fills, markers, trendlines/error bars, axis titles and admitted secondary
  axes. Series and chart-area fills open the same panel from their Series Options commands.
- **Format tab (chart):** the contextual tab next to Chart Design. Current Selection picks a chart
  element (Chart Elements), opens the Format pane on it (Format Selection) or returns it to the
  chart style (Reset to Match Style); Shape Styles, Shape Fill, Shape Outline and Shape Effects
  (shadow) and the WordArt Styles, Text Fill and Text Outline format that element through the same
  chart edits as the pane; Insert Shapes, Arrange and Size are the shape tools (shapes are inserted
  on the sheet, not inside the chart).
- A type change keeps the formatting: titles, legend, axes and fills carry over to the new type.
- A chart part whose content the model cannot carry (for example detail below the top level, such
  as an unknown nested series extension) is never rewritten from the model. Its chart commands and
  Format pane are disabled, a workbook warning reports it, and it is saved from its source bytes,
  with only moved references patched in.

Picture media allocation remains host-owned. Secondary-axis authoring keeps the first series as
its primary rendering anchor; horizontal combinations, stacked multi-series splits and unknown
extension splits are refused. Multiple trendlines are preserved but not offered by the one-line
editor, and custom error ranges have no range editor. Chart styles are curated recolour presets,
so native style definitions (`styleN.xml`) cannot be authored. Surface charts are not drawn.
Imported supported shadows/gradients, axis visibility, inherited fonts, rich title runs and manual
layouts have rendering/preservation support. Exact text measurement, placement, effects and raster
fidelity remain incomplete.

ChartEx has shared data-sheet, family-option, axis and point-label controls for admitted local
workbooks, including structural edits and safe workbook growth. Its shared Format pane supports
pattern fills, effects, text and shape 3D formatting. Unsupported external data and ambiguous
hierarchy sources are refused; classic-only series and secondary-axis controls are hidden. Twelve
Word/Excel browser cases cover six bindings, and native Office 16 checks cover selected ChartData
and save/reopen paths. These are bounded acceptance checks, not native layout parity; see the
[delivery ledger](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md).

**Insert > SmartArt** opens the shared layout picker (35 layouts). The SmartArt Design tab and text
pane support node/text/layout editing, history, Styles and Change Colors. The shared catalogue has
three style intensities and five theme-accent colour schemes. Word and Excel use the neutral layout
interpreter and richer painter for uncached, inserted and edited diagrams, with explicit partial or
approximate fallback. Admitted interpreted 2D layouts gain generated drawing caches on save;
complex 3D, folding and unsupported text remain uncached. Node overrides, rich text and unknown
XML are preserved. The wider native style catalogue, dedicated per-node formatting and rich text
authoring in Excel's text pane remain incomplete. Native Word/Excel style/colour checks verify
semantic text, ids and nonempty node shapes, not pixel-identical Office layout.

## Comments and notes

The header Comments button and Review > Show Comments toggle the active worksheet's
threaded Comments pane. Select a thread to move to its cell. New Comment opens the comment
editor even when the pane is empty. Escape from the pane returns focus to its opener.
Create legacy notes with Review > Notes > New Note. PivotTable settings, field filtering,
refresh, grouping and deletion are on the PivotTable Analyze tab.

## Sparklines

Excel 2010 sparklines are drawn in their host cells, behind the cell's text:
line (with markers and high, low, first, last and negative points), column and
win/loss. The drawing follows the group's settings for empty cells (gap, zero or
connected), the vertical axis (each sparkline, the whole group or custom limits),
the horizontal axis at zero, the date axis, right-to-left plotting, hidden cells
and theme or RGB colours. A sparkline repaints when a cell in its data range
changes and resizes with its cell. The sparkline XML is saved exactly as loaded,
and inserted or deleted rows and columns move it with its cells.

Insert > Sparklines creates line, column and win/loss groups from a data range
and a location range. A vertical location range maps data rows to individual
sparklines; a horizontal location range maps data columns. Select a host cell
to show the Sparkline tab, then choose Sparkline Settings to change the entire group's type, markers,
series and negative colors, line weight, empty and hidden cell handling, axis
visibility, direction and individual, shared or custom vertical limits.
Clear Selected Sparklines removes the selected hosts; Clear Sparkline Groups
removes their entire groups. These changes support undo and save/load.

Style galleries are not available. The date axis can be switched on and off in Sparkline Settings. Exact Excel pixel output (marker size, column gap and
line anti-aliasing) is not matched, and non-numeric cells in a data range are
treated as empty.

## 3D Models and Object

Select an embedded Office file and press Ctrl+C, then Ctrl+V to place a copy beside it, or Ctrl+X
to move it. Ctrl+click selects several files, which keep their places relative to each other.
To choose a location, select a cell on any sheet before pasting, also in another workbook that is
open on the same page. Each copy keeps its own file and preview, and you can edit or delete it
separately. Paste Special can paste the preview as a picture instead, except an EMF or WMF preview.

If a file is open for editing when its object is cut, its editor can no longer store changes in the
workbook: save it as a copy there.

Another workbook refuses a file that contains macros. Files cannot be pasted in another browser tab
or window, and cannot be copied together with pictures, shapes or charts. One copy can hold up to
64 MB, previews included.

Insert a local GLB, OBJ, STL, PLY or 3MF model, or a new or existing worksheet,
presentation, document or Visio drawing (XLSX, PPTX, DOCX, VSDX) that shows its content or an icon.
For an OBJ, select its MTL file and pictures with it. A model that is not a GLB is converted to
one in the browser; FBX is not supported.
The workbook keeps the native model, which Excel can edit. The browser shows the
saved poster, picture or icon and lets you download the embedded Office file. A new object opens
for editing at once, and an old one with a double-click or Edit Object, in an editor that the
[host supplies](../shared/embedding.md#office-files-inside-a-document); without one you can save a
copy. In a [shared workbook](/collaboration), other editors receive the file and preview,
including when the sheet shows an icon, and 3D models up to 16 MB with their picture. Interactive
3D editing, stock models, file linking and in-place OLE activation require Excel.

**PivotChart** on the Insert tab creates a clustered column chart from a range, an Excel
table or the PivotTable under the active cell. Refreshing the PivotTable or changing
its supported fields and filters updates the chart. The chart field buttons open
the same settings and item filters as the PivotTable. Chart Design > Field Buttons
shows or hides all buttons or just the report filter, axis, legend or value buttons.
The projection is limited to 128 series and 50,000
cached points. Imported charts with unsupported content retain their original parts.

**Recommended PivotTables** on the Insert tab previews up to four layouts using
samples of at most 256 rows and 32 columns. It suggests sums by a category or by
year and month for date-formatted columns. Inserting a preview builds the chosen
PivotTable from the full source on a new sheet.

## Not supported (preserved where possible)

| Feature                             | Behaviour                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| ----------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Pivot tables and pivot caches       | Worksheet-range PivotTables (any number of row and column fields, a report filter and up to 16 value fields, with per-field custom subtotals) are created, shown, refreshed and saved. A numeric row or column field can be grouped by number ranges (Group Field, Ungroup) and a date field by seconds up to years (Group Dates); hidden items and a timeline date range filter the report. Editable reports have PivotTable Analyze and Design tabs. Label, value and Top 10 filters work on row fields. Calculated fields (a formula over source fields, evaluated by the formula engine) and calculated items on ungrouped row or column fields (Calculated Item, each item summing its source cells) are created, shown, refreshed and saved. A report with formats and conditional formats of its own, or with a text for errors and empty cells, can be edited: the look of an item moves with it, and the texts are shown again after each refresh (such a report is not sent to a shared room). Rules of a report in Excel's 2010 extension keep it read-only. Calculated items with non-sum value fields, on grouped fields, on several fields at once, with report or label and value filters, or with cell-specific formulas are preserved without editable refresh. External or OLAP sources, date report filters, and the more advanced filters and calculations not listed here are also preserved without editable refresh. |
| Slicers, timelines                  | Table and PivotTable slicers are drawn (caption header, Multi-Select and Clear Filter buttons, item buttons in columns with selected, unselected and no-data states, the 14 built-in styles) and filter the table or PivotTable on click, Ctrl, Shift and Multi-Select. Insert > Slicer and Insert > Timeline add them; the Slicer and Timeline tabs set caption, style, columns, size, sort order and time level. Timelines on a PivotTable date field show years, quarters, months or days and filter by click, Shift+click or drag. Slicers on OLAP or other unsupported sources, and slicers connected to several PivotTables, are kept on save but drawn as placeholders. Style colours follow Excel's styles but are not measured from a native render.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| Sparkline authoring                 | Creation, group settings and clearing are supported (see above); grouping and ungrouping (Sparkline tab) merge the touched groups into the first one or split each into single-sparkline groups; the style gallery is not implemented.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| Advanced charts and chart options   | Common families and supported formatting are described above. Advanced families, complete axes/labels/effects authoring and exact native layout remain incomplete.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Shapes, SmartArt, form controls     | Pictures display. SmartArt uses cached or interpreted drawing with an explicit fallback; nodes, text, layout, shared Styles and Change Colors are editable. Admitted 2D caches are generated; wider native styles, rich-text authoring and complex 3D remain limited. Shapes, text boxes, connectors and groups are drawn from the shared preset geometry with their fill, outline, style colours and text (approximate text wrapping; no effects, 3D or pattern fills); they can be selected, moved and resized. Form controls are drawn with a static Windows appearance from their linked cell and list range; check boxes, option buttons, drop-downs, list boxes, spin buttons and scroll bars write the linked cell (one undo step each; a scroll-bar drag writes per move), and the cached state in the control part follows the cell on save. Controls are not moved or resized in the editor, and buttons do not run their macro. Ink and older OLE frames display placeholders. Original parts stay intact.                                                                                                                                                                                                                                                                                                                                                                                                                       |
| Add-ins and Power Query             | Their code and queries remain inactive.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| External links and data connections | Kept; values are the cached ones.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| Real-time collaboration             | Cell values, formulas, formats, sheets, row and column sizes, merges and names are shared over `ooxml-core/collab` (File > Share or the `collaboration` property); remote selections show in the grid and undo is per person. Notes and replies, hyperlinks, conditional formats, validation, tables, charts, pictures, 3D models and supported embedded Office files are shared per item. The host owns the server and saving. See [collaboration](/collaboration).                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| Printing                            | The browser's print of the used range or print area. Page Layout view (pages, rulers, editable header and footer bands with &P &N &D &T &F &A codes, cell editing; no copy and paste in it) and Page Break Preview (print-area shading, page numbers, dashed automatic and solid manual break lines, drag a break or the print-area edge, with undo) are chosen from the status bar or View > Workbook Views and saved per sheet (`sheetView/@view`). Breaks cannot be dragged while Fit to pages is on. View > Custom Views lists, shows, adds and deletes views: each records the sheets' zoom, grid lines, headings, panes and selection, and optionally hidden rows and columns, the filter and the print settings (see the parity status for what is not captured).                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| Document properties                 | Core, company, manager and custom properties are editable in File > Info with undo. Unknown custom-property types are kept and displayed read-only.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |

The core's round-trip tests and Excel acceptance checks live in the `ooxml` repository. Report a workbook that renders or saves wrongly as an issue with the file attached if you can share it.

Digital signatures are verified when a workbook opens and shown by state (signed, signer not verified, invalid or not verified) in the status bar, a notice and File > Info; only a signature that verifies is shown as signed. Saving removes them. The editor does not sign files. Hyperlinks follow the shared core policy; only web and e-mail links open externally.
