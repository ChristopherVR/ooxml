# XLSX parity status

This page is the live status tracker for the Excel product, and the [Office parity checklist](../../project/parity-checklist.md) carries its open gaps beside Word, PowerPoint and Visio. Earlier dated increment logs and snapshot test counts were removed and remain in git history (git log -- docs/xlsx/dev/parity-status.md). Native references, core and browser regressions, and selected Excel reopen checks bound the implemented scope.

**Full 1:1 Microsoft Excel parity has not been achieved.** The product is a
working spreadsheet editor with substantial supported behavior and an expanding
native comparison corpus. Compatibility is verified for specific cases, not
for every Excel feature, workbook or UI interaction. We have not established
lossless saving or whole-workbook pixel equivalence.

## Excel add-ins

The reader identifies an `.xlam` by the workbook part's content type. Saving keeps the add-in
type even without a VBA project. Save As can convert it to a workbook or template. Opening an
add-in for editing does not install it in Excel.

The built-in OneDrive merger checks both RibbonX schemas and their local images,
including for an add-in without a project. It keeps the VBA project and ribbon
changes from the same revision. Content-only automation and embedded-file edits
also compare the original ribbon, icons and relationships before returning a
replacement. Native reopen and concurrent recovery checks for these paths are pending.

Save As asks before writing an OpenDocument copy of an add-in or workbook with macros.
The copy omits macros. The Excel file stays open and retains its unsaved changes. Headless
exports report omitted macros and add-in functionality through the ODS writer's `onLoss` callback.

On 2026-12-12, Excel 16.0 saved the repository's `vba-excel.xlsm` fixture as an add-in
(`IsAddin = true`, file format 55). After a cell edit and save through the core, Excel reopened
the result with macros disabled. It reported format 55, an add-in with a VBA project, and the
updated value in A11. All 15,872 project bytes matched and no repair log appeared.
Automated tests in `src/core/xlsx/write/vba.test.ts` also check preservation of an unchanged
project signature, removal of the project and conversion to a workbook.

## Current assessment

The [Excel workbook and PDF corpus](../../project/public-corpus.md#excel) measures workbook round trips and
compares headless PDF output with Microsoft Excel and LibreOffice Calc on 66 pinned fixtures.

Both PDF print profiles preserve run styles in rotated and stacked text. In Excel 16, two
bottom-aligned vertical cells containing Arial ABC ended at the same baseline when the first
letter was 24 pt in one cell and 11 pt in the other. The export tests now check this alignment
and both quarter turns (`src/core/xlsx/pdf-export/rich-print.test.ts`). Exact placement can
still vary with printer metrics. The Excel profile supports EMF header pictures and widens
pictures after text by 0.13 em. The Calc profile omits header and footer pictures.

We have a working spreadsheet editor, with partial compatibility and native
evidence for specific workflows. We do not yet have Excel-equivalent behavior
or UI. A supported feature means its listed scope works; it does not mean all
Excel options, interactions or visual details in that area are implemented.

| Parity dimension               | Assessment                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | Evidence or remaining work                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| ------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Workbook import and saving     | Partial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Supported content has round-trip regressions and selected Excel acceptance checks. Unsupported features and structural edits need wider preservation coverage.                                                                                                                                                                                                                                                                                                                                                                                                               |
| Editing and calculation        | Partial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Values, formulas, formatting, clipboard, history and structural editing work within supported scope. The engine implements 523 functions (`docs/xlsx/functions.md`, see item 9 below); any other function returns `#NAME?`, and semantic edge cases remain.                                                                                                                                                                                                                                                                                                                  |
| Charts                         | Partial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Common families plus combination, waterfall, histogram, bubble, stock, treemap, sunburst and the ChartEx funnel, box and whisker, region map and Pareto families are drawn (`src/core/chart/render/`). Charts are edited over their `ChartSpace` (insert, type, title, legend, axes, series, the Chart Format tab and the shared Format pane), and selected workflows are tested. Complete chart controls and exact layout remain open.                                                                                                                                      |
| SmartArt                       | Partial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Insert/node/text/layout editing, shared Styles and Change Colors, interpreted previews and admitted generated 2D caches are implemented with history and Word/Excel native semantic reopen checks. The text pane sets bold, italic and colours per line; wider native styles, run-level rich-text authoring, complex 3D and pixel fidelity remain limited.                                                                                                                                                                                                                   |
| Shapes and form controls       | Shapes, text boxes, connectors and groups are drawn by `layout/shape-view.ts` from the shared preset geometry tables, custom geometry, 3-D rotation, extrusion and bevels (approximate; `layout/shape-solid.ts`), fills, outlines, `xdr:style` colours and text bodies. Legacy form controls (`formControlPr` plus the VML caption) are read into `FormControlObject` and drawn with a Windows appearance; check boxes, option button groups, drop-downs, list boxes, spin buttons and scroll bars write their linked cell, and the cached `checked`, `sel` and `val` follow the cell on save. Worksheet pictures, including group members, draw inner shadows, soft edges, fading reflections and compound lines (`layout/picture-style.ts`). Excel 16 exports and Chromium pixel checks across all bindings cover the built-in styles. Shapes draw their glow, soft edges, inner and outer shadows and reflection (`layout/shape-effects.ts`) and their pattern, picture and radial or path gradient fills (`layout/shape-gradient.ts`, `layout/shape-picture-fill.ts`), in the grid and in PDF export; Shape Format > Shape Effects sets them. A form control moves and resizes once Ctrl+click has selected it, and the save rewrites its three anchors (`write/form-control-anchor.ts`). Core tests use an Excel-authored fixture (`excel-shapes.xlsx`, `generate-excel-shapes.ps1`). Effects and fills are compared with Excel 16 renders of `excel-shape-effects.xlsx` (`generate-excel-shape-effects.ps1`). | Text wraps by an estimate (no measurer in the core), with one style per paragraph; 3-D bevels, extrusion and rotation are approximate. Picture reflections use a vertical fade and omit custom skew. Compound outlines on curved presets use resized paths. A drop-down list uses a simple popup. ActiveX events and actions on the group itself are unavailable.                                                                                                                                                                                                            |
| Custom Views                   | View > Custom Views saves the zoom, grid lines, headings, panes and selection of every sheet under a name, with optional hidden rows and columns, filter settings and print settings (page setup, print options, print area). `customWorkbookViews`, each sheet's `customSheetViews` and the hidden `Z_<GUID>_.wvu.Rows/Cols/FilterData/PrintArea` names are read, written and edited (Show, Add with replace-by-name, Delete, one undo step each); tests use an Excel-authored fixture (`excel-custom-views.xlsx`, `generate-excel-custom-views.ps1`).                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Excel's refusal in workbooks with tables is mirrored. Hidden-row names do not follow later row inserts and deletes, print titles and page breaks of a view are kept as read but not captured or applied, the window position is not applied, and only one workbook (zoom, grid lines, hidden row and column, filter, orientation, header) was checked in Excel 16 through COM: it opened a file with views written here and its native Show restored them. The file needs `windowWidth` and `windowHeight` on each `customWorkbookView`, which the writer adds when missing. |
| Excel UI and visual appearance | Partial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Shared ribbon/gallery/fill controls and six bindings are exercised. Full ribbon/dialog behavior, text/layout and raster equivalence are unverified or incomplete.                                                                                                                                                                                                                                                                                                                                                                                                            |
| Whole-product parity           | Not achieved                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Bounded pivots, partial collaboration, Page Layout / Page Break Preview and host-refreshed data connections exist; calculated pivot items with non-sum value fields, groups or filters, Power Query execution, macro execution and full print fidelity are missing, which prevents this claim.                                                                                                                                                                                                                                                                               |

## Calculation: lookups and regular expressions

- Reference style: File > Options > Formulas switches the workbook between A1 and R1C1.
  The worksheet, formula bar, Name Box and Go To follow the workbook setting. Cell formula
  editing supports relative, absolute and mixed references, including whole rows and columns.
  The XLSX workbook saves the style in `calcPr refMode` and stores formulas in A1 form.
  PDF export uses numbered column headings when the sheet is set to print headings.
  Find All lists matching cells in the selected reference style. Each formula in the results
  uses references relative to its own cell, including in a search across worksheets. This
  changes the displayed results, not the formula text used for matching. Some other formula
  and range dialogs still use A1.

- Lookups: exact and approximate XMATCH/XLOOKUP keep the full reference extent, compare across
  value types (numbers, text, logicals, blanks) and follow native duplicate positions in binary
  search; MATCH/VLOOKUP/HLOOKUP reject scalar tables; omitted-argument defaults for XMATCH,
  ADDRESS, INDIRECT and OFFSET follow one shared call policy; INDIRECT supports R1C1 with whole
  rows/columns and wrapping (`address-r1c1.ts`). Evidence: 216 recorded comparisons
  (`formula/__fixtures__/lookup-native.json`, `lookup-native.test.ts`, recorded by
  `scripts/office/xlsx/record-xlsx-lookups.ps1` on Excel 16.0 build 20430). Binary search requires the declared
  sort order; arbitrary unsorted input is not established.
- Text order and Analysis ToolPak ranges: Data > Sort, the AutoFilter value list, the slicer item
  list and formulas share one comparison (`formula/text-compare.ts`), checked against Excel
  16 on 129 sorted texts and the full recorded rankings of single characters (62 of 259,560
  symbol pairs differ, all among letterlike symbols; the rest agree,
  `__fixtures__/excel-text-order.json`, `text-order-excel.test.ts`); Find matches character by
  character (136 recorded cases, `edit/find-excel.test.ts`). EDATE, EOMONTH, WORKDAY(.INTL),
  NETWORKDAYS(.INTL), YEARFRAC and WEEKNUM give `#VALUE!` for a multi-cell reference and lift
  over computed arrays only, as recorded (`__fixtures__/excel-date-spill-results.json`). A
  LAMBDA recursion ends at Excel's measured depth (4,095 nested calls,
  `__fixtures__/excel-lambda-recursion.json`, `lambda-depth.test.ts`): past 128 levels a LAMBDA
  body is evaluated on a heap stack (`formula/off-stack.ts`), so the JavaScript stack no longer
  ends it first (a recursion that passes through MAP, REDUCE or another function calling a
  LAMBDA still nests on the JavaScript stack); the order of the letterlike symbols, scripts not recorded, a mixed
  reference-and-array argument, and a date function entered as a legacy Ctrl+Shift+Enter array
  formula (`t="array"`, not recorded) are not matched (see the checklist, section Calculation).
- Regular expressions: `REGEXEXTRACT` implements return modes 0 (first match), 1 (all matches,
  vertical spill) and 2 (capture groups, horizontal spill); an invalid mode or pattern is
  `#VALUE!`, no match is `#N/A`. Patterns are JavaScript regular expressions, so PCRE2-only syntax
  is unsupported, and the installed Excel returned `#NAME?`, so it could not validate them.
- Functions: odd-period bond pricing (`odd-securities.ts`) and Bessel functions (`bessel.ts`)
  exist; `FORECAST.ETS`, `.CONFINT`, `.SEASONALITY` and `.STAT` use the exponential smoothing filter, starting trend, error-statistic window and interval formula identified against real Excel on 34 series (21 series reproduce to the last digit; typical forecasts are within 0.5%, the worst is 14%); what differs is Excel's own search for alpha, beta and gamma. Without a season its objective is the training-part one-step squared error plus the squared forecast error of the hold-out (`etsHoldout` trailing points forecast ahead from the end of the training part without updating; `ets-validate.ts`), from the least-squares trend, invariant to scale, offset and sign, minimised over a fixed lattice of 25 (alpha, beta) pairs (`ets-search-map.ts`): beta 0.001 with 0.002, 0.1, 0.126, 0.25, 0.5, 0.75 and 0.9, then alpha - 0.001 and a few larger betas, among them (1/6, 1/12), (1/3, 1/6), (2/3, 1/6), (5/6, 1/12) and alpha 0.998 with 0.099, 0.249, 0.499, 0.749 and 0.899 (alpha 0.998 with the lowest beta is not a candidate). The pair that reproduces the error statistics STAT 4-7 of a series to the last digit (found by solving for it) is the lowest-cost pair of that lattice on every one of about 2100 non-seasonal probes: 491 search, 484 morphing, 136 spikes and steps, 392 rescaled or reversed, 209 recorded for large-beta pairs (series drawn so that the cost is far lowest there), 231 blending a drifting and a pair series, and 120 of 8 to 10 points (no hold-out, plain one-step error). A series of 4 to 6 points is extended to 7 with the points its starting trend uses before the one-step error is taken (the pair is then Excel's on all 40 recorded series of 4 to 7 points), and 3 points always report 0.1 and 0.099. What FORECAST.ETS.STAT reports is that pair's alpha always, and its beta unless Excel forecasts the last value plus the least-squares slope (alpha 1, beta 0): then STAT 2 says 0.001 while the error statistics still use the pair. The drift forecast itself is exact (alpha 1, beta 0 from the least-squares slope, equal to Excel to 1e-15 on all 440 drifting probes of the 742 non-seasonal probes whose lowest-cost pair has a large beta, `forecast-ets-drift.test.ts`; it is not a fit with a small beta, which is 3e-4 off), and a depth-3 tree on the hold-out shift, the Durbin-Watson of the linear fit and the pair's trend over the slope predicts the choice for 85% cross-validated against 83% for the rule below, which is kept. That choice is the only open point: pairs (0.1, 0.099), (0.998, 0.749), (0.998, 0.899), (1/6, 1/12) and mostly (0.25, 0.249), (0.9, 0.899), (2/3, 1/2), (0.75, 0.749) always drift, (1/3, 1/6) never, and for the others a series drifts when its hold-out mean is within 1.5 sd of its training mean and its slope is under 9.3 standard errors (83% of 643 mixed probes, 72% by the commonest outcome of each pair); R squared (74%), the cost ratio of the drift model to the pair, the pair's final trend against the slope, n, the hold-out size, the margin to the next pair, autocorrelations and Mann-Kendall (60 to 79%) do not separate them, and blending a drifting and a pair series in 20 steps flips the outcome where those statistics move smoothly. The alpha of Excel is therefore found on every probe, the error statistics on all of them, and 95% of the forecasts (the rest are the drift decision, worst 13%). Ruled out as objectives (best lattice agreement on about 1100 probes): one-step error of the whole series (44%) or of the last k points, k-step errors of the hold-out with training-only starting trend, absolute, relative and symmetric errors, rolling-origin multi-step errors, concentrated initial states, and a weighted mix of the one-step and hold-out costs; as search procedures (replayed on the recorded cost surfaces): Nelder-Mead from many starts, steps and tolerances (16% of alphas), hill climbing along the lattice from either end (51%), and an incumbent-with-tolerance walk fitted by random search (51%). What is left unexplained is listed above; with a season whose starting states are Excel's own (4 whole seasons, 5 and more, 4 seasons plus a partial one, 3 seasons plus a partial one and exactly 2 seasons, for seasons of 4 and more) the same hold-out cost is used over the 20 (alpha, beta, gamma) triples Excel is seen to report (its triple on 2307 of the 2319 recorded series; the same triples with 0.002 or 0.9 at the lowest beta and gamma added did worse on the first 700), on the series padded the way the starting trend pads it (2 seasons are extended to 3, and series up to 3 seasons plus ceil(m/2) points to that length) with the hold-out of the padded length: the unpadded series found it on 1790 of 2319, elsewhere the plain one-step error is kept because the starting states are not Excel's (the hold-out cost then chooses worse: season3-11 forecast error 8% against 1%). Tried and not adopted: snapping the continuous minimum to the lattice where the cost has several valleys (165 of 1416 probes: 56% against 39% for the lowest lattice value, but 29 fewer alphas on the 491 search probes), and choosing the forecast `last value + slope` by the cost of that drift model: 56 of 491 series forecast that way, 53 of them with a drift cost within 1.3 of the chosen cost, but 199 series that forecast normally are as close, so no threshold on that ratio predicts it (best 441 of 491 against 435 for never). Also different: Excel's starting states below 2 seasons, and seasons of 2 or 3 (the start trend without a season is exact for 3 to 16 points, 4 to 6 being the line through the data extended to 7 points by copies of early points moved along the slope, `shortSeriesTrend`; for seasonal series Excel's starting state is a fixed linear function of the data, recovered from its forecasts in `ets-init-excel.test.ts` and `ets-init-maps.test.ts`, and for 4 whole seasons or 5 and more it is known exactly, `ets-init-chain.ts`: the position states follow each other along m consecutive times, `s[t] = s[t-1] + P(t) - P(t-1) - B(t - floor(m/2))`, with P the mean of the first C-h seasons of a position (reading later seasons for t >= m) and B its half-split slope with h = floor(C/2), only the first 5 seasons being read, and the start trend is the least-squares slope of the series with those states removed; it reproduces Excel's forecasts at its own parameters to rounding error on about 1200 probe series of seasons 2 to 12, `ets-init-forced.test.ts`; 3 whole seasons plus up to ceil(m/2) + 1 points and exactly 2 seasons (seasons of 4 and more) are also exact, `ets-init-three.ts`: a blend of a forward and a backward chain from the reference position at time m with a slope-sum drift and a corner term, a trend fitted on the series padded to 3m + ceil(m/2) points, and 2 seasons extended to 3 by y[t-2m] + 2m times the dummy-regression slope (to rounding error on about 1100 more probe series of seasons 4 to 12); 4 seasons plus a partial one (`ets-init-four.ts`: the 4-season chain of the first 4m values plus a shifted template on the states of the first r positions) 3 seasons plus more than ceil(m/2) + 1 points up to 4 seasons (`ets-init-threeplus.ts`: the 3-season rule minus a shifted template on the first positions) and 2 seasons plus a partial one (the series extended to 3 seasons by y[t-2m] + 2m times the mean of the position slopes) are exact too for seasons of 4 and more (seasons of 2 and 3 from 6 points), and the lengths below 2 seasons remain approximate, up to 28%; backcasting, fixed-parameter passes, geometric-weight regressions, seasonal-dummy regression and classical decomposition were tried and ruled out), and seasonality detection on noise (autocorrelation first peak at 0.3 agrees on 113 of 126 recorded series, all noiseless ones; Excel also reports periods on a third of short white-noise series by an unknown rule: its period equals the lag of the largest autocorrelation on 6 of 10, but that statistic is as large on the series where it reports none, and the lowest hold-out cost of this engine's seasonal fit and the differenced autocorrelation do not separate them either; on 352 more designed series (`forecast-ets-detect.test.ts`) Excel's answer is identical for the negated, reversed, rescaled and shifted series (768 of 768), so it is not a model fit, and the period is n / k, rounded with halves down, for the Fourier frequency k with the largest periodogram ordinate of the detrended series on 66 of 77 noise series, but whether any period is reported is no threshold on that ordinate's share of the total, and a periodogram detector with a fitted threshold agrees on 384 of 463 series against 377 for the autocorrelation one, which is kept), see `forecast-ets-excel.test.ts`. Native fixtures cover
  AMORLINC, DB and DDB (`scripts/office/xlsx/record-xlsx-amorlinc.ps1`, `record-xlsx-depreciation.ps1`).

## Major work still required

1. Native chart text measurement, wrapping, spacing, title/legend placement and
   overall chart geometry, followed by wider screenshot/raster comparisons.
2. The Chart Format tab and the shared Format pane edit chart elements, series, axes and the
   legend, and the ChartEx families are drawn; full authoring coverage of axes, labels, effects
   and style/layout behavior, with native edit/export comparisons, remains open.
3. Expand the implemented SmartArt Styles/Change Colors catalogue, add run-level rich-text
   authoring in the text pane (it sets bold, italic and colours per line today), and improve unsupported/partial layouts and native typography/3D fidelity.
   Shared interpreted previews and admitted generated caches already cover uncached diagrams.
   A reordered Basic Block List keeps its new order in desktop Excel on open, resize and reopen.
4. Broader workbook save fidelity across structural edits, unsupported parts,
   drawings, tables, external links and metadata. The writer now keeps the original chart
   frame and its macro assignment on edits and carries unmodelled drawing siblings. A chart
   keeps its frame on ungrouping, and shared chart edits reuse the local package's frame.
   View > Assign Macro sets or clears a local procedure on a form button, picture, shape,
   connector or chart including PivotCharts. The assignment follows VBA editor module
   renames, including worksheet history. After consent, supported grouped members can run
   their individual actions and PivotChart field buttons still open filters. Ungroup to
   change a member's assignment. A macro of another workbook runs after the user has agreed to open
   that workbook and enabled its macros; the linked workbook is read-only. Group-level actions and ActiveX events are unavailable.
   Excel 16 reopened and saved edited assignments on a PivotChart, nested shape and
   connector with macros disabled. Standard module renames update supported local callbacks
   in custom ribbons on package save. Broader native checks remain open.
5. Grid/font/number-format/layout edge cases and native paginated printing.
   Home font commands and VBA `Range.Font` share the code that changes explicit rich-text
   fonts. Runs without their own font inherit the cell's change. Excel 16.0 build 20625
   reopened the editor's bold, size, family and theme colour examples. The command tests
   also cover shared undo and sparse selections (`xlsx/ui/commands/font.test.ts`).
   Page Layout view and Page Break Preview are implemented (page plan, rulers,
   header/footer editing, break and print-area dragging, saved in
   `sheetView/@view`); copy, cut and paste run through the same clipboard as Normal view, and
   each view keeps its own zoom (`zoomScaleNormal`, `zoomScalePageLayoutView`,
   `zoomScaleSheetLayoutView`), measured with Excel COM. Still missing there are
   native-printer metrics (printing goes through the browser).
6. Pivots beyond the bounded profiles. Supported and editable: label, value, Top 10 and Date
   Filters, date fields on the axes, filters on date group items, general calculated fields
   (`pivot/formula-fields.ts`), calculated items on ungrouped row and column fields (one or several
   fields, `pivot/calculated-items.ts`; only Sum value fields can be added beside them), and several PivotTables on one shared cache with slicers.
   Still read-only and preserved: calculated items on a grouped field, a date field or the
   report filter field; report captions in other languages;
   sparkline style galleries and
   individual source-range editing, Power Query execution, and the drawings the collaboration
   mapping does not share yet (ActiveX controls and other frames).
   Embedded XLSX, PPTX, DOCX and VSDX files travel with their icons or previews up to
   16 MiB per file and 4 MiB per PNG, JPEG or GIF, and 3D models likewise. See `docs/shared/collab.md` for the
   limits per sheet and how concurrent edits merge.
7. Wider formula and clipboard differential coverage. VBA execution, Office.js add-in runtime,
   Power Query and unsupported file formats also prevent whole-product parity.
   Embedded Office files can be copied, cut and pasted, several at once, within a workbook and
   between workbooks on one page (`edit/object-clipboard.ts`). The two-cell anchors in
   `edit/clipboard-object.test.ts` match an Excel 16 duplicate on a sheet with 14.5 pt rows.
   Excel can recalculate automatic row heights on open, so the measured size can vary with
   the default font. Copies between browser tabs or windows, and selections that mix these files
   with other drawings, remain open.
   Native Excel 16 workbook checks confirm that `COMPLEX` preserves tiny nonzero real and/or
   imaginary coefficients and uses fixed decimal text for fractions that fit its unsigned
   width. For complex operands, Excel 16 distinguishes logicals (`#VALUE!`), empty text
   (`#NUM!`), empty referenced cells (numeric zero), and existing cell errors. These checks
   do not cover every complex arithmetic function or ordinary numeric argument coercion.
   Explicit `i`/`j` suffixes must agree even on zero imaginary terms; native checks cover
   `IMSUM`, `IMPRODUCT`, `IMDIV` and `IMSUB`. Within a sum or product, suffix conflicts and operand
   errors are reported in order. `IMPRODUCT` treats blank cells inside referenced ranges as zero,
   including cells not stored in the sheet. Empty text is distinct from a blank cell.
   Excel 16 stops at the first running-product overflow with `#VALUE!`, irrespective of the
   operand type. A blank that comes before overflow zeroes the product; a later blank does not
   erase an error. Reopened workbooks verified this ordering for sparse and rectangular ranges.
   `IMREAL` and `IMAGINARY` reject text when either coefficient is outside the tested upper
   magnitude limit, without applying that text limit to worksheet numbers.
   `IMABS` validates textual coefficients before measuring their magnitude and treats accepted
   subnormal text coefficients as zero. Numeric operands can exceed the text-coefficient range,
   and two valid text coefficients can combine into a larger finite magnitude.
   Desktop checks for `IMDIV` also cover finite quotients at extreme scales and tiny nonzero
   coefficients, without extending that result to the rest of the complex functions.
   Saved and reopened Excel 16 workbooks verify `IMSUM` for intermediate overflow
   (`#VALUE!` when triggered by a text operand and `#NUM!` when triggered by a numeric operand),
   tiny coefficients, 15-digit text
   input precision, computed signed zero, numeric overflow, and sparse referenced ranges.
   Saved and reopened Excel 16 workbooks verify `IMSUB` for tiny nonzero coefficients, text
   precision, mixed suffixes, and overflow that affects only one result coefficient.
8. Filter and sort. The sheet AutoFilter header cells have a drop-down (`grid/filter-buttons.ts`,
   `grid/filter-menu.ts`): Sort, Clear Filter From, Filter by Color (cell fill and font),
   Text / Number / Date Filters with the Custom AutoFilter and Top 10 dialogs, Above and Below
   Average, the date periods, a search box and the value checklist with (Select All) and
   (Blanks). Value lists with date groups, custom (with wildcards), top 10, dynamic and colour
   criteria are modelled (`AutoFilterColumn`), read, written and evaluated to hide rows
   (`filter-criteria.ts`); icon criteria are evaluated when the sheet's conditional formats
   supply the icon. Table header rows get the same drop-down (undoable table column
   filtering), dates list as a year / month / day tree, Filter by Cell Icon is offered, and the
   colour list includes fill and font colours that come only from conditional formats
   (`filter-menu-remainders.test.ts`). Data > Sort
   has Sort On cell values, cell colour, font colour and conditional-format icon (On Top / On
   Bottom, or On Left / On Right), Order A to Z / Z to A / Custom List (the four built-in
   weekday and month lists or a list typed in the dialog), and Options for case sensitivity
   (lower case first) and left-to-right sorting (`edit/sort.ts`, `edit/sort-keys.ts`,
   `edit/sort-choices.ts`, `sort-lists.ts`). The levels are saved as `sortState` (sheet or
   auto-filter: `sortBy`, `dxfId`, `iconSet`, `iconId`, `customList`, `caseSensitive`,
   `columnSort`) and round-trip, a table's sort in its own part (`table.sortState`, patched into
   `xl/tables/tableN.xml`). Data > Reapply re-runs the saved sort (table, filter or sheet) and
   the filter criteria (`edit/sort-reapply.ts`); row and column inserts and deletes move the saved
   sort's references (`edit/shift-sort-states.ts`, measured against Excel). Deleting all data
   rows under a surviving table header keeps one blank row and narrows the table's sort keys
   to that row. Partial header deletion is refused. The expected sort is recorded in
   `excel-structural-shifts.json`. Native reopen, totals and adjacent content need comparison.
   File > Options >
   Advanced > Edit Custom Lists adds, edits, deletes and imports lists from cells
   (`backstage/options-custom-lists.ts`). Custom lists persist in browser localStorage
   (`dialogs/custom-lists.ts`, session memory when it is blocked) unless the host stores them
   (`customization.customLists`).
   Sorting on cell colour (direct, tinted theme and conditional-format fills), font colour and
   icon, On Top and On Bottom, alone or with further levels, gives the row order Excel 16 gives
   (`edit/sort-colors-excel.test.ts`, recorded by `scripts/office/xlsx/record-xlsx-sort-colors.ps1`;
   Excel's sort formats pair `fgColor` with an automatic `bgColor`, read as the fill since
   2026-12-05, and a tinted theme fill matches the RGB Excel saved within the measured tint error).
   A colour level picked from a tinted theme colour is saved as our resolved RGB, up to 3 steps off
   Excel's. Excel 16 recordings cover value, custom-list and left-to-right sorts, hidden columns
   and mixed-type filters (`edit/behaviour-excel.test.ts`).

   Worksheet AutoFilter literal equality and blank tests use formatted text without surrounding
   ASCII spaces. Wildcards match text cells. Numeric comparisons and Does Not Equal use typed
   values, so `<>10` keeps a text reading `10` and `<>#N/A` keeps a text reading `#N/A`.
   The date picker saves one or two days joined by Or as calendar groups. A day in a mixed
   condition uses its first displayed date label, preserving an existing label on reopen.
   Year, month and day groups in Excel's `xlrd2` extension also load when the list contains
   only calendar groups. Excel 16.0 build 20625, 2027-01-01
   (`edit/filter-display-excel.test.ts`, `write/filter-date-groups-excel.test.ts`,
   `src/ui/src/xlsx/dialogs/custom-autofilter.test.ts`, `e2e/xlsx/filter-dropdown.spec.ts`).

   One saved hidden bit covers both filtering and manual hiding. A hidden row that matches the
   criteria stays hidden on Reapply and Clear in the editor. Excel showed a manually hidden match
   on Reapply in the recorded workbook. If the original visibility and saved criteria disagree,
   the editor can still mistake a filtered row for a manually hidden one. Two observed causes
   are a COM filter on the error `#NAME?` saved as an unescaped wildcard and a short date stored
   as built-in format 14 (`yyyy-mm-dd` on the recorded machine and `m/d/yyyy` in the filter).

9. Functions. 523 functions are implemented (`docs/xlsx/functions.md`). The 14 external
   integrations (`CUBEKPIMEMBER`, `CUBEMEMBER`, `CUBEMEMBERPROPERTY`, `CUBERANKEDMEMBER`,
   `CUBESET`, `CUBESETCOUNT`, `CUBEVALUE`, `WEBSERVICE`, `STOCKHISTORY`, `RTD`, `IMAGE`,
   `COPILOT`, `TRANSLATE` and `DETECTLANGUAGE`) execute through opt-in host-supplied providers on
   `CalcEngineOptions` (`formula/providers.ts`, plus `createMemoryCubeProvider` for local OLAP
   cubes). Core makes zero network requests: without a configured provider, cached results survive
   initial loading and newly entered formulas return `#NAME?`. Native Excel 16 checks
   confirm that negative occurrences in `TEXTBEFORE` and `TEXTAFTER` scan from
   the right and skip overlaps in that direction. These functions round occurrences down,
   require the match flags to be 0 or 1 after truncation, and distinguish an omitted slot
   from a blank worksheet cell. For nonempty delimiters, an explicit positive or negative
   occurrence beyond the possible starting positions of the shortest delimiter returns
   `#VALUE!`. If no delimiter is short enough to fit, an omitted occurrence returns the
   fallback or `#N/A` even with end matching enabled. An empty delimiter, including one in
   a delimiter array, takes precedence over the input-length limit. In Excel 16, an empty
   delimiter on text of one UTF-16 code unit matches at its end in either search direction.
   Fallback values return as text unless they are errors. In insensitive delimiter searches,
   dotted capital I matches plain
   I or i without adding a combining dot or moving source positions. Native Excel 16
   also folds capital Greek sigma according to the following character, so a standalone
   capital sigma delimiter matches final sigma rather than medial sigma. Capital sharp S
   and the ohm, kelvin and angstrom signs stay distinct from their corresponding ordinary
   letters. The tested Cherokee, Georgian, Coptic, Glagolitic and supplementary
   script pairs also remain distinct in insensitive mode. Delimiter offsets still
   index the original UTF-16 text. Other Unicode case equivalences are not fully
   matched. In two-dimensional
   `TEXTSPLIT`, the first
   delimiter wins across axes, a column delimiter wins a tie at the same position, and
   the longest wins within one axis. With `ignore_empty` enabled, rows with no remaining
   cells are omitted; an empty spill returns `#CALC!`. Empty input and explicit empty
   delimiters return `#VALUE!`. `ignore_empty` uses logical coercion, and `match_mode`
   must truncate to 0 or 1. Saved string spill cells use Excel’s
   formula result type rather than shared-string indices. Excel 16 validates a supplied
   fourth argument to `SUBSTITUTE` even when its search text is empty. After truncation,
   numeric occurrences must be from 1 to 2,147,483,646; logicals are rejected.
   `FIND`, `FINDB`, `SEARCH` and `SEARCHB` truncate the optional start position before
   checking bounds. With an empty search string, `FIND` and `FINDB` accept the position
   just after the end; `SEARCH` and `SEARCHB` still require a position within the text.
   `FILTERXML`, `INFO`, `ASC`, `DBCS`,
   `JIS`, `PHONETIC` and `EUROCONVERT` are implemented locally.
10. Data tools and auditing (View > Split is implemented: `layout/split.ts`, `SheetView.split`):
    Flash Fill, Subtotal, Consolidate and Advanced filter are wired on the Data tab (`src/ui/src/xlsx/ribbon/tabs/formulas-data.ts`) with their dialogs and undo. Formula auditing (Trace
    Precedents and Dependents, Remove Arrows, Evaluate Formula with Step In and Step Out, Error
    Checking and the Watch Window) exists. Tracing follows `OFFSET` and `INDIRECT` targets
    (`audit/audit-parity.test.ts`). Error Checking covers all nine rules, including two-digit text
    years and list data validation (`audit/error-check.ts`); formula cells with an error value
    show a green-triangle mark. Text to Columns splits at delimiters or typed fixed-width break
    positions (no per-column data format step). Page Layout > Themes, Colors, Fonts and Effects
    apply built-in Office presets undoably (`edit/theme.ts`, `theme-presets.ts`,
    `drawingml/theme-effect-presets.ts`); Grunge Texture, whose effect scheme uses a picture fill,
    is not offered.
11. File format. `.xlsb` is read through the lazy `ooxml-core/xlsx/xlsb` subpath ([MS-XLSB];
    checked against the same workbook saved by Excel 16 as `.xlsx`): cells, shared and rich
    strings, formulas decoded from their tokens (shared and array formulas included), styles,
    number formats, merges, sizes, names, sheet visibility, hyperlinks, notes, views, protection
    and page setup. Save As can keep a binary copy for supported cell, style, view,
    dimension, calculation and VBA changes. The writer requires a unique owner for each
    changed part, including a sheet index or shared string table. A binary copy can update
    local VML form button assignments and supported DrawingML actions.
    Conflicting button assignments, separate control properties and ActiveX edits are refused.
    The binary writer can
    insert, change or clear ordinary formulas. It removes the workbook's optional
    `calcChain.bin` on a formula edit if the cache is unambiguous and has no other owners.
    A relocated cache also needs the standard BIFF12 chain records. Excel 16 recalculated
    both edited copies with the cache moved to a subfolder or outside the workbook folder.
    New expressions require a cached scalar result. They support constants, arithmetic,
    comparisons, cell references, ranges and whole rows or columns in aggregates such
    as SUM and selected functions such as ABS and ROUND. References to other worksheets
    reuse or append local `BrtExternSheet` entries. A reference spanning multiple
    tabs requires an aggregate and a range of readable worksheets. The writer refuses
    external workbook references, grouped formulas and edits to formulas inside tables.
    Excel 16 reopened, recalculated and saved four copies covering the first link in a
    workbook, new and existing links to sheets and sheet ranges, quoted names and a
    later index block anchored at a row header. Other native comparisons
    remain open. Unsupported edits need a
    separate converted copy. Conversion can omit unsupported features and use cached results
    for formulas that cannot be decoded. Keep the original file.

    OpenDocument import and export support `.ods` and flat `.fods`. Use `saveFlatOds` from
    `ooxml-core/xlsx/ods` or `saveWorkbook(book, 'fods')` to produce one XML file.
    File > Save As offers flat XML as a separate copy. Both writers cover selected
    validation rules, conditional formats, charts, pictures (turned, mirrored and cropped ones too),
    basic shapes (turned ones too), straight and elbow connectors with arrowheads and dashes,
    pivot reports, filters, groups, protection and print settings. The ODS path keeps
    Excel-compatible repeated print rows and columns as sheet-scoped print titles.
    Passwords from other formats, VBA projects,
    add-in behavior and other named sheet views do not transfer. The writer reports losses
    through `onLoss`. These conversions still need native comparisons.

    A SpreadsheetML save keeps the loaded `calcPr` and writes `fullCalcOnLoad="1"` only when a
    cached formula result may be stale (no cached value, or an edit not recalculated), so Excel
    recalculates those workbooks on open. x14 data validation is modelled and editable, including
    lists over another sheet. Excel rich-data parts and value metadata are kept byte-for-byte
    through unedited saves. The grid shows bounded PNG, JPEG and GIF in-cell pictures, including
    insertion, conversion to and from floating pictures, and alt text. IMAGE() displays raster
    results through an opt-in host HTTPS fetcher and returns `#BLOCKED!` without one, following
    [Excel's documented response to blocked images](https://support.microsoft.com/en-us/excel/functions/image-function).
    Cached linked entities have an icon and a read-only card for scalar fields. `FIELDVALUE` and dot
    access can read these fields from a single linked data cell. Gaps include linked-data refresh,
    nested card layouts and fields, and additional raster formats (Insert Picture also accepts BMP
    and WebP, whose in-cell display is not yet verified). Calculated IMAGE() pictures survive
    local undo. Saving or sharing the workbook carries the formula and its scalar fallback. Peers
    and reopened workbooks need a provider to recalculate the picture.
    Phonetic guides (`rPh`) are read and written with their string
    but not displayed, edited or copied,
    Power Query (M) scripts are carried verbatim and never run (connections and query tables are
    listed, edited and refreshed with host-supplied data, and Edit Links changes, updates and breaks
    external workbook links; see the connections item of the checklist). The Sheet Views
    dialog manages supported named views, also while a workbook is shared (each user has their own
    view of the shared list), including colour and icon filters. ActiveX controls are drawn
    from their saved picture and never run.

12. Ribbon. Insert offers a preset Shapes gallery, editable text boxes, Equation, New Note, and
    Header & Footer. Recommended Charts is available through the Charts group when the ribbon
    folds it. Equation inserts a text box with Office Math and a linear text fallback.
    Edit Equation opens the LaTeX editor for a selected equation text box. Selecting a group
    lists its equations. Double-clicking an equation or choosing its text box in the Selection
    Pane targets that box, even in a nested group. Supported equations render as MathML on
    the grid. The editor preserves adjacent runs and updates the matching fallback text,
    refusing edits that cannot identify a matching run in a fallback branch.
    Header & Footer opens the inline editor in Page
    Layout view. PivotChart can create a clustered column chart from a worksheet range, Excel
    table or existing worksheet PivotTable. Chart Design > Field Buttons toggles all buttons or
    just the report filter, axis, legend or value buttons. Value buttons include calculated
    measures. Excel 16 reopened five edited workbooks with the expected field button settings,
    including a chart originally saved with every role hidden. Field buttons open PivotTable
    controls. For supported worksheet PivotTables, refresh updates single plots and 2-D
    combinations of column, horizontal bar, line, area, radar, pie (including pie of pie
    and bar of pie) and doughnut plots. With the same number of series, refresh matches
    captions first, then maps renamed series in global index order to keep each plot and
    axis. As in Excel, a change in series count resets the chart to the first plot type.
    Excel 16 reopened and refreshed 15 edited workbooks covering series changes, plot
    types and multilevel row fields. Ordinary charts and PivotCharts show parent labels in
    separate rows or columns on category axes, in the header of a data table and in print.
    Small charts leave out the outermost levels first. 3-D and radar charts, and axes that switch
    multi-level labels off, use the full path in one label. Copying a sheet keeps the plotted
    PivotChart labels even when the report includes subtotals. The worksheet may omit or
    reorient overlays outside column, line and area combinations. The workbook keeps the
    separate levels and plot types. Deleting the PivotTable keeps
    cached values and converts multilevel categories to joined labels. Combinations
    with ambiguous captions or indices, missing required caches, unsupported plot types
    or more than 128 series or 50,000 data points still refuse refresh.
    Recommended PivotTables previews at most four sampled reports, including year and month
    grouping for date columns. Page Layout offers fit width and height, percentage
    scaling, Print Titles, and local worksheet background pictures. Arrange offers drawing
    stacking, a Selection Pane, alignment, Group, Ungroup and Regroup for any mix of shapes,
    text boxes, pictures, charts and groups (nested groups included), and rotation, flipping
    and visibility controls. Rotation and flip follow Excel: pictures, shapes and groups turn,
    charts and any group holding a chart do not. Charts, SmartArt and kept frames can be hidden.
    Icons in a group keep their Graphics Fill and follow changes to the workbook theme.
    The Selection Pane lists a group's items and orders them inside the group. A chart inside a
    turned or flipped group is not drawn in PDF export (reported as omitted), a regrouped nested group loses its own effects, and hiding or turning form controls, slicers,
    ink, 3-D models and embedded objects, and hiding single group items, remain open.
    The PivotTable Analyze and Design tabs appear inside editable
    worksheet reports. Analyze reuses the grouping, field settings, filter and chart dialogs and
    adds rename, same-sheet move, source changes, Refresh All, Clear, Select, and the current
    filter connections list. Field List toggles the docked PivotTable Fields pane (checklist, four areas, drag and drop,
    menus, keyboard moves, Defer Layout Update); it needs one row and one value field and a single
    report filter field, does not group dates automatically and has no drag-out to remove. Value
    Field Settings carry a Number Format button: the format reaches every cell of the value body as
    Excel lays it out. Design edits
    subtotals, independent grand totals, report layout, repeated labels, uniform blank lines and
    built-in style flags. The grid uses theme-based previews of built-in styles. Outer-field
    expand and collapse work with Values on columns. Per-item expansion, grid drill buttons,
    OLAP drill, a persistent field list, editing shared filter connections and cross-sheet moves
    remain open. Picture Format appears for raster
    pictures and offers brightness and contrast, grayscale, local replacement, PNG and JPEG
    compression in a browser worker, reset, frame styles, solid borders, drop shadow, alt text,
    crop, and size.
    Shape Format offers the preset Shapes gallery, Change Shape, Text Box, theme-accent styles,
    solid fill and outline, drop shadow, alt text, and size. Its WordArt controls edit every
    shape whose letters are styled as WordArt. Both tabs reuse Arrange. Artistic Effects is offered for pictures with a
    baked image cache; artistic effects for other pictures, background removal authoring,
    additional Office styles and effects, and ordinary shape text effects remain open. Draw and
    Chart Format are registered tabs. Review has the full Notes menu (New, Edit, Delete, Previous, Next,
    Show/Hide, Show All, Convert to Comments; Show/Hide is a view setting that is not saved), a
    Check Accessibility pane (`audit/accessibility-check.ts`: missing alt text, tables without a
    header row, merged cells, default sheet names, text contrast under 4.5:1, unclear link text,
    hidden sheets and reading order, with go-to and some fixes; the rule set approximates Excel's and
    was not compared with it), and Spelling (F7), Thesaurus and Translate that run only through
    host-supplied providers (`customization.proofing`, `src/core/embedding/proofing.ts`) and are disabled
    with a reason without one. Convert to Comments was saved and reopened by Excel 16 (COM:
    `CommentsThreaded.Count` 2, `Comments.Count` 0); Excel's own command is not reachable through
    COM, so its output was not compared. File > Close prompts before discarding changes, File >
    Account shows a host profile (`customization.account`) and the Help tab shows Help, Training
    and Feedback only when the host gives links (`customization.help`). View > Window (New Window,
    Arrange All, Split, Hide, Unhide, View Side by Side, Synchronous Scrolling, Reset Window
    Position, Switch Windows) works for the windows of one workbook; only the first window is saved and shared. View > Macros lists procedures and offers to run them
    after Enable Content. See [VBA in the editors](../../shared/vba.md#vba-in-the-editors).

The Excel 16.0 fixture `excel-equation-native.xlsx` was saved using the documented
`CommandBars.ExecuteMso("EquationInsertNew")` automation call. Its drawing uses a one-cell
anchor, `mc:Choice Requires="a14"` containing `xdr:sp/xdr:txBody/a:p/a14:m/m:oMathPara`, and
an `mc:Fallback` text box with a plain DrawingML run. Excel 16.0 reopened an inserted fraction
and an edited native text box and kept the structured equations when it saved both workbooks.
Excel 16.0 also grouped two native equation boxes with a rectangle in a nested group. It
reopened and re-saved all three versions after edits to the group, ungrouping and regrouping.
Both Office Math branches and their edited fallback text survived those saves.
[DrawingML Math](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/a2d24a62-1cc5-4079-8196-acd517dbfb61)

Insert > WordArt creates an editable worksheet drawing. The picker offers 30
fill, outline and shadow styles and 40 text transforms. Excel retains the
editable text, shadow and transform on re-save. The dialog also edits gradients of up to ten
plain or theme-coloured stops, and a transform's adjustments have handles in the dialog and on the
sheet. WordArt made in Excel is read from its own text runs (`office-word-art.ts`), shown by the
same dialog, and changed in place (`edit/office-word-art.ts`): an edit writes only what differs, on
every run, and keeps fonts, sizes, outline widths and dashes, shadow offsets, gradient paths and
tiles, and unknown markup. A path gradient of the `rect` or `shape` kind is drawn as an ellipse, an
outline gradient in its first colour, and a pattern or picture fill of the letters is kept but not
drawn. The grid bends the letters of the transforms with two curves; the arch family, and every
transform in PDF export, sets them along a path.

Excel 16.0 build 20625 opened a workbook created with these Picture Format and Shape Format
edits through `Workbooks.Open` in read-only mode. Excel reported two shapes, read the shape's
red fill (`Fill.ForeColor.RGB = 255`) and the picture's alternative text, and produced no
repair log. The workbook was closed without saving.

## Completion criteria

Parity remains an active objective. Each feature needs evidence for import,
rendering, editing, undo/redo, save/reopen in Excel and the actual UI workflow,
using representative native fixtures and explicit unsupported cases. Visual
parity needs measured geometry and raster comparisons, not just matching XML
or SVG attributes. Full parity cannot be declared while any required feature
is missing, unverified or covered only by a narrower comparison.
