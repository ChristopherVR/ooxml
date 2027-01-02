# Roadmap

Where the project stands and what comes next. The repository layout and working agreements are in
the [repository README](../../.github/README.md) and [AGENTS.md](../../AGENTS.md). What the published
packages promise (public API, semver, deprecation, and Alpha/Beta/Stable labels) is in the
[stability policy](stability.md).

The [Office parity checklist](parity-checklist.md) tracks product and shared-layer gaps. This
roadmap tracks the remaining shared-area, chart, SmartArt and UI work, and the performance follow-ups. The [performance budgets](performance-budgets.md)
record the byte limits and tests that guard improvements.

## Done

- **Shared areas:** `xml`, `opc`, `units`, `color`, `geometry`, `drawingml`, `diagram` (SmartArt),
  `chart` (model, parser, writer and SVG painter), `digest`, `crypto` (package encryption), `math`,
  `text`, `i18n`, `ribbon`, `collab` (Yjs real-time collaboration), `teams`, `automation`,
  `embedding`, `pdf`, `email` (`.eml` and `.msg` import, PDF and HTML export), `vba` (the macro
  project model and the sandboxed run host) and `ai`. `AGENTS.md` has the authoritative list.
- **Formats as areas:** `docx`, `xlsx`, `pptx` and `visio`, each with its own parser and writer
  (Visio edits are bounded, and legacy `.vsd` is preview only).
- **Products:** the PowerPoint, Word, Excel, Visio and OpenTeams viewers and the shared `ooxml-ui`
  elements live in this repository and are released from one pipeline.
- **Shared editing and bindings:** one binding kit in `ooxml-ui/bindings`, PowerPoint headless
  controllers, source-backed chart admission and saves, interpreted Word/Excel SmartArt previews and
  generated 2D caches, shared SmartArt style/colour galleries, DrawingML outlines/effects/format
  schemes, advanced shared chart controls, and Word/Excel/PowerPoint ChartEx editing.

## Next

- **Finish the DrawingML consumer migration:** shared outlines, typed effect lists, theme format
  schemes with `phClr` substitution, pattern/picture fill codecs, colour/theme readers and writers,
  and paragraph/run/`a:bodyPr` codecs are live and pinned by corpus parity harnesses. Still to move:
  the pptx object-tree writers of run effects, fills and outlines onto the shared writers; painting
  the effect DAG members still listed in the parity checklist remains open.
- **One XML model and strict TypeScript in `pptx`:** the whole `pptx` model compiles strict; still
  relaxed are `pptx/editor/render`, `pptx/automation`, `pptx/__tests__` and the listed test files. Moving `pptx` off `XmlObject` onto the shared `xml` area goes alongside
  tightening those directories. See [agnostic-core-plan.md](../shared/agnostic-core-plan.md) section 3.9 for
  the measured inventory and blockers.
- **Write each binding's logic once:** presentation controllers, inspector field sections and the
  pptx tab row on `office-ui-ribbon` are shared across all five PowerPoint bindings. Next: table
  cell colour/fill pickers, docked Animation and Transition panes, and remaining per-binding state
  machines onto headless controllers in `ooxml-ui/pptx`.
- **Chart and SmartArt remaining families:**
  - Classic/ChartEx remaining gaps (object-tree fallbacks, geographic/Pareto creation, ChartEx
    secondary axes and per-element text styling, native acceptance for pie-of-pie/horizontal-bar/XY
    combo cases), tracked in [parity-checklist.md](parity-checklist.md).
  - SmartArt layout placement fidelity and 3D pixel comparison (the writer admits 52 of 230 measured
    Office diagrams and matches Office within 1% in 27 of them).
- **Less logic in the UI packages:** DOM-free pieces of `src/ui/src/docx` and `src/ui/src/pptx`
  continue moving into `src/core` areas over time.

## Excel: several windows on one workbook

View > Window opens further windows on the open workbook (`src/ui/src/xlsx/windows/`,
`src/core/xlsx/ui/window-views.ts`). How it is built, and what is left.

| State                                                     | Owner        | Undo                        | Shared room           | File                  |
| --------------------------------------------------------- | ------------ | --------------------------- | --------------------- | --------------------- |
| Cells, formats, structure, filters, hidden rows, drawings | The workbook | One history for all windows | Yes                   | Yes                   |
| Active tab, scroll, selection, zoom, mode                 | The window   | Never a step                | Presence of the focus | The first window only |
| Panes, gridlines, headings, zeros, formulas shown         | The window   | A step in the first window  | The first window only | The first window only |

- The first window keeps using `Worksheet.view` and `Workbook.activeSheet`, so files, rooms, undo
  steps and released editors see what they always saw. A further window holds a `SheetView` for each
  sheet in `SheetWindowViews`.
- Commands, the grid and the page views read the view through `sheetViewOf(ctx, sheet)` or
  `activeView(ctx)`, and change it through `viewEditsOf(ctx)`: the edit session for the first window,
  the window itself for another one. New code must do the same and never read `sheet.view` in the UI.
- One window has the focus. It is the live grid, and the ribbon, formula bar, sheet tabs and dialogs
  act on it. Every other window on screen is a second grid painted from its own state, without
  input; a press on it gives it the focus. A cell edit is committed before the focus moves.
- Inserting or deleting rows and columns moves the frozen panes of the other windows too
  (`WorkbookChange.shift`).

Left to do: read and write the further windows of a file (`Worksheet.windowViews` with their
`workbookView` entries), Page Layout in a window without the focus, and Synchronous Scrolling and
Reset Window Position as commands.

## Performance follow-ups

- **Word.** Extend editable XML reuse beyond plain-text saves. Reconcile reusable XML with
  changes to relationships, sections, and revision IDs before enabling it for formatted edits.
  Extend Print Layout page reuse to pages with drawings, tables, or running headers and footers,
  and batch selection measurements and updates.
- **Excel.** Carry whole unchanged worksheets when their shared strings, styles, metadata, and
  related parts can keep the same package references. The scalar cell writer already skips
  rebuilding unchanged cell XML across repeated saves.
- **PowerPoint.** Replace the compatibility XML parser after testing whitespace, namespaces,
  and sibling order across the deck corpus. Replace JSZip on open once the shared OPC layer can
  support editing and signature verification. Keep the stage and thumbnail rows mounted during
  drags and explicit thumbnail refreshes. Allow editing while media loads once history and URL
  cleanup can track that transition. Defer the symbol font and demo locales while preserving
  the synchronous, self-contained SVG export API.
- **Visio.** Extend page-scoped editing and scene refresh to more commands. Preserve drawing-wide
  formula and geometry limits when a worker reuses unchanged pages. Patch changed shapes on the
  active page and profile repeated shape normalization before adding another cache.
- **Shared packages.** Share more code between entry points that still bundle their own copies of
  chart, diagram, geometry, DrawingML, or OPC modules. Check download sizes and packed imports in
  both ESM and CommonJS before changing the remaining build boundaries.
