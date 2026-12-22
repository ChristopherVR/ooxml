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
  approximated effect DAG members remains open.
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

A design for View > Window (New Window, Switch Windows, Arrange All, View Side by Side). Nothing of
it is built, and the commands stay disabled.

**Where the view lives today.** Scroll position, zoom, view mode, frozen and split panes, gridlines,
headings, zeros, formulas and the saved selection are fields of `Worksheet.view`, and the active tab
is `Workbook.activeSheet`. The painter, the metrics, row autofit, cell text, the page views, the
status bar and the View, Page Layout and Formulas commands read them there. View edits go through
`EditSession`, so they are undo steps, and `collab/settings.ts` shares them. One `EditorContext`
holds one selection, one active sheet and one attached grid, and commands act on that context.

**What a window would own.**

| State                                                            | Owner        | Undo                          | Shared room                   | File                                    |
| ---------------------------------------------------------------- | ------------ | ----------------------------- | ----------------------------- | --------------------------------------- |
| Cells, formats, structure, filters, hidden rows, drawings        | The workbook | One history for all windows   | As today                      | As today                                |
| Active tab, scroll, selection, zoom, mode                        | The window   | Never a step                  | Only the presence of one user | `workbookView` and one `sheetView`      |
| Panes, gridlines, headings, zeros, formulas shown, right to left | The window   | A step tagged with its window | The first window only         | The same `sheetView` (`workbookViewId`) |

- `SheetView` stays the type, and the first window keeps using `Worksheet.view`, so files, rooms and
  released editors see what they see now. A further window holds a `SheetWindowView` for each sheet,
  read from and written to `Worksheet.windowViews`.
- Every reader takes the view as an argument (`viewOf(window, sheet)`) instead of reading
  `sheet.view`. That covers the layout functions, the grid, the page views and the commands.
- `EditSession` view methods take the window. An undo step names the window it belongs to; undoing it
  changes that window, or nothing once the window has closed. Inserting or deleting rows, columns or
  sheets moves the panes and selections of every window, as `shift-sheet.ts` does for one.
- Each window has its own `EditorContext` (selection, active sheet, grid) over the same session. The
  ribbon, formula bar, name box, dialogs and shortcuts follow the focused window. A cell edit in
  progress is committed before the focus changes window.
- A shared room carries the first window only. Presence shows the focused window's selection.

**Order of work.** First pass the view as an argument with one window and no visible change. Then
tag view edits with a window. Then New Window and Switch Windows, showing one window at a time, and
last Arrange All, View Side by Side and Synchronous Scrolling with several live grids.

**Why New Window and Switch Windows are not built first.** Even with one window shown at a time,
switching has to exchange `Worksheet.view` on every sheet. As an edit that would be an undo step and
would reach collaborators; outside the history, a later undo of a freeze or a split would put one
window's panes into the other, because a step restores the whole view. Both need the first two steps
above, which touch every view command and about twenty core modules.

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
