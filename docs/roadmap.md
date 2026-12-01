# Roadmap

Where the project stands and what comes next. The repository layout and working agreements are in
the [repository README](../.github/README.md) and [AGENTS.md](../AGENTS.md). What the published
packages promise (public API, semver, deprecation, and Alpha/Beta/Stable labels) is in the
[stability policy](stability.md).

Open product and shared-layer gaps are tracked in one place: the
[Office parity checklist](parity-checklist.md). Cross-product performance work is tracked in the
[performance roadmap](perf-roadmap.md) (with CI limits in
[performance budgets](performance-budgets.md)).

## Done

- **Shared areas:** `xml`, `opc`, `units`, `color`, `geometry`, `drawingml`, `diagram` (SmartArt),
  `chart` (model, parser, writer and SVG painter), `digest`, `crypto` (package encryption), `math`,
  `text`, `i18n`, `ribbon`, `collab` (Yjs real-time collaboration), `teams`, `automation`,
  `embedding`, `pdf` and `ai`. `AGENTS.md` has the authoritative list.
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
  relaxed are `pptx/editor/render` (70 source errors), `pptx/automation` (15), `pptx/__tests__`, and
  197 excluded test files. Moving `pptx` off `XmlObject` onto the shared `xml` area goes alongside
  tightening those directories. See [agnostic-core-plan.md](agnostic-core-plan.md) section 3.9 for
  the measured inventory and blockers.
- **Write each binding's logic once:** presentation controllers, inspector field sections and the
  pptx tab row on `office-ui-ribbon` are shared across all five PowerPoint bindings. Next: table
  cell colour/fill pickers, docked Animation and Transition panes, and remaining per-binding state
  machines onto headless controllers in `ooxml-ui/pptx`.
- **Chart and SmartArt remaining families:**
  - Classic/ChartEx remaining gaps (object-tree fallbacks, geographic/Pareto creation, ChartEx
    secondary axes and per-element text styling, native acceptance for pie-of-pie/horizontal-bar/XY
    combo cases) — tracked in [parity-checklist.md](parity-checklist.md).
  - SmartArt layout placement fidelity and 3D pixel comparison (the writer admits 52 of 230 measured
    Office diagrams and matches Office within 1% in 27 of them).
- **Performance:** remaining per-product load, save, PDF export and UI scroll/render optimizations
  are listed in [perf-roadmap.md](perf-roadmap.md).
- **Less logic in the UI packages:** DOM-free pieces of `src/ui/src/docx` and `src/ui/src/pptx`
  continue moving into `src/core` areas over time.
