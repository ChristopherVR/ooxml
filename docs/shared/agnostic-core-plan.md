# Plan: making ooxml-core format-agnostic

Everything that is not specific to one Office format lives in a format-neutral area (`drawingml`,
`diagram`, `chart`, `geometry`, `color`, `math`, `text`, `xml`, `opc`, `collab`, `automation`,
`embedding`, `pdf`, `ai`) with a neutral public model, and `docx`, `xlsx`, `pptx` and `visio` act as
thin adapters over it.

The initial wave-by-wave extraction plan (steps 1–5, coupling surveys from October 2026, and the
superseded shared-UI package proposal) is complete and was removed; the full history remains in git
(`git log -- docs/shared/agnostic-core-plan.md`). This page keeps the active migration references: step
labels cited in code comments, parity harnesses, the `pptx` strictness and XML-model inventory,
and ownership boundaries. For current priorities and open gaps, see [roadmap.md](../project/roadmap.md) and
[parity-checklist.md](../project/parity-checklist.md).

## Step labels (cited in code comments)

- **Charts (`C1`–`C6`):** `C1` neutral edit operations/intents over `ChartSpace` (done for classic
  families); `C2` Excel as a client of C1 (done); `C3` pptx saves through the shared writer
  (admitted families done, remaining object-tree fallbacks tracked in `parity-checklist.md`); `C4`
  `PptxChartData` as a compatibility adapter (shared projections done); `C5` ChartEx model, writer,
  edits and consumers (admitted families done, secondary axes / per-element text styling open);
  `C6` Word and Visio chart editing (done for Word and inserted Visio charts).
- **Chart UI (`U1`–`U5`):** `U1` shared `office-ui-chart-format-pane` (done); `U2` product
  mounting (implemented with product limits); `U3` shared `office-ui-chart-data-sheet` (done); `U4`
  shared `office-ui-chart-picker` (done); `U5` shared chart design galleries (done).
- **SmartArt (`S1`–`S5`):** `S1` neutral DrawingML text model (`drawingml/text-model.ts`, done);
  `S2` generic node text projection in `diagram/text` (done); `S3` neutral drawing view and edit
  operations (done); `S4` part writers in `diagram/write` (done for data parts; layout fidelity
  open); `S5` Word and Excel SmartArt editing with shared UI (done).

## Parity harnesses

| Harness                           | What it proves                                                   | Where                                                             |
| --------------------------------- | ---------------------------------------------------------------- | ----------------------------------------------------------------- |
| Chart neutral parity (2026-10-08) | pptx object tree and neutral parser agree on 74 classic parts    | `pptx/__tests__/integration/chart-neutral-parity.test.ts`         |
| Chart neutral edit parity (C1)    | nine edits both ways on four charts agree                        | `chart-neutral-edit-parity.test.ts`                               |
| Chart save parity (C3)            | 13 edits on 75 parts saved both ways                             | `chart-save-parity.test.ts`                                       |
| Chart ChartEx parity (C5)         | every committed chartex part agrees                              | `chart-ex-neutral-parity.test.ts`                                 |
| ChartEx save parity (C5)          | nine edits on 15 chartex parts                                   | `chart-ex-save-parity.test.ts`                                    |
| Excel chart save parity (C2)      | 26 edit kinds on 109 classic parts                               | `xlsx/write/chart-save-parity-*.test.ts`                          |
| SmartArt text parity (S1)         | every text body of the committed fixtures                        | `smartart-text-neutral-parity.test.ts`                            |
| SmartArt drawing parity (S3)      | 371 drawing parts, 3014 shapes                                   | `smartart-drawing-shape-neutral-parity.test.ts`                   |
| Choose walkers corpus (step 2)    | every walker over 353 layout definitions                         | `src/core/pptx/core/utils/smartart-choose-walkers-corpus.test.ts` |
| DrawingML colour and theme (3)    | 180,651 colour elements and 383 theme parts agree                | `drawingml-color-neutral-parity.test.ts`                          |
| DrawingML theme matrices (3)      | 383 format schemes, 72,747 style refs, 366 clrMaps, theme writes | `drawingml-theme-format-scheme-parity.test.ts`                    |

### 3.9 pptx strictness and the XML object model (inventory, 2026-11-16)

Strict since 2026-11-16: the whole pptx model and almost everything around it. The strict project
includes `pptx/core` (core/core, builders, utils, services, ppt, geometry, color, types, openxml and
the handler modules), `pptx/converter`, `pptx/cli`, `pptx/editor/ai`, `pptx/editor/loader`,
`pptx/ui`, `pptx/node`, `pptx/signature-node`, `pptx/smartart-layouts`, `pptx/test-support`,
`pptx/index.ts` and the two `pptx/merge-*.ts` files. `tsconfig.json` maps `ooxml-core/pptx` to
`pptx/index.ts`, as `tsconfig.pptx.json` does, so the editor modules resolve the model by its
package name. Still relaxed: `pptx/editor/render`, `pptx/automation` and the `pptx/__tests__`
integration suite, plus 197 test files elsewhere that `tsconfig.json` lists by name until their
remaining strict errors are fixed (they were never type-checked by the relaxed project either).

The way there was from the leaves inward. `pptx/core/core/types.ts` stopped being a hub once two
runtime classes' result types moved to the import-free `handler-result-types.ts`; geometry needed
`ensureArrayValue` from its leaf module instead of the `utils` barrel; and the runtime class chain
had to be clean before anything importing `pptx/index.ts` could move.

Measured by compiling every `src/core/pptx/**/*.ts` file under the strict base project (TypeScript
7.0.2): 7,883 errors at the start, 3,149 now, counted where they are reported. Everything
`pptx/index.ts` reaches compiles clean (it held 1,392 source errors).

| Directory            | Source errors | Test errors | Status                                   |
| -------------------- | ------------: | ----------: | ---------------------------------------- |
| `pptx/editor/render` |            70 |         581 | relaxed                                  |
| `pptx/automation`    |            15 |         254 | relaxed                                  |
| `pptx/__tests__`     |             0 |       1,287 | relaxed (integration suite and helpers)  |
| `pptx/core/core`     |             0 |         471 | strict; failing tests excluded by name   |
| `pptx/core/utils`    |             0 |         300 | strict; failing tests excluded by name   |
| `pptx/core/builders` |             0 |         152 | strict; failing tests excluded by name   |
| `pptx/converter`     |             0 |          10 | strict; failing tests excluded by name   |
| `pptx/core/ppt`      |             0 |           9 | strict; writer round-trip tests excluded |

The remaining source errors are the same kinds the model had: possibly-`undefined` reads in the
editor's collaboration and remap code, and automation tool parameters that zod parses with
`| undefined` on optional fields. Most remaining test errors are object-tree chains such as
`xml['p:sld']['p:cSld']` (TS7053) and fixtures typed narrower than the code they feed.

How the code was narrowed, so later work follows the same rules: optional fields the code clears on
purpose admit `undefined` (type-only); objects built for ole2's writer model or the text model set
only the fields that are present; reads the surrounding code keeps in range use geometry's `at()`,
which throws where the old code would have dereferenced `undefined`; required regex captures fall
back to `''` and bitwise byte reads to `0`, the values `undefined` produced; `Number.isFinite`
guards use the `isFiniteNumber` type guard (`units/finite.ts`); and tests use
`pptx/test-support/access.ts` (`at`, `must`, and `xmlFixture` for deliberately malformed trees).

What blocks moving the object trees onto the shared `xml` area:

- **The model stores trees.** `XmlObject` (`pptx/core/types/common.ts`) appears in about 600 source
  files and 164 times in `pptx/core/types` alone, as preservation fields (`rawXml`, `extLstXml`,
  `colorChoiceXml`, ...). The `pptx-viewer-json` serializer writes the model as it is
  (`converter/json/json-serializer.ts`), so replacing those fields with DOM nodes changes a
  persisted shape and needs a versioned migration, not a type swap.
- **Two parsing contracts.** `xml` is DOM (`parseXml` returns a `Document`); pptx code relies on
  fast-xml-parser's `@_` attribute keys, the single-object-or-array child duality and bare-string
  collapsed text. 108 source files import fast-xml-parser and 16 build parsers with their own
  options, so the behaviour differs per call site. Do not build an object-tree view over the DOM;
  each call site moves to neutral readers behind a parity test, as charts and SmartArt did.
- **Writers depend on tree order.** The save pipeline rebuilds parts with `XMLBuilder` and restores
  schema order afterwards (`merge-child-order.ts`, `core/utils/xml-reorder.ts`); a DOM writer keeps
  document order, so each writer needs a round-trip test before it switches.
- **Strictness and the tree type are the same work.** Most of the `noUncheckedIndexedAccess` errors
  above are accesses into the `XmlObject | XmlObject[] | string | undefined` union; a call site that
  moves to the neutral DOM readers loses those errors with it, so tightening a directory and moving
  its parsing onto `xml` are best done together.

## Risks

- **Two XML models for a long time.** Mitigation: neutral attribute readers and `PartHost` instead
  of a bridge; do not build an object-tree view over the DOM.
- **Behavioural drift in the pptx adapter.** Mitigation: add parity tests that parse the same part
  with both parsers on the committed decks before switching a pptx call site.
- **SmartArt regeneration has explicit limits.** Word and Excel use the shared neutral layout
  interpreter for uncached and edited diagrams, with an approximate fallback for unsupported or
  partial layouts. Admitted 2D results gain generated source caches; complex text, folding and
  spatial 3D decline cache generation. A change of node order or parentage restarts the
  presentation tree even when no cache is generated. Word and Excel both displayed the old
  order of a Basic Block List on open and resize when only the drawing had been regenerated.
  The [delivery ledger](../project/parity-done.md) records the desktop checks.
- **Strictness gap.** Code moved out of `pptx` into a neutral area must compile strict
  (`exactOptionalPropertyTypes`, `noUncheckedIndexedAccess`).
- **Bundles.** The pptx bundle inlines shared areas; check bundle size and that `diagram` and
  `chart` stay tree-shakeable.

## What stays format-specific

- `pptx`: slides, masters, layouts, notes, animation, transitions, presentation properties, the
  fluent builder SDK, converters, CLI, signatures, `a:tbl`, `p:graphicFrame` handling,
  SmartArt-to-slide-element decomposition, and the save pipeline that writes diagram parts into a
  presentation.
- `docx`: WordprocessingML (`w:p`, `w:r`, `w:tbl`, numbering, styles, revisions), anchor/inline/wrap
  host markup, and OPC wiring for diagrams and charts.
- `xlsx`: sheets, cells, formulas, the drawing anchor (`xdr:graphicFrame`) and the workbook's own
  chart and SmartArt hosts.
- Rendering code (three.js scenes, HTML painters, pptx chart view-models) is UI and stays in
  `src/ui`; the neutral SVG chart painter is the exception and lives in `chart/render`.
