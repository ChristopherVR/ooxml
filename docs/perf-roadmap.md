# Performance roadmap

Results of the cross-product performance audit (PowerPoint, Excel, Visio, Word and the shared
core). Items marked **landed** are in the tree; the rest are measured, ranked and not started.
Baselines were taken on Node 24 / Bun 1.4 after commit `059d923d38`.

Benchmark scripts are not committed; recreate them from the workloads described per item
(generated large decks, workbooks, VSDX diagrams and DOCX files, plus the fixtures under
`src/core/*/__fixtures__` and `src/core/pptx/__tests__/fixtures`).

## Landed

- **xml**: `parseLiteDocument` / `parseReadOnlyXml` (single pass, namespaces, spans, limits,
  fallback to `parseXml`): 17x faster than `@xmldom` on a 764 KB worksheet.
- **opc**: `zip-archive.ts` (`indexZipArchive`, `inflateZipEntry`, `writeZipIncremental*`): raw
  compressed-entry passthrough, about 3x faster end to end on a 21 MB deck, 9x with a cached index.
  No format has been switched to it yet (see "Wire up" below).
- **chart / diagram / drawingml**: read-only chart parsing on the lite parser (8-10x),
  layout-definition LRU, parallel and de-duplicated SmartArt part loading (2-3x engine),
  gradient helpers moved into `drawingml` (re-exported from `chart`).
- **docx**: incremental layout eligibility, `definedProps`, fragment and table style
  de-duplication, paragraph and session caches (see the commit for the exact set).
- **xlsx**: criteria indexes and streaming aggregation, filter/sort without full recalculation,
  dynamic-array first-edit fix, fast `sheetData` reader, engine order reuse.

## Remaining, by product

### Word

1. Load on the lite parser with lazy mutable DOM (`parse.ts`), single-pass property readers,
   skip `storyFieldResults` when no `fldChar`; target 3-5x `loadDocx`.
2. Save: keep the mutated DOM across saves, lazy `docPr` / relationship id scans, diff-aware
   validation, `writeZipIncremental`; target 4-8x on saves 2..N.
3. Float convergence passes share one paragraph cache and skip unchanged prefix pages (3-4x
   for documents with floats and for PDF export).
4. PDF export: regex-free `num()`, reverse font/alpha maps, graphics-state tracking, coalesced
   text runs.
5. Print layout UI: page diffing instead of container rebuild, cached ribbon action lookups,
   batched selection reads/writes.

### Excel

1. Save: `writeZipIncremental` with the retained source index, skip unchanged sheets.
2. Compiled number-format fast paths and lazy conditional-format statistics.
3. Grid scroll: transform-only frames when the visible window is unchanged; cheaper cell view keys.
4. Verify the landed xlsx work against `bench-xlsx` style workloads and add work-count tests.

### PowerPoint

1. SmartArt load: skip `loadDiagram` unless pictures exist, pass preloaded part text (2-3x on
   SmartArt decks).
2. `fast-xml-parser`: set `jPath: false` (about 15% of parse), then a single-pass XmlObject parser.
3. `fingerprintSlide`: cache digests on first visit and share across slides (3-6x no-op saves).
4. First save: reuse load-time scans for structural ids, relationships and text statistics.
5. Replace JSZip with the shared zip archive for open and save.
6. UI: drag preview without full stage rebuild, incremental thumbnail rail, caches for custom
   geometry clip paths, skip SmartArt subtrees in `linkedContentView`.
7. Progressive media resolution in `loadPresentation`; lazy `.ppt`, schema, symbol font, locales.

### Visio

1. Edit round trip (about 970 ms): warm edit worker, re-parse only changed pages, drop the
   post-save re-open, load only the edited page DOMs.
2. Single-pass edit serializer; page-scoped, shared `indexCells`.
3. Write edited packages compressed (currently `STORE`, 27x larger than the input).
4. Incremental SVG patching in the canvas and a slimmer `renderText`.
5. Read path on the lite parser; `normalizeShapes` caches; allocation-free routing helpers.

### Bundles and workers

1. Stop each `ooxml-core` entry inlining private copies of `chart`, `diagram`, `geometry`,
   `drawingml`, `opc`; merge the pptx editor build into the pptx build.
2. Decouple `teams` from `xlsx`, `ooxml-ui/controls` from `chart` (now unblocked by the
   `drawingml` move: update the four `src/ui/src/form/gradient-*.ts` imports), and the pptx
   SmartArt layouts from the `diagram/builtin` copy.
3. Visio workers: lazy `emf-converter` in `edit-worker.ts`, one worker script.
4. Lower the limits in `scripts/perf-budgets.json` with `node scripts/perf-budgets.mjs update`
   after each win (the check fails when a limit is more than 10% above the measurement).

## Wire up (shared zip archive)

Switch `xlsx/write/package-writer.ts`, `docx/save.ts`, the pptx save pipeline and
`visio/edit-package.ts` to `writeZipIncremental`, falling back to JSZip when `indexZipArchive`
returns `null` (ZIP64, encrypted, unsupported methods).

## Verification checklist before release

`bun run typecheck`, `bun run test`, `bun run --cwd src/ui test`, `bun run build`,
`bun run test:package`, `node scripts/perf-budgets.mjs check`, `bun run verify --browser`.

## Note: unwired code

- `src/core/xlsx/read/sheet-data-fast.ts` (streaming `sheetData` reader) is written but not yet called from `worksheet.ts` and has no tests. Wire it with a `LiteDeclinedError` fallback and add parity tests before relying on it.
