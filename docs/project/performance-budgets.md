# Performance budgets

CI fails a change that makes the packages or the suite download more, or makes an engine do
more work, than its budget allows. This keeps the speed won in 2.0 from slipping back one
small change at a time. Every budget here is a byte count or a work count, so it measures
the same on a laptop and on a shared CI runner. Wall-clock timings are not budgets (see
[Timings](#timings)).

## Byte budgets

`node scripts/perf/perf-budgets.mjs check` measures these and compares them with the limits in
`scripts/perf/perf-budgets.json`:

| Budget                 | What it measures                                                                                                                                                                                                                                                                                 |
| ---------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `package/<entry>`      | Each published ESM entry point of `ooxml-core` and `ooxml-ui`: the entry file and every file it imports statically, gzipped, from `dist`. This is the measurement the `bundle-size` comment shows on a pull request.                                                                             |
| `suite/all javascript` | Every JavaScript file of the built suite site except the docs pages, gzipped. This is the number the 2.0 target of at most 9 MB applies to.                                                                                                                                                      |
| `suite/route/<screen>` | What one screen of the suite downloads: the gzipped JavaScript files Chromium requested from opening the page until no script was requested for 1.5 seconds. The screens are the start chooser, home, the four product landing pages, chat, New in Word, Excel, PowerPoint and Visio, and Teams. |

A screen is measured from the requests the browser makes, not from the chunk graph, because
the regressions that matter most are lazy imports: New loading the automation bundle, or a
ribbon loading the SmartArt definitions while it is built. A static graph cannot tell which
lazy import a screen takes. Every page except the start chooser skips the chooser, the way a
returning user does, and a page that throws fails the check.

The script builds the suite into a temporary directory itself, so it needs the core and
`ooxml-ui` builds (`bun run build`, then `bun run --cwd src/ui build`) and Playwright's Chromium
(`bun x playwright install chromium` in `e2e/a11y`). It also refuses build output that contains
the absolute path of the checkout, because such output differs from machine to machine and
would publish that path.

To diagnose a route regression, run `node scripts/perf/perf-budgets.mjs measure --asset-sizes`.
Each route lists the gzipped bytes charged to its requested assets, largest first. Add `--files`
to include the original filename lists as well. This changes the report, not the limits.

Add `--asset-sources` to trace those requested bundle files to the largest modules the bundler
rendered into each one. The report lists at most 12 checkout-relative sources per file and groups
other contributors separately. Rendered length helps find code to inspect; it is not a share of
the minified or gzipped bytes. Hand-authored files outside the bundle are not listed as chunks.
This report is not written into the built site.

### Limits

A limit is the measurement plus 3%, at least 1 KiB more, rounded up to a whole KiB. The check
fails when:

- a measurement is over its limit (a regression);
- a limit is more than 10% above what `update` would write for the current measurement, so a
  regression of that size would pass unseen (lower it to keep the win);
- a measurement has no limit (a new entry point or screen), or a limit has no measurement (one
  was removed).

### Shared areas are counted in every entry that loads them

A package budget follows an entry's relative imports and its imports of the package's own entries
(`import ... from 'ooxml-core/geometry'`), each file once, so it is what a consumer that loads only
that entry downloads. An ESM bundle takes the geometry preset shape data and the SmartArt engine
from their published entries instead of inlining a private copy
(`src/core/scripts/shared-area-entries.ts`; only the `geometry` and `diagram` areas, also for the
root entry), so a host that loads several products downloads each once (the suite goes further,
see below). A single entry that loads one of them (`docx`, `pptx`, `xlsx`) pays for the
whole entry of the area, which carries its own copies of the small `xml`, `opc` and `drawingml` code.
Redirected files are the ones the area index re-exports, with `export *` or by name. When you add an
area to the list, check the suite screens that load only a small part of it (Visio, Teams): a bundler
keeps every export any importer uses, so a flat entry shared with a big consumer can make those
screens heavier, which is why `chart` is not on the list yet. `bun run build` fails when a bundle
imports a name an entry does not export, or a default import from one
(`scripts/checks/check-area-entry-imports.mjs`).

An entry that is built without splitting (`docx/ui`, `docx/layout`, `chart` and most small ones)
has no other file for a module behind an `import()`. esbuild then wraps that module, and all it
imports, in functions that run on first use, also when only a barrel mentions the `import()` and the
bundle drops it. `src/core/scripts/static-inner-imports.ts` keeps those imports static. Give the
module a file of its own (an `external` in a build plugin, like Word's chart painter) when it should
download later.

### Two things to look for first

Most growth on a screen came from one of two causes, and neither shows in the size of a change:

- A constant or a small helper that stands in a module importing an engine. Excel's list of carried
  parts named the content type of an extended chart, which brought the chart writer and JSZip to
  every new workbook (59 KB). Give the helper a module of its own and let the heavy one re-export it.
- A block of data that every document downloads, or that holds the same text more than once.

### The suite compiles the packages from source

The suite does not load the published bundles. `scripts/suite/bundle-suite.mjs` resolves every
`ooxml-core` and `ooxml-ui` import to its source module (`scripts/suite/suite-source.mjs`), so the
whole application is one module graph and each module is in exactly one chunk: the `xml`, `opc`,
`drawingml` and `chart` code the published entries each inline is downloaded once. The same module
repeats what the packages' own builds do with plugins: the core's `#xpath-runtime`,
`#inkml-runtime` and `#embedded-workbook-chart` imports, Excel's command dictionaries projected per
language, and component styles (`./x.css?raw`) imported as text, minified. A new plugin in
`src/core/tsup.config.ts` or `src/ui/tsup.config.ts` that changes what a module contains (not
only how entries are split) needs its counterpart there.

The module workers (`new Worker(new URL('./x.js', import.meta.url))`) are entries of the same build
(`scripts/suite/suite-workers.mjs`), so a worker loads the chunks the page already has instead of
a private copy of the workbook model, the Visio parser or the image decoders. Chunks a worker loads
preload nothing for their dynamic imports, since the preload helper needs a document.

The suite first builds in memory without minifying or writing files. The resulting import
graph shows which helpers each page, editor or worker actually loads. For each helper,
`scripts/suite/suite-shared-chunks.mjs` follows every path from an entry up to the first
request for that helper. Two helpers can share a file when those first requests always
coincide. For instance, a dialog can use a helper already loaded by its editor. Opening that
dialog directly from Home would give it another way to load the helper and may split the group.
The planner leaves named entries, import targets, virtual modules and groups that would
introduce an import cycle alone. A fresh production build applies the groups and reports
module sizes from the files it emits. This costs a second build pass. Check editor requests
with `scripts/suite/suite-requests-check.mjs` and measure bytes with the budget commands above.

Shared chunks are named by their hash, which keeps the lists of files a dynamic import preloads
short, and the assistant's automation bundle is imported through a chunk of its own that holds its
list (`scripts/suite/suite-chunks.mjs`), as are the PowerPoint and Excel functions its operations
call (`viewers/office-suite/src/ai-engines.js`), so the chat screen does not download the names of
the engines' files. The merges a OneDrive conflict needs load the same way
(`viewers/office-suite/src/merge-engines.js`), as does the conversion of an old or binary Excel file
(`viewers/office-suite/src/xlsb-import.js`), which keeps their lists off the start screen.

### When CI runs them

The `perf-budgets` job runs whenever the plan's `budgets` flag is set (`scripts/ci/ci-plan.mjs`):
a change to shipped code in `src/core` or `src/ui`, to `viewers/office-suite`, to the PowerPoint
viewer packages the suite compiles in, to the suite shell in `site/` (not its docs), or to the
budget and suite build scripts. Tests and docs do not run it. The nightly full run always does.
`bun run verify --browser` runs it locally.

### Changing a budget on purpose

1. Build the core and `ooxml-ui`, then run `node scripts/perf/perf-budgets.mjs measure --files` to
   see each number and the files every screen requested. Compare the lists with a run on the
   base commit to find what a screen started loading.
2. If the growth is a regression, fix it in the code.
3. If it is deliberate (a feature that has to load on that screen), or the code got smaller,
   run `node scripts/perf/perf-budgets.mjs update` and commit `scripts/perf/perf-budgets.json` with the
   change. Say in the commit message which budgets moved, by how much, and why.

`update` rewrites every limit from one measurement, so review the whole JSON diff: only the
budgets the change explains should move. A change that lowers a number by more than 10% has to
lower its limit in the same commit, which locks the win in.

Use `node scripts/perf/perf-budgets.mjs update --no-increase` to cap regenerated byte limits at
their existing values.

## Work budgets

`node scripts/perf/perf-budgets.mjs check` also runs the generated 180-slide PowerPoint opening
case. Its shape limit allows only the first slide. The budget requires zero missed previews
before the second slide exceeds that limit. This checks actual parse ordering independently
of Chromium and machine speed.

Engine wins whose regression is a count of work, not a size, are guarded by unit tests that
assert the count. They run with the unit suite of their area whenever its code changes.

| Win                                                                     | Test                                                          | Counts                                    |
| ----------------------------------------------------------------------- | ------------------------------------------------------------- | ----------------------------------------- |
| Word load copies its model once; saves copy it never                    | `src/core/docx/load-work.test.ts`                             | `structuredClone` calls on a whole model  |
| PowerPoint reads package relationships once for all charts              | `src/core/pptx/__tests__/integration/chart-load-work.test.ts` | `structuredClone` calls across a load     |
| Word save moves only changed blocks                                     | `src/core/docx/write-slots.test.ts`                           | DOM inserts and removals                  |
| Excel lookups over one range share an index                             | `src/core/xlsx/formula/lookup-index.test.ts`                  | cells read against a plain scan           |
| Excel undo records what an edit changed                                 | `src/core/xlsx/edit/history-perf.test.ts`                     | cells held by an undo step                |
| Excel row refit recalculates only dependents                            | `src/core/xlsx/edit/session-rows.test.ts`                     | full recalculations and rebuilds          |
| PowerPoint rail reads scrolling once per frame and fills rows in budget | `src/ui/src/pptx/render/virtualized-list.test.ts`             | reads, window changes and fills per frame |
| The tab strip scrolls only when its selection or tabs change            | `src/ui/src/navigation.test.ts`                               | `scrollIntoView` calls                    |

Additional round-trip and rendering tests cover the work removed from common edit paths:

- Word, Excel, PowerPoint, and Visio saves carry untouched compressed ZIP entries through the
  shared OPC writer. The ZIP archive tests cover byte preservation. Chart and SmartArt readers
  use the shared read-only XML parser. SmartArt loads independent parts in parallel and reuses
  cached layout definitions.
  `src/core/opc/zip-archive.test.ts` and `src/core/diagram/diagram.test.ts`.
- Excel saves keep, per open workbook, the serialized XML of large plain sheets (at most 100,000
  cells each) and a compressed-part memo capped at 32 MiB of raw part bytes plus their compressed
  copies; both are released with the workbook. `src/core/xlsx/write/sheet-data-cache.test.ts`.
- Word loads main story XML with the read-only parser. Repeated plain-text saves reuse the
  editable tree, source ID scans, and successful checks of unchanged body blocks. Tests check
  parser and validation calls and compare warm save bytes with a fresh save.
  `src/core/docx/save-reproducible.test.ts` and `src/core/docx/load-work.test.ts`.
- Word Print Layout keeps page shells across edits and reuses the contents of unchanged plain
  pages. Loading a document drops the previous layout. Tests check shell reuse during edits,
  reflow after font loading, and saved notes and tables after reopening.
  `src/ui/src/docx/print-layout-view.test.ts`, `e2e/docx/editor-lifecycle.spec.ts`, and
  `e2e/docx/table-keep-lines.spec.ts`.
- The vector PDF writer reuses font and opacity resource IDs, shares text objects across
  adjoining runs, and formats coordinates without regular expressions. Tests check each run's
  position, paint color, and font after export.
  `src/core/pdf/write/pdf-vector-size.test.ts` and `src/core/docx/pdf-export/export-pdf.test.ts`.
- Excel reads common scalar rows directly and uses the existing XML reader for other rows. It
  streams criteria and aggregate work, skips range statistics for fixed conditional-format
  thresholds, and reuses cell and header nodes during pixel scrolling.
  `src/core/xlsx/read/sheet-data-source.test.ts`, `src/core/xlsx/layout/cf.test.ts`, and
  `src/ui/src/xlsx/grid/split-switch.test.ts`.
- PowerPoint reuses load-time structural, relationship, and text counts on first save. Tests
  count ZIP entry inflations and compare the saved slide XML. The fingerprint test also counts
  visits to a shared subtree and checks that a later edit changes the digest.
  `src/core/pptx/core/core/runtime/load-part-reader-runtime.test.ts` and
  `src/core/pptx/core/core/runtime/slide-fingerprint.test.ts`.
- PowerPoint reads the duration of an MP3, or of an MP4 whose `moov` box precedes its media
  data, from the first kilobytes of the part when the archive's central directory gives its size,
  instead of inflating a deflated multi-megabyte part at load. Anything else reads the whole part
  as before. The test asserts how many bytes are requested and that the duration equals the
  whole-file one. An MP4 whose `moov` box comes after the media data is deferred to the
  whole-part read, since each prefix read restarts inflation at byte 0.
  `src/core/pptx/core/utils/media-duration-prefix.test.ts`.
- Visio reuses the edit worker, reads drawing parts with the read-only parser, and keeps the
  visible SVG when an edit changes a different page. A text-sizing test checks reads of an
  unrelated page during a real package rewrite.
  `src/core/visio/edit-text-size.test.ts` and `src/ui/src/visio/viewer-canvas.test.ts`.

The PowerPoint browser build shares chunks with its editor entry points, and the SmartArt layout
entry uses the shared built-in catalogue. Teams loads the Excel package when it needs to open a
workbook. Visio's parse worker loads the edit engine on demand. The package and suite route budgets
above cover these entry points.

## Timings

There are no wall-clock budgets. A timing budget needs its run-to-run spread on a shared
hosted runner to be small next to the regression it should catch, and that spread has not
been measured: runners share cores with other jobs, and the unit suite runs files in parallel.
The engine tests that assert a time (`src/core/xlsx/formula/engine-perf.test.ts`,
`src/core/xlsx/cells.test.ts`, `src/core/xlsx/ui/commands/util.test.ts`,
`src/core/pptx/core/core/runtime/slide-fingerprint.test.ts`,
`src/core/docx/style-inheritance.test.ts`) guard against orders of magnitude, not percentages:
their limits on CI are about three times the local time, or a ratio between two input sizes.
A timing budget belongs in this page only with the spread measured over CI runs and the
headroom stated next to it.

`e2e/pptx/progressive-open.spec.ts` attaches Chromium measurements for 4- and 180-slide
generated decks. It records file selection to the first slide paint and input to paint for
shape selection, inline typing and switching slides. The report measures these actions after
the editable deck is ready.

### Spreadsheet open, edit and save

After `bun run build`, run `node scripts/perf/bench-xlsx.mjs` from a clean checkout with that
build. The default order-review workbook has 5,000 order rows (60,014 cells) and a small
review sheet. After a warm-up, the benchmark times five opens from in-memory XLSX bytes,
the first edit and save for each opened workbook, and a second edit and save in the same
session. The large sheet stays unchanged during both edits. This exercises the shipped
headless spreadsheet engine, not the browser, disk I/O or startup.

Reports include the revision, runtime and workload fingerprints, output fingerprints, and
median/minimum/maximum wall and CPU times. Every output is reopened and all cells are
verified outside the timed interval; outputs for each step must match byte-for-byte across
samples. `--rows 100 --runs 2` is a smoke test, not a performance comparison. For a comparison,
use the same arguments and runtime on two clean builds, verify matching fixture fingerprints
and output semantics, and alternate at least five paired runs. Repeated saves are not a
stand-in for first saves. There is no timing gate.

### Incremental Office package save

After `bun run build`, run `node scripts/perf/bench-opc.mjs` from the same checkout. The benchmark
uses the existing 36-slide, 22.5 MB PowerPoint fixture and measures the shared Office package
engine, not the PowerPoint renderer. It indexes the package and reads the first slide, then
edits one title and saves the package without changing other parts. File reads, module startup,
and output verification are outside the timed regions.

After one warm-up, it reports five samples per phase and checks that the edited slide reopens
with its CRC verified, the part order is unchanged, and every untouched part retains its
compressed bytes, compression method and checksum. The output includes the retained byte count
and SHA-256 fingerprints so two runs can confirm they did the same work. Use `--runs 1` for a
smoke test or the same repeated-run procedure as the spreadsheet benchmark for comparisons.
There is no timing gate.

### Shared OPC: stream a worksheet preview

After `bun run build`, run `node scripts/perf/bench-opc-worksheet-stream.mjs`. It creates
an ordinary XLSX with 24,000 synthetic shipment rows, follows its workbook relationships,
and opens the selected worksheet entry with the same protected package stream used by Excel
row reading. It requests the first 50 rows in one pass and all the worksheet bytes in another.
Use `--fixture small --runs 1` for a 512-row smoke test.

The harness verifies the exact prefix text and the digest of the complete, independently
generated worksheet. It counts bytes and chunks delivered to each consumer, not all bytes
the inflater may have produced ahead of it. The report measures package open and relationship
lookup, reading the prefix, and reading the full part with its digest. The first measured
pass follows fixture creation; it is not a cold launch. These times describe shared OPC
work, not the full spreadsheet row parser, UI or workbook import, and do not gate CI.

### Visio open, edit and save

From a clean checkout, run `bun run build` and then `node scripts/perf/bench-visio.mjs`.
The benchmark opens the public platform-architecture sample, which has two foreground pages, a
background page, 122 top-level shapes and 74 connectors. It changes one label on the second
page, saves and reopens the drawing with an empty document-level cache. A second edit to the
same label follows, with a reopen that keeps the cache. These stages measure the headless
engine, not file I/O, font loading, worker startup or browser drawing.

After one warm-up, the report summarizes five wall and CPU samples per stage. Each save must
change just the edited page and retain every other compressed part. The reopened model must
contain the expected label and preserve the other pages. The cached reopen is checked against
a separate full read outside the timed region. Input and output fingerprints identify the
work done. Use `--runs 1` for a smoke test. There is no timing gate.

### Visio: edit one site in a large drawing

After `bun run build`, run `node scripts/perf/bench-visio-portfolio.mjs`. It extends that
same architecture sample to 31 pages (1,830 top-level shapes and 1,026 connectors), using the
authored deployment page for separate sites that share its masters and title-block background.
Fixture construction, disk I/O, module startup, rendering, worker messaging and verification
are outside the timed intervals. `--fixture small --runs 1` checks the workflow on five pages.

The benchmark measures a full open, one label edit and save, and two ways of reading the
same result: an uncached full read and a changed-page read using the already populated
document cache. That second path exercises the partial read and page merge used by the
editor when it receives a remote page edit; it does not estimate first-edit or visual
presentation latency. The report separates
the first pass from five warm runs, alternates the read order, and records wall and CPU
times plus input, engine and output fingerprints. Each sample must retain all untouched
compressed parts and reuse every other page object, and the merged model must match a
separate full read. There is no timing gate.

### Visio: connector jumps in stacked and spaced lanes

After `bun run build`, run `node scripts/perf/bench-visio-line-jumps.mjs`. Two drawings
contain 800 separate pairs of crossing connectors. Stacking the lanes vertically gives
640,000 horizontal/vertical pairs that overlap on the X axis. Shifting each lane sideways
reduces that to 800. These are input counts, not measured engine iterations. Both drawings
must give exactly the same 800 local arc paths. A separate endpoint contact in the last
lane must reduce each result to 799 arcs. The candidate-window unit test separately
counts the scan ranges the engine uses: the Y prefilter keeps the stacked drawing
to 800 vertical candidates without changing the spaced drawing's 800.

Only the built Visio entry's `visioLineJumpPaths` call is timed. The script reports the
first pass separately, alternates layout order for ten warm runs and checks each output
outside the timer. Wall and CPU times are descriptive, not CI thresholds.

### Visio: refresh linked shape data by asset key

After `bun run build`, run `node scripts/perf/bench-visio-data-refresh.mjs`. The benchmark
builds a synthetic, disconnected inventory drawing with 480 rows and 120 linked shapes,
then refreshes it using reverse row order, changed values, and a mix of removed and new
asset keys. Use `--fixture small --runs 1` for a 48-row smoke test.

It times the refresh preview, refresh and save, and reopen using the published Visio ESM
entry. It reports a first measured pass after fixture setup separately from warm repetitions;
this is not a cold browser or worker measurement. Each run checks the saved rows and link
identities, values retained on unlinked shapes, the three expected changed ZIP members, and
the bytes of all untouched ZIP members. Timings are descriptive, not a CI threshold. The
benchmark does not connect to an inventory provider or claim native Visio acceptance.

### Word technical report to PDF

From a clean checkout, run `bun run build` and then `node scripts/perf/bench-docx-pdf.mjs`.
The benchmark uses the public `samples/docx/technical-report.docx` sample. It measures the
headless engine opening in-memory bytes and exporting all pages as a tagged PDF with the
default Node font fallback. It reports the open, export, and combined wall and CPU times
after one warm-up, with five samples per phase by default.

The benchmark reopens every exported PDF outside the timed interval. It checks that the
cover title, body text, landscape section, pictures, and dataset link survive. The report
includes document and PDF fingerprints, work counts, and export warnings. It excludes
disk I/O, browser rendering, font file loading, and module startup. Use `--runs 1` for a
smoke test and use matching input fingerprints for comparisons. There is no timing gate.

### Word incremental pagination after a text edit

After `bun run build`, run `node scripts/perf/bench-docx-incremental-layout.mjs`.
This opens a synthetic dispatch document with a header and table through the packaged
Word reader. It uses the packaged layout session to make a single middle-paragraph
status edit on both the full-layout and incremental paths, then repeats the layout
without changing the document. Both paths use identical fixed font metrics and are
primed with the original document before timing. Fixture creation, parsing, session
priming, and output verification are outside the measured edit.

Every incremental result must match full pagination, show the edited text, preserve
other paragraphs, and reuse untouched page objects. The report includes the fixture
and layout hashes, actual placed-block count, first reflow page, reused pages, and
wall and CPU time. An unchanged pass must place no blocks. The first measured pass
is separate from repeated samples; it is not a cold application launch. Use
`--fixture small --runs 1` for a smoke test. This checks the headless pagination
engine, not browser typing latency or native Word. The timings are not a CI gate.

### Word: accept or reject a dense Track Changes review

After `bun run build`, run `node scripts/perf/bench-docx-review-all.mjs --runs=7`.
It loads synthetic 120- and 600-paragraph dispatch DOCX packages, with a matching old/new
tracked text replacement in every other paragraph. The packaged Word revision commands accept
or reject the changes, then save the result back to DOCX. Timings report the decision and save
separately: the first sample is after opening the source, not a browser cold start, and repeated
samples alternate which decision runs first. Set `--paragraphs=2400` for a slower stress run.

Outside the timed sections it reloads every result, expects no remaining revisions, checks every
paragraph's text and bold formatting and the untouched summary table. It also compares CRC-verified
hashes of unaffected package parts.
The original model must retain its revisions after both decisions. Report the exact input revision
count and fixture, saved main-part and resolved model digests with the observed timings; this is a
reproducible local reference, not a wall-clock CI limit or a desktop Word/whole-suite comparison.

### Teams workspace restore and search

From a clean checkout, run `bun run build` and then `node scripts/perf/bench-teams-search.mjs`.
The benchmark restores the Teams client's local snapshot with 7,200 messages from four authors
across 12 channels. It measures the in-memory restore and the time from the public client's
search action to its next results snapshot for a broad query, a narrowed query, an author
search, a miss and clearing the search. It does not measure browser paint, network sync,
disk I/O, fixture creation, or module startup.

After one warm-up it reports five samples per stage. Each search must return the exact
newest-first results, capped at 50, with archived channels and deleted messages excluded.
The report includes wall and CPU timing ranges and stable content fingerprints. Use
`--rows 8 --runs 1` for a smoke test, or alternate five or more paired samples on clean
builds with matching fixture and result fingerprints. There is no timing gate.

### Teams in the browser: search and open a message

Build both packages with `bun run build` and `bun run --cwd src/ui build`, then run
`node scripts/perf/bench-teams-browser.mjs` with Playwright Chromium installed.
The built suite restores the headless search benchmark's 7,200-message workspace
in a fresh browser context. It searches for a topic, narrows it, searches by author,
checks a miss, and clears the results. It then follows a result to another channel.

Each sample checks the rendered author, channel and snippet of every result in
order. The final navigation must open the expected thread and focus its highlighted
message. Timings stop after the expected history, result or message is visible and
two animation-frame callbacks have run; clearing stops when the results are gone.
The report separates the first sample from five further samples and fingerprints
the workload, visible results and built suite entry. It includes browser automation
overhead, not physical display paint or network sync. Build and launch time,
fixture setup and result verification are outside the timings. Use
`--rows 8 --runs 1` for a smoke test. Compare matching fingerprints on the same
runtime and computer. There is no timing gate.

### Shared XML read, edit and write

From a clean checkout, run `bun run build` and then `node scripts/perf/bench-xml.mjs`.
The benchmark uses the published shared XML entry and a synthetic Word part containing
8,000 case-note paragraphs with bold labels, preserved spaces and escaped text. It times
read-only parsing, parsing into an editable tree, changing one note and serializing the
part, and a fresh read-only parse of the result. It does not measure Word layout,
ZIP packaging, disk I/O or application startup.

Each run checks that the serializer changed only the requested note and that the reopened
result retains all paragraphs and text runs. The report records the parser used, runtime
and workload fingerprints, and median/minimum/maximum wall and CPU timing after a warm-up.
Use `--paragraphs 10 --runs 1` for a smoke test. Compare matching workloads on the same
runtime with at least five paired runs. There is no timing gate.

### Shared XML: decode and normalize encoded Word parts

After `bun run build`, run `node scripts/perf/bench-xml-decode.mjs`. This sends the same
synthetic 12,000-paragraph multilingual Word part through the published XML entry in UTF-8,
UTF-16LE and UTF-16BE, each with and without a byte order mark. It measures strict byte
decoding separately from loading a part and encoding its normalized text for UTF-8 resave.
Every result is checked against the complete expected text or bytes, including supplementary
characters, original declarations in strict reads, BOM preservation only for UTF-8 inputs on
resave, and the rewritten UTF-16 declarations. It excludes XML parsing, ZIP I/O and app startup.

The report records each input's byte count and SHA-256, exact text/output fingerprints and
first measured and warm wall/CPU timings. Fixture generation, hashing and verification are
outside the timed operations. A first measurement is not a cold process or app launch.
Use `--paragraphs 10 --runs 1` for a smoke test, or compare matching fingerprints and
at least five repeated warm measurements on the same runtime. There is no timing gate.

### Excel in the browser: open, switch sheets, edit and download

Build `ooxml-core` and `ooxml-ui` with `bun run build` and `bun run --cwd src/ui build`,
then run `node scripts/perf/bench-xlsx-browser.mjs` with Playwright Chromium installed.
This uses the same 5,000-row order workbook as the headless spreadsheet benchmark. A
fresh browser context opens the local file in the built Excel suite, switches to Review,
commits a change to B1, and downloads via File > Export > Save a copy as XLSX. For the first three stages,
timing ends after the expected cell is visible and two animation-frame callbacks have
run. This gives the grid an opportunity to paint; it does not measure physical display
presentation. Download timing ends when Chromium has completed writing the file.

Each downloaded workbook is reopened outside the timed interval, and all 60,014 cells
are checked, including the changed note and otherwise unchanged order sheet. The report
includes fixture and download fingerprints, browser/runtime metadata and wall time
ranges. Fresh contexts block service workers; landing navigation, typing before Enter,
ribbon navigation, and suite build and launch are not timed. Use `--rows 10 --runs 1`
as a smoke test. There is no timing gate.

### Word in the browser: PDF options and download

Build both packages with `bun run build` and `bun run --cwd src/ui build`, then run
`node scripts/perf/bench-docx-browser-pdf.mjs` with Playwright Chromium installed.
The built Word suite opens the same technical report as the headless benchmark,
opens File > Export > Create PDF, and downloads all pages as a tagged PDF. A second
export in the same tab checks the repeat path. Each sample starts in a fresh browser
context with service workers blocked.

The benchmark measures file selection to visible cover text, Create PDF to visible
options, and Export confirmation to the completed download. The first two end after
two animation-frame callbacks, not after physical display presentation. Landing
navigation, ribbon navigation, suite build, launch, and PDF verification are not timed.
Every download is reopened and checked for the cover and conclusions, visible text
on each page, accessibility tags, the landscape section, pictures, and the dataset link.
Within one run, the verified page text, images and links must match between cold and
repeat exports. The report records wall-time ranges, page counts and fingerprints.
Use `--runs 1` as a smoke test. Compare matched environments and fixture fingerprints;
different font environments may paginate differently. There is no timing gate.

### Visio in the browser: open, switch pages, edit and download

Build both packages with `bun run build` and `bun run --cwd src/ui build`, then run
`node scripts/perf/bench-visio-browser.mjs` with Playwright Chromium installed.
The built Visio suite opens the same platform-architecture sample as the headless
benchmark in a fresh browser context. It selects Deployment network, edits a visible
shape label in place, and downloads the changed VSDX through More actions > Download.

The first three timers stop after the expected diagram text is visible and two
animation-frame callbacks have run, not after physical display presentation.
The final timer stops at the completed download. Landing and menu navigation,
typing before committing, suite build and launch are not timed. The report records
wall-time ranges and fingerprints. Every download is reopened to verify the new
label, unchanged other pages, and byte-for-byte compressed payload preservation
for every part except the edited page. Use `--runs 1` for a smoke test. There is
no timing gate.

### Visio in the browser: export a drawing to PDF

Build both packages with `bun run build` and `bun run --cwd src/ui build`, then run
`node scripts/perf/bench-visio-browser-pdf.mjs` with Playwright Chromium installed.
The built suite opens the public platform-architecture drawing, exports both foreground
pages, repeats that export, and exports just page two through File > Export. Each sample
uses a fresh browser context, with a separate first sample and five further samples by default.

The timers run from clicking Create PDF to the completed download. Site build, browser
launch, opening the drawing, choosing a range and checking the PDF are not timed.
The first export can load the PDF code that repeat exports already have. The benchmark
checks the viewer's vector report and reopens all three PDFs. It verifies the dimensions,
foreground page order, visible labels on each page, shared title block, vector work,
and that the ranged PDF preserves page two. The report includes page work counts and
fingerprints. Use `--runs 1` for a smoke test, and compare matched builds, browser and
fixture fingerprints. These local timings are not a CI gate.

### Email: MIME import, offline HTML and PDF

From a clean checkout, run `bun run build` and then `node scripts/perf/bench-email.mjs`.
The published Email entry imports a synthetic operations bulletin with plain and HTML
alternatives, an inline PNG and two ordinary attachments. It exports self-contained HTML
and a paginated PDF. The published PDF entry reopens the PDF and reads all pages. Timings
exclude fixture generation, first-use module loading, disk I/O and output assertions.

The benchmark checks the exact decoded message, both attachment payloads, all 180 table rows
in order in each export, and that the PDF displays the inline picture and the final paragraph.
The report includes fixture and output fingerprints and wall and CPU timing ranges. Use
`--rows 8 --runs 1` for a smoke test. Compare the same fixture and built entries on the same
runtime. There is no timing gate.

### VBA: inspect and save an Excel project

From a clean checkout run `bun run build`, then `node scripts/perf/bench-vba-project.mjs`.
The benchmark expands the repository's Office-authored `.xlsm` with twelve standard
modules, each containing 24 small functions. It measures reading and listing the project,
adding one source comment and saving, then reopening and listing again. It never executes
the module code.

The benchmark checks module source and attributes, procedure and macro lists, and references.
Every non-VBA package part must keep its original compression, checksum and bytes, both when
preparing the fixture and across measured saves. The report includes built entry and fixture
fingerprints and wall and CPU timing ranges. Use `--modules 1 --runs 1` for a smoke test.
Compare the same fixture and expected output on the same runtime and computer. There is no timing gate.

### Password-protected Office packages

From a clean checkout, run `bun run build` and then `node scripts/perf/bench-protected-office.mjs`.
The default is the public Word technical report. Use `--fixture deck` for the existing 36-slide,
22.5 MB PowerPoint fixture. The benchmark protects the in-memory Office ZIP with a benchmark
password using the shipped Agile defaults and unlocks it with normal integrity verification.
Each report separates the first round trip after module import from five warm round trips.
No application startup, disk reads, browser rendering or output inspection is timed.

Every unlocked ZIP must match the original bytes, and every protected package must carry
AES-256, SHA-512, 100,000 password spins and an integrity record. Ciphertext changes with
random salts and keys, so comparisons use the fixture and recovered ZIP fingerprints, not
ciphertext equality. Use `--runs 1` for a smoke test. For comparisons, alternate repeated runs
from matching clean builds with the same fixture and runtime. There is no timing gate.

### Word: combine a batch of mail-merge letters

From a clean checkout, run `bun run build` and then `node scripts/perf/bench-docx-mail-merge.mjs`.
The benchmark imports a synthetic dispatch CSV with 200 recipients, opens a DOCX letter
template, and follows the Word editor's headless combined merge and save path. It reports
the template open, streamed CSV import, combined merge, DOCX save and total time. The
first pass and five warm samples are reported separately. It does not measure file
selection, disk I/O, rendering, template generation, or module startup before the first
pass.

The benchmark reopens every output to check the exact letter contents in recipient order,
one section and a personalized header per letter, and no leftover merge fields. The
report fingerprints both inputs, the output ZIP, and the reopened text and headers. Use
`--recipients 2 --runs 1` for a smoke test. Compare the same input fingerprints on the same
runtime and computer. There is no timing gate.

### Office picture compression: Word and PowerPoint

From a clean checkout, run `bun run build` and then `node scripts/perf/bench-picture-compression.mjs`.
The default is the community newsletter DOCX. Use `--fixture portfolio` for the studio
portfolio PPTX. The benchmark calls the headless package compressor at 150 ppi with its
default JPEG quality and without removing crop rectangles. It reports the first call and
five warm samples separately. Timings include reading the in-memory package, resizing
and encoding pictures, and saving the new package; not disk I/O, Office rendering or
output verification.

Each output ZIP must reopen with the expected resized pictures, updated relationships
and unchanged bytes for every other part except content types. Image inspection checks
the format and dimensions, not rendered pixel fidelity. The report includes matching
input and output fingerprints, picture and untouched-part counts, and timing ranges.
Use `--runs 1` for a smoke test. Compare the same input and compression profile on the
same runtime and computer. There is no timing gate.

### Excel: refresh a shipment PivotTable

After `bun run build`, run `node scripts/perf/bench-xlsx-pivot-refresh.mjs`. It opens
an XLSX with an 8,192-row shipment table summarized into eight regions by four quarters.
One shipment changes region, quarter and unit count; the measurement refreshes the
PivotTable using the built XLSX entry, then saves and reopens the result. Use
`--fixture small --runs 1` for a 96-row smoke test.

Each pass verifies the saved pivot cache row for row and checks every report cell against
independently summed shipment units. It reports cache and report fingerprints, record
and cell counts, and separate wall/CPU times for open, refresh, save and reopen. A separate
untimed pass counts calls to the source worksheet's row-map getter and the distinct rows
requested through it. These counts describe this access path, not all work in a refresh.
Fixture building, source edits and verification are outside the timer. Timing describes
this synthetic workbook, not a native Excel runtime, and is not a CI threshold.

### Excel: recalculate a five-year financial model

From a clean checkout, run `bun run build` and then
`node scripts/perf/bench-xlsx-financial-scenarios.mjs`. The workbook is the repository's
fictitious Brindlemoor Bakehouse sample, not a private workbook. The benchmark opens it,
starts an edit session, sets the scenario first to Expansion and then to Cautious,
saves the Cautious workbook, and undoes the second edit. This uses the Excel engine's
normal automatic calculation and save path.

Every stage is checked against native Excel results for the same workbook: 40 values
across the assumptions, revenue, costs, income statement, balance sheet, cash flow
and dashboard. Monetary results must match to the cent; store counts must match exactly.
The saved workbook is reopened without recalculating to verify those cached values and
the preservation of all 743 formulas. First-pass and five warm samples are separate;
every sample opens a fresh workbook and creates its own session. Output verification,
file I/O and rendering are not timed. Use `--runs 1` for a smoke test. There is no timing gate.

### PowerPoint: open, edit and save a large deck

From a clean checkout, run `bun run build` and then
`node scripts/perf/bench-pptx-open-edit-save.mjs`. The benchmark opens a generated 180-slide
deck with 12 labeled shapes per slide, moves one rectangle on the middle slide, saves the
presentation and reopens the result. It reports time to the first preview, full open,
save and full reopen, with the first pass separate from five warm samples. Each sample
uses fresh engine instances. Fixture generation, output assertions, disk I/O and any
browser rendering are outside the timing.

Every original and reopened shape must have the expected position, size and text. The
benchmark checks all slide-preview callbacks and verifies that no package part except the
edited slide and core document properties changed. Its package fingerprint excludes the
core properties part because the saved modification time can vary. Use
`--deck small --runs 1` for a four-slide smoke test. There is no timing gate.

### PowerPoint in the browser: first ribbon animation preview

Run `node scripts/perf/bench-pptx-browser-animation.mjs --runs 5` from the workspace
with Chromium installed. The harness builds the production suite and opens a pinned
one-slide animation fixture through the PowerPoint file picker. It measures file selection
to the rendered slide, and the first ribbon Preview click to the canvas shape's animation
start. Outside the measured interval, the harness edits the duration, saves to the
workspace, downloads the result and validates the new timing, effect and target.

Every measured run uses a fresh Chromium context with service workers blocked. The report
joins requested script filenames to the bundle's animation capture catalog and records
whether that catalog's chunk was first requested while opening the deck or later. A
request phase is observational, not proof that Preview caused the load. The compressed
number is for the whole chunk as measured by the existing byte-budget tool, not the catalog
alone. Timing ranges are diagnostic, not a CI limit.

### PowerPoint: find and replace text in a large deck

After `bun run build`, run `node scripts/perf/bench-pptx-find-replace.mjs`. This times only
the packaged operations the Find and Replace bar uses: find all matches and apply them.
It opens a generated 180-slide workstream deck, then searches for the literal
`Release [draft]` across styled runs and replaces it with `Release [approved]`.

Each sample checks the exact match locations, preserved text and bold/italic formatting.
The 360 replacements leave 1,800 other text boxes and all 180 speaker notes untouched.
The benchmark checks that the input did not change, then saves and reopens the final
result to verify the same rich-text fingerprint. Those checks, open/save, the UI and
browser rendering are outside the timing. One first pass and nine warm passes are
reported separately, with no timing gate. Use `--slides 3 --runs 1` for a smoke test.

### Shared OPC: reconcile two PowerPoint snapshots

From a clean checkout, run `bun run build` and then
`node scripts/perf/bench-opc-snapshot-merge.mjs`. This uses the Office suite's
PowerPoint snapshot reconciliation path. Two branches of the repository's
13-slide launch keynote edit separate text runs on the same slide and different
document properties. A second case changes the same title property in both
branches and must report a conflict without producing a package.

The benchmark checks the two edited XML parts against the combined changes and
verifies that the uncompressed bytes of every other file, including all media,
are unchanged. It reopens every merged deck and checks the slide count and
merged title. Input preparation and output checks are outside the timing. Each
operation reports one first sample and five warm samples. Use `--runs 1` for a
smoke test. There is no timing gate.
