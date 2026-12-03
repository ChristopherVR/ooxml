# Word and PDF parity handover

Snapshots from 4 December 2026. The headless and browser runs use different
fixture sets and measure separate export paths.

## What landed

Merge `fceea5a4fd` brought the full `codex/word-pdf-corpus-parity` history into
`main`. Three follow-up commits on `main` restored Word's paragraph side-rule
and anchored frame border positions and kept revision session IDs attached
to their original runs. The anchored frame change restored a pixel-exact match
for `tdf135035.docx`.

## Expanded Writer corpus in the headless exporter

The [expanded Writer corpus](../../project/public-corpus.md#compare-with-libreoffice-writer)
contains 96 DOCX fixtures from the pinned LibreOffice Core revision. The
reference PDFs come from Microsoft Word 16.0.20625. This run measures the
headless PDF exporter.

| Check                                         | Result                           |
| --------------------------------------------- | -------------------------------- |
| Fixtures with Word's page count               | 96 of 96                         |
| Fixtures with Word's extracted text lines     | 96 of 96 across 139 pages        |
| Fixtures with identical RGB rasters at 96 DPI | 35 of 96                         |
| Exact differing pixels at 96 DPI              | 235,600 of 114,031,669 (0.2066%) |

The largest remaining raster differences are in `tdf152983-1-min.docx`
(15,636 pixels), `tdf164905.docx` (14,748), and
`tdf124398_groupshapeChart.docx` (14,145). The zero-pixel parity goal is paused
while the failing tests are fixed.

The private cache contains the pinned DOCX inputs under `documents/`, the
native PDFs and their digest sidecars under `expanded-pinned-word-references/`,
and the font manifest `writer-comparison-eq-dejavu-fonts.json`. The snapshot
report is `word-main-26c16c5-strict-report.json`.

To reproduce the comparison, set `$cache` to the private cache directory and
`$output` to a fresh output directory. Use PyMuPDF 1.27.1 and Pillow 12.3.0.

```powershell
$comparisonArgs = @(
  '--manifest', 'scripts/docx-corpus/writer-regressions.json',
  '--documents', "$cache/documents",
  '--fonts', "$cache/writer-comparison-eq-dejavu-fonts.json",
  '--clock', '2026-12-03T07:45:48+10:00',
  '--short-date-format', 'yyyy-MM-dd',
  '--require-exact'
)
python scripts/docx-corpus/compare.py "$cache/expanded-pinned-word-references" "$output/pdfs" "$output/report.json" @comparisonArgs
```

The strict command writes its report and exits unsuccessfully while exact
differences remain. For a renderer change, compare against the snapshot report
with `--baseline` and check the raw exact counts on the affected pages.

## Public corpus in the browser

The last full [browser corpus run](../../project/public-corpus.md#check-the-browser-viewer)
at `672b95c080` covered 384 public DOCX fixtures, before the merge of the
browser and headless work. Playwright opened all 384 documents, counted the
Print Layout pages, and downloaded the PDFs. The strict comparator then checked
the exported PDFs and page counts against the pinned Microsoft Word references.

| Check                                                 | Result     |
| ----------------------------------------------------- | ---------- |
| Print Layout and exported PDF agree on page count     | 384 of 384 |
| Print Layout and exported PDF match Word's page count | 351 of 384 |
| Exported page counts and dimensions match Word        | 351 of 384 |
| Exported text matches Word line by line               | 190 of 384 |
| Exported rasters match Word at every pixel at 96 DPI  | 35 of 384  |
| All strict checks pass                                | 35 of 384  |

The earlier browser report at `2fbf626f26` flagged 42 documents against its
then-current baseline. Under the strict comparison, 41 of those 42 still
differed. `n758883.docx` passed every check. The 42 documents are a tracked
subset of the 384-document corpus.

| Fixture                        | Remaining difference at `672b95c080`                                            |
| ------------------------------ | ------------------------------------------------------------------------------- |
| `tdf150200.docx`               | Word exports one page. Print Layout and the browser PDF have two.               |
| `tdf160077_layoutInCellB.docx` | Page count and text lines match. The raster differs by 61,039 pixels.           |
| `groupshape-relsize.docx`      | Both page counts and the text lines match. The raster differs by 12,645 pixels. |

The browser cache contains `word-browser-justify-space-final-exact.json`, the
strict report for this snapshot, and `word-browser-relative-size-autofit-viewer.json`,
the report that flagged the original 42. Use the matching browser font manifest,
`word-browser-native-century-gothic-fonts.json`. A fresh full browser run on
merged `main` is still due. Run the browser procedure with
`--viewer-layout --exact --require-reference-metadata` and compare the report
with the snapshot at the document and page level. The completion target is
identical page counts, dimensions, text lines, and RGB pixels at 96 DPI
against the pinned Word references.

## Test verification

At the handover snapshot, the core DOCX and chart run had 57 failures,
4,913 passes, and 2 skips. The main failure groups were table heights,
table and frame geometry, page breaks,
paragraph and character formatting, and PDF text and drawing operators.
The earlier Word UI failures were in prior paragraph formatting display and
text boxes in headers. Rerun the corresponding tests against the current branch.

```powershell
bun run --cwd src/core test docx chart/render/render-labels.test.ts
bun run --cwd src/ui test src/docx/review-paragraph-display.test.ts src/docx/text-box-content.test.ts
```

The core failure details are in `main-26c16c5-core.log` in the private cache.
The earlier UI log is `main-integration-ui-tests.log`. Confirm each failure
against its fixture or a narrow control before changing a layout rule or an
assertion. Rerun the native Word comparison for changes that affect rendering.

The test follow-up through `37347e5d1e` brought the DOCX and chart run to
4,970 passes and 2 skips. Typecheck also passed. The native comparison still
matches Word's page counts and text lines for all 96 fixtures. It now has
37 pixel-exact fixtures and 229,041 differing pixels out of 114,031,669
compared. The report is `word-main-37347e5-strict-report.json`.

The full UI suite passed all 1,705 tests after `6a6c50e55d` changed the
Word focus test to wait for the requested view to mount.

The earlier lint run at `fdc944175d` reported nine errors. This follow-up
focused on test failures.
