# Word and PDF parity handover

Snapshot from 4 December 2026, measured at `26c16c5e44`.

## What landed

Merge `fceea5a4fd` brought the full `codex/word-pdf-corpus-parity` history into
`main`. Three follow-up commits on `main` restored Word's paragraph side-rule
and anchored frame border positions and kept revision session IDs attached
to their original runs. The anchored frame change restored a pixel-exact match
for `tdf135035.docx`.

## Native Word comparison

The [expanded Writer corpus](docx-public-corpus.md#compare-with-libreoffice-writer)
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

## Failing tests

The core DOCX and chart run had 57 failures, 4,913 passes, and 2 skips. The
main failure groups are table heights, table and frame geometry, page breaks,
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
