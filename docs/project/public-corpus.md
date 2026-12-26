# Public corpora for PDF and round-trip parity

Word, Excel and PowerPoint each measure their PDF export (and Excel its workbook round trip) against a pinned sample of public files, compared with PDFs recorded from the native Office application and, where useful, LibreOffice. Visio keeps its own corpus page on its site ([corpus setup](../visio/corpus.md)).

All three share one toolchain:

- **Inputs stay outside the checkout.** Manifests in `scripts/<format>-corpus/` pin each file by source revision, path and SHA-256; documents, reference PDFs, candidate PDFs and accepted baselines live in a local or private cache.
- **One Python environment.** Python 3.11 or newer with `python -m pip install -r scripts/docx-corpus/requirements.txt`.
- **One font manifest format** (`fonts.json`), described under [Prepare the local cache](#prepare-the-local-cache).
- **One comparison:** page counts, page sizes, extracted text lines and rasters at 96 dpi with a one-pixel neighbourhood and a per-channel tolerance of 24 (see [Run the comparison](#run-the-comparison)).
- **One baseline gate:** `--baseline <previous-report.json>` fails on regressions and binds the exact fixture set, renderer versions, fonts and reference PDFs. Use `--limit 3` for a smoke run.

## Word

The sample manifest for [issue #492](https://github.com/ChristopherVR/ooxml/issues/492) pins 384 DOCX files from four collections.

The [Word and PDF parity handover](../docx/dev/word-parity-handover.md) records the latest
measured browser and headless results and the remaining work.

| Collection                                                                                                                                         | Documents | Coverage                                                                                    |
| -------------------------------------------------------------------------------------------------------------------------------------------------- | --------: | ------------------------------------------------------------------------------------------- |
| [SuperDoc DOCX corpus](https://huggingface.co/datasets/superdoc-dev/docx-corpus)                                                                   |       240 | Public documents sampled across languages and document types                                |
| [LibreOffice Writer layout](https://github.com/LibreOffice/core/tree/8d2c7f9d472e7445b58f10df5fb1a365ebbb5573/sw/qa/extras/layout/data)            |        48 | Page layout, charts, and footnotes in columns                                               |
| [LibreOffice Writer OOXML import](https://github.com/LibreOffice/core/tree/8d2c7f9d472e7445b58f10df5fb1a365ebbb5573/sw/qa/extras/ooxmlimport/data) |        48 | Import features including floating tables, bidirectional text and older compatibility modes |
| [LibreOffice Writer OOXML export](https://github.com/LibreOffice/core/tree/8d2c7f9d472e7445b58f10df5fb1a365ebbb5573/sw/qa/extras/ooxmlexport/data) |        48 | Export features including SmartArt, equations, charts and right-to-left layout              |

The manifest pins each source revision, sampling seed, and DOCX SHA-256. SuperDoc IDs come from the metadata. LibreOffice IDs derive from the upstream path, which is included in comparisons along with any `tdf` bug number in the filename. The [Document Foundation bug tracker](https://bugs.documentfoundation.org/) describes those fixtures.

Microsoft Word is the reference for DOCX layout and PDF export for every fixture in this corpus. LibreOffice Writer exports provide a compatibility comparison where available.

The Strict OOXML case `tdf116410.docx` now runs through both PDF comparisons. The first run after
removing its expected load error accepts the previous manifest's baseline for the same pinned
documents and Word references. This case gains its first layout measurements; every other case
still compares against its accepted baseline.

### Prepare the local cache

1. Run `python scripts/docx-corpus/manifest.py fetch <cache>/documents` with Python 3.11 or newer. It downloads missing files from `docxcorp.us` and `raw.githubusercontent.com` and verifies all cached and downloaded bytes against the manifest.
2. On an isolated Windows VM with desktop Word, install the chosen fonts, close Word, and disconnect external network access for recording. Run `pwsh -File scripts/docx-corpus/record-word.ps1 -Documents <cache>/documents -References <cache>/references`. Word opens the verified inputs read-only with macros and automatic link updates disabled. Each PDF has a JSON sidecar with the source SHA-256, PDF SHA-256, and Word version and build. Rerun with the same Word build to resume a partial capture.
3. Install `python -m pip install -r scripts/docx-corpus/requirements.txt` in the comparison environment. Keep the browser and installed fonts consistent across runs.
4. To supply TrueType fonts to the headless exporter, add `<cache>/fonts.json`. Each entry has a `file` path relative to the manifest, a `family`, and optional `bold` and `italic` flags. Use the same font files as Word where their licences permit embedding.

Keep local corpus files outside the public ooxml checkout. Store the release inputs and Word reference PDFs in the approved private cache. Keep candidate PDFs in temporary run output. SuperDoc's ODC-BY licence covers its metadata. The individual public documents have separate licensing terms. LibreOffice fixture provenance is preserved in both manifests.

### Run the comparison

```sh
python scripts/docx-corpus/compare.py <cache>/references <output> <report.json> --documents <cache>/documents --fonts <cache>/fonts.json
```

The report records the commit, document and page counts, the number of documents with identical lines, and the share of pixels that differ. It groups totals by source and records metrics per document and page. Text comparison matches normalized word sequences at corresponding line positions on each page and ignores whitespace-only extraction artifacts. Raster comparison uses 96 dpi, a one-pixel neighbourhood, and a 24-level per-channel tolerance. Use `--limit 3` with the same limit on the recording command for a smoke run.

Pass `--baseline <previous-report.json>` to detect new page-size mismatches, more differing lines on a page, page counts moving farther from Word, and increases of more than 0.1 percentage points in page-level pixel differences. The comparison checks the baseline's exact document set, manifest, Word PDF digests, font hashes and renderer versions. It fails for missing documents or regressions. Add `--require-reference-metadata` to verify the source and PDF digests from the Word recorder. Use `--without-word` to exercise either candidate path while the native cache is being prepared.

Pass `--require-exact` to require verified reference metadata and zero differences in page counts, word sequences per line, and RGB rasters at 96 DPI. The report includes the exact number of differing pixels and compared pixels alongside the tolerance-based score used to rank regressions.

Use `--clock` to match the reference export time for date and time fields and `--short-date-format` to match the reference machine's regional short date for linked chart axes. The report records both options in its comparison profile.

### Compare with LibreOffice Writer

[`writer-regressions.json`](../../scripts/docx-corpus/writer-regressions.json) adds 96 distinct DOCX fixtures from the same pinned LibreOffice Core revision. It covers Writer layout (24), OOXML import (20), OOXML export (24), editor behaviour (16), the Word 97 filter suite (8), cross-filter behaviour (3), and CJK text (1). The pinned release sample and its private baseline still run as before. LibreOffice's intentionally malformed equation fixture is excluded from PDF comparisons because its upstream test expects the document to fail to open.

The expanded fixtures also have a local Word 16.0.20625 reference set. Word exported 94
directly. Word opened `clearing-break-with-fly.docx` using Open and Repair, then exported it.
For `mathtype.docx`, Word rendered the document through Microsoft Print to PDF after its
fixed-format exporter returned an error. Both fallback PDFs have digest-checked sidecars
that identify the recording mode. Compare their page geometry and text with that mode in mind.
Include DejaVu Sans in the candidate font manifest for these references. Word uses its bold face
in `tdf136613.docx`, and a substitute changes the line heights and the table's right border.

Use a separate reference directory per renderer. Record with a fixed LibreOffice version and installed font set in an isolated environment with external networking disconnected. The recorder uses a disposable profile with very high macro security and automatic link updates disabled. Each PDF is checked before recording its source hash, PDF hash and LibreOffice version. It resumes from verified PDFs made with the same LibreOffice build. Use `--soffice` for a custom installation path and pass the console binary `soffice.com` on Windows.

```sh
python scripts/docx-corpus/manifest.py fetch <cache>/documents --manifest scripts/docx-corpus/writer-regressions.json
python scripts/docx-corpus/record-libreoffice.py <cache>/documents <cache>/libreoffice-references --manifest scripts/docx-corpus/writer-regressions.json
python scripts/docx-corpus/compare.py <cache>/libreoffice-references <output> <writer-report.json> --manifest scripts/docx-corpus/writer-regressions.json --reference-engine libreoffice --documents <cache>/documents
```

The comparison requires the LibreOffice sidecar and can use its own `--baseline`. To compare the same candidates with Word, use `-Manifest` on `record-word.ps1`, then use `compare.py` with the same `--manifest`, the Word reference directory and `--require-reference-metadata`. Omit `--documents` to reuse the candidate PDFs from the preceding run. Compare the reports per document to spot differences between the native renderers as well as gaps in ooxml. Keep font sets and versions stable when using these reports as regression baselines.

The headless candidate uses the final revision view. Native exports can show saved tracked deletions, which changes the extracted lines in fixtures such as `forum-mso-en-13192-min.docx`. Compare the same review view before treating those line differences as lost content.

### Check the browser viewer

From the repository root, build the core and UI packages and install Playwright Chromium.

```powershell
bun run build
bun run --cwd src/ui build
bun x --cwd viewers/docx playwright install chromium
```

Set the DOCX cache and a fresh directory for the browser's downloads. Run the Word browser test, then compare its results against the cached Word PDFs.

```powershell
$env:OOXML_DOCX_CORPUS_CACHE = '<cache>'
$env:OOXML_DOCX_CORPUS_VIEWER_OUTPUT = '<viewer-output>'
bun run --cwd viewers/docx test:browser public-corpus.spec.ts --workers=2
python scripts/docx-corpus/compare.py '<cache>/references' '<viewer-output>' '<viewer-report.json>' --viewer-layout
```

The test verifies each cached DOCX, opens it through the Word demo, and records the number of pages rendered in Print Layout. It downloads the candidate PDF through **File**, **Export**, and **Create PDF**. The browser blocks network requests outside the local demo and uses the installed system fonts. The report compares the downloaded PDFs with Word and tracks whether the on-screen page count agrees with Word and with the downloaded PDF. For a smoke run, set `OOXML_DOCX_CORPUS_LIMIT=3` and pass `--limit 3` to the comparison command.

When `OOXML_DOCX_CORPUS_VIEWER_OUTPUT` is unset, the browser spec runs one committed fixture.
Set `OOXML_DOCX_CORPUS_MANIFEST` to the absolute path to `writer-regressions.json` to run the expanded sample through the viewer. Use `--reference-engine libreoffice --viewer-layout` with that manifest to compare the downloaded PDFs and page counts with LibreOffice.

For exact parity, pass `--exact --require-reference-metadata` to the browser comparison
command and write the report to a separate file. This check requires the same page dimensions,
extracted text lines and on-screen page count, plus identical RGB pixels at 96 DPI. It reports
exact and raster-only match counts and exits with a failure if any document differs.

For a browser comparison with the same font files Word uses, set
`OOXML_DOCX_CORPUS_FONTS` to the local font manifest and pass `--fonts` with that manifest to
the comparison. The browser supplies the files through the editor's `fonts` option before opening
each document. The comparison verifies a fingerprint of the manifest and its font bytes against
the browser results. Keep these reports separate from the release baseline, which uses the
browser's installed fonts.

### Run the checks for each release

Each successful release batch dispatches **Word PDF corpus** (its `revision` input set to the published commit) as a run of its own on GitHub-hosted Windows; the release run itself does not wait for it or fail with it. The job reads `documents/`, `references/` and `release-baseline.json` from the private repository named by `OOXML_DOCX_CORPUS_CACHE_REPOSITORY`. The `word-corpus-read` environment holds `OOXML_DOCX_CORPUS_READ_KEY`, a read-only deploy key for that repository.

Measure the release baseline on the same hosted Windows image used for the browser check. The private cache retains the original desktop comparison as `desktop-baseline.json` for reference. The initial desktop and hosted runs used the same Word PDFs. The release job installs the PDF comparison versions recorded in the accepted baseline. Use the requirements file to evaluate dependency upgrades, then review a complete hosted measurement before adopting those versions for releases.

The workflow uploads the two JSON reports. A separate job advances both baselines together once both comparisons pass. Its `word-corpus-write` environment holds `OOXML_DOCX_CORPUS_WRITE_KEY`, a write-enabled deploy key for the same private repository. Restrict both environments to the `main` branch. The public workflow artifacts contain only JSON statistics. A failing corpus check leaves the accepted baseline and the published packages available.

Dispatch **Word PDF corpus** on `main` to check the cache and the current revision without advancing the baseline. A release-dispatched corpus run fails on any page that is worse than the accepted baseline, so a layout change that improves the corpus overall but moves some pages leaves every later corpus run red until the baseline advances. After reviewing that run's reports, dispatch the workflow on `main` with **accept** checked (`gh workflow run "Word PDF corpus" --ref main -f accept=true`). It compares the current revision again and advances the baseline only when every document compares and neither report has a lower `samePageCount` or `sameLines` or a higher `meanPixelDifference` than the accepted baseline; the run lists the page regressions it accepted as warnings. For an intentional manifest, Word reference, fonts, or renderer change, review a full comparison with the new setup before replacing the accepted baseline in private storage.

Run `python -m unittest discover -v -s scripts/docx-corpus` to check the harness with small generated PDFs.

### Regenerate the sample

Use the Parquet file from the [pinned SuperDoc revision](https://huggingface.co/datasets/superdoc-dev/docx-corpus/tree/86593bcc2041f2a134258574d7f368bedc694a02) and install PyArrow.

```sh
python scripts/docx-corpus/manifest.py select <train.parquet> --manifest <new-sample.json>
python scripts/docx-corpus/manifest.py add-libreoffice --manifest <new-sample.json>
python scripts/docx-corpus/manifest.py fetch <cache>/documents --manifest <new-sample.json> --pin
```

The LibreOffice selection keeps named feature cases and fills each collection with a seeded sample of the remaining DOCX files. The fetch command records the downloaded SHA-256 digests. Use a new reference set and baseline when the manifest changes.

Regenerate the expansion with `python scripts/docx-corpus/manifest.py select-writer-regressions --manifest <new-writer-sample.json>`, then fetch into a new cache with `--pin`. Selection excludes IDs already used by the release sample and uses its own seed.

## Excel

The [pinned manifest](../../scripts/xlsx-corpus/sample.json) contains 66 XLSX workbooks. The 54 Calc fixtures come from the [LibreOffice core test repository](https://github.com/LibreOffice/core/tree/8d2c7f9d472e7445b58f10df5fb1a365ebbb5573/sc/qa/unit). The other 12 are Excel-authored fixtures already in [the core test suite](../../src/core/xlsx/__fixtures__/). Each entry records its source path, feature group and SHA-256. The sample covers Strict OOXML, shared and dynamic array formulas, data tables, date systems, styles, validations, pivot tables, drawings, and worksheet print settings.

### Record the references

Use Python 3.11 or newer, Bun and an XLSX corpus cache outside the checkout. Record native references on a dedicated machine or VM with consistent fonts, locale and Excel printer settings. Fetch the inputs before running the reference applications offline. The corpus tooling keeps downloaded XLSX files and native PDFs in the local cache.

```powershell
$cache = 'D:/corpora/xlsx'
$soffice = 'C:/Program Files/LibreOffice/program/soffice.com'
python -m pip install -r scripts/docx-corpus/requirements.txt
python scripts/xlsx-corpus/manifest.py "$cache/documents"
python scripts/xlsx-corpus/references.py "$cache/documents" "$cache/calc" --soffice $soffice
pwsh -File scripts/xlsx-corpus/record-excel.ps1 -Documents "$cache/documents" -References "$cache/excel"
```

On Linux, use the `soffice` executable for Calc. On Windows, use `soffice.com` so the recorder can capture the version. Calc uses a disposable profile. Close Excel before running the recorder. It opens each workbook read-only using normal load with macros and external workbook link updates disabled, then calls `ExportAsFixedFormat` with the saved print areas. Each successful reference has a JSON sidecar with the workbook and PDF digests and the native application version. Excel also records sheet names, order and visibility. A workbook Excel rejects is recorded with its failure stage and is retried by the next recording run. [Excel Workbooks.Open](https://learn.microsoft.com/en-us/office/vba/api/excel.workbooks.open) · [Excel Workbook.ExportAsFixedFormat](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.exportasfixedformat)

### Measure a checkout

```powershell
python scripts/xlsx-corpus/run.py "$cache/documents" "$cache/results-1" `
  --calc "$cache/calc" --excel "$cache/excel" --soffice $soffice --fonts "$cache/fonts.json"
```

The run opens, saves and reloads each workbook through `ooxml-core`. It records reader warnings and the categories covered by `compareWorkbooks`, including formulas, cached values, effective cell formats, tables and validation. The workbook comparison also lists its coverage limits, which include drawings, PivotTables, page geometry and unmodelled parts. Excel's recorded worksheet inventory independently checks the reader's sheet names, order and visibility.

The PDF exporter runs on the original workbook. The report compares its output with each application's reference by page count, page size, extracted text and tolerant raster differences. Raster checks use the [Word corpus settings](#run-the-comparison). Zero printable pages are recorded as a page-count outcome. With `--soffice`, Calc also exports the saved workbook so the report can measure what the round trip changed in the same reference application. PDFs, saved XLSX files and `report.json` land in a fresh output directory. The report includes exporter warnings, omitted objects and substituted fonts when the exporter produces pages.

Calc uses the display DPI when it imports the five-pixel padding of a base column width and legacy VML control offsets. Pass `--display-dpi` to `references.py` with the DPI of the LibreOffice session that records the PDFs. The recorder saves that value in each reference sidecar and `run.py` passes it to the Calc print profile. References without a recorded setting use 96 DPI. This setting is independent of the raster comparison's DPI.

Excel and Calc can print different page counts from the same workbook. For example, Excel produces no printable pages for the all-rows-hidden fixture, and Calc produces a blank page. The headless exporter defaults to Excel print behavior. To measure the Calc print profile against the recorded Calc PDFs, use a separate output directory and baseline.

```powershell
python scripts/xlsx-corpus/run.py "$cache/documents" "$cache/calc-results-1" `
  --calc "$cache/calc" --print-profile calc --fonts "$cache/fonts.json"
```

Call `exportXlsxPdf(workbook, { printProfile: 'calc' })` to use the same profile in an application. The profile uses Calc-style grid measurements, includes hidden drawing bounds in the print area, and skips empty pages when other pages contain printable content. The exporter produces a single page with the worksheet's header and footer when the selected workbook would otherwise be empty. Supply Arial Narrow in the font manifest to use it where the native Calc references substitute it for Aptos Narrow. The Chinese measure caption in `excel-pivot-captions-zh-compact` uses Microsoft YaHei in the native reference. Include the installed `msyh.ttc` as family `Microsoft YaHei` or supply an embeddable CJK font with the required glyphs.

Pass `calcDisplayDpi` when the target Calc session uses a display DPI other than 96.

`--calc`, `--excel` and `--fonts` can be omitted for a core-only run. `--soffice` requires `--calc` and the Calc version used to record those references. `fonts.json` uses the [Word font manifest format](#prepare-the-local-cache). Pass the same `--limit` to the Python commands and `-Limit` to the Excel recorder for a smoke run. Native PDF content can vary with printers, fonts, locale and volatile date or time fields. The headless run uses a fixed date and locale.

For a native Excel reopen check, point the recorder at the run directory. It verifies each saved workbook against the run report before opening it and writes the results to a separate reference directory.

```powershell
pwsh -File scripts/xlsx-corpus/record-excel.ps1 -RoundTripRun "$cache/results-1" -References "$cache/excel-reopened"
```

An initial run reports all failures and returns a nonzero exit code for incomplete checks. Review the full report before accepting it as a baseline. Pass `--baseline <previous-report.json>` on a later run to detect new failures, increased round-trip differences and worsened PDF measurements. The baseline checks the case list, manifest, renderer and font fingerprints, reference versions and reference PDF hashes. Keep the baseline and reference PDFs together.

Run `python -m unittest discover -v -s scripts/xlsx-corpus` to exercise manifest validation, checksum checks and the comparison gate without downloading workbooks or starting Office applications.

## PowerPoint

The [sample manifest](../../scripts/pptx-corpus/sample.json) pins 12 PPTX fixtures from LibreOffice's
Impress QA suite by upstream revision, path and SHA-256. It covers bullet indentation, rotated text,
group transforms, cropped and transparent pictures, tables, chart colors, SmartArt, themes, text
fitting and vertical layouts. The inputs stay in a local cache. [LibreOffice Impress QA fixtures](https://github.com/LibreOffice/core/tree/8d2c7f9d472e7445b58f10df5fb1a365ebbb5573/sd/qa/unit/data/pptx)

### Fetch the fixtures

Use Python 3.11 or newer and install the PDF comparison tools. The fetch command checks the pinned
digest of each cached and downloaded deck. It downloads from `raw.githubusercontent.com`.

```powershell
python -m pip install -r scripts/docx-corpus/requirements.txt
$cache = 'D:/corpus/pptx'
python scripts/docx-corpus/manifest.py fetch "$cache/documents" --manifest scripts/pptx-corpus/sample.json
```

### Record PowerPoint and LibreOffice references

Run reference capture with network access disconnected. Use a Windows desktop with PowerPoint
installed and closed for the PowerPoint pass. It opens each deck read-only with macros disabled
and exports visible slides. LibreOffice uses a temporary user profile and the Impress PDF filter.
Use `soffice.com` with its full path on Windows or `soffice` on the Unix `PATH`. Keep the same
installed fonts and application builds between captures. [PowerPoint SaveAs method](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.presentation.saveas) · [LibreOffice PDF export parameters](https://help.libreoffice.org/latest/en-GB/text/shared/guide/pdf_params.html)

```powershell
python scripts/pptx-corpus/run.py record powerpoint "$cache/powerpoint" "$cache/documents"
python scripts/pptx-corpus/run.py record libreoffice "$cache/libreoffice" "$cache/documents" --soffice 'C:/Program Files/LibreOffice/program/soffice.com'
```

Each reference has a JSON sidecar recording the app version, source SHA-256 and PDF SHA-256.
The recorder can resume a partial cache. Use a fresh reference directory when changing app builds.
PowerPoint 16.0.20625.20142 rejects `predefined-table-style.pptx` with `0x80CB8002` at open.
Its PowerPoint sidecar records that exact rejection. The deck still runs through the ooxml-core
export and LibreOffice comparison.

### Export and compare

```powershell
python scripts/pptx-corpus/run.py compare "$cache/candidates" "$cache/report.json" "$cache/documents" --powerpoint "$cache/powerpoint" --libreoffice "$cache/libreoffice"
```

The runner opens each deck with `PptxHandler` and exports through `exportPptxPdf`. The report records
omissions and font substitutions, plus page counts, page sizes, extracted text lines and raster
differences against each supplied reference engine. Raster comparison uses 96 dpi with a one-pixel
neighborhood and a per-channel tolerance of 24. Use `--fonts` with the [Word corpus font manifest
format](#prepare-the-local-cache) to supply embeddable TrueType fonts.

Use `--limit 3` on both commands for a smoke run. The comparison accepts either reference directory
independently, and it validates the headless exports on their own when neither is provided.

Once a report has been reviewed, pass a copy as `--baseline` to detect new page size differences,
an increase in page count error or text line differences, or a raster difference increase greater
than 0.1 percentage points on a page. Baselines bind the exact fixture set, renderer versions,
fonts and reference PDFs. Export failures and missing references fail the run. A report without a
baseline measures current differences. The corpus checks headless PDF output for these decks.
The existing PowerPoint [fixture round-trip suite](../../src/core/pptx/__tests__/integration/fixture-corpus-roundtrip.ts)
covers save and reopen behavior.

Keep fixtures, reference PDFs, candidate PDFs and accepted baselines outside the checkout.

### Interpret differences between reference apps

When both references open, `referenceAgreement` measures them directly with the same page,
text and raster checks used for the candidate. Each page with differing extracted lines can
also identify circle-marker encoding, line order, wrapping, or a content difference. Exact line
counts and the baseline checks still use the original extracted lines.

The two apps can export different PDFs from the same bytes. On slide 17 of `TextFittingStored.pptx`,
PowerPoint keeps the authored size and wraps each paragraph. Impress shrinks the text and puts
each paragraph on one line. Headless export follows the saved DrawingML normal-autofit scale,
including the implied 100% when the scale is omitted. The Impress comparison still records that
line difference. [DrawingML normal autofit](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.normalautofit)

The slide in `chart_pt_color_bg1.pptx` maps its inherited background to the dark theme color.
PowerPoint and the headless export render it black, and Impress renders it white. The headless
export draws the saved doughnut slice spacing and matches PowerPoint within the corpus raster
tolerance. The strict Impress comparison still measures the native background difference.

`bullet-indent.pptx` has three distinct encodings of the same visible circle across the
references and the candidate. The headless export uses measured advances for supported typefaces
when it falls back to standard PDF fonts. Compare using a fixed `--fonts` profile to measure
layout with the selected fonts and compare the glyph shapes themselves.

```powershell
python -m unittest discover -v -s scripts/pptx-corpus
```

Word and LibreOffice also differ on missing bookmark fields in `tdf164905`, equation punctuation in
`tdf170171` and tab-separated text in `tdf106690-cell`. The Word export follows Word there.
