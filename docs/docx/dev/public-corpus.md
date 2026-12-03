# Compare Word PDF export against the public DOCX corpus

The sample manifest for [issue #492](https://github.com/ChristopherVR/ooxml/issues/492) pins 384 DOCX files from four collections.

The [Word and PDF parity handover](word-parity-handover.md) records the latest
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

## Prepare the local cache

1. Run `python scripts/docx-corpus/manifest.py fetch <cache>/documents` with Python 3.11 or newer. It downloads missing files from `docxcorp.us` and `raw.githubusercontent.com` and verifies all cached and downloaded bytes against the manifest.
2. On an isolated Windows VM with desktop Word, install the chosen fonts, close Word, and disconnect external network access for recording. Run `pwsh -File scripts/docx-corpus/record-word.ps1 -Documents <cache>/documents -References <cache>/references`. Word opens the verified inputs read-only with macros and automatic link updates disabled. Each PDF has a JSON sidecar with the source SHA-256, PDF SHA-256, and Word version and build. Rerun with the same Word build to resume a partial capture.
3. Install `python -m pip install -r scripts/docx-corpus/requirements.txt` in the comparison environment. Keep the browser and installed fonts consistent across runs.
4. To supply TrueType fonts to the headless exporter, add `<cache>/fonts.json`. Each entry has a `file` path relative to the manifest, a `family`, and optional `bold` and `italic` flags. Use the same font files as Word where their licences permit embedding.

Keep local corpus files outside the public ooxml checkout. Store the release inputs and Word reference PDFs in the approved private cache. Keep candidate PDFs in temporary run output. SuperDoc's ODC-BY licence covers its metadata. The individual public documents have separate licensing terms. LibreOffice fixture provenance is preserved in both manifests.

## Run the comparison

```sh
python scripts/docx-corpus/compare.py <cache>/references <output> <report.json> --documents <cache>/documents --fonts <cache>/fonts.json
```

The report records the commit, document and page counts, the number of documents with identical lines, and the share of pixels that differ. It groups totals by source and records metrics per document and page. Text comparison matches normalized word sequences at corresponding line positions on each page and ignores whitespace-only extraction artifacts. Raster comparison uses 96 dpi, a one-pixel neighbourhood, and a 24-level per-channel tolerance. Use `--limit 3` with the same limit on the recording command for a smoke run.

Pass `--baseline <previous-report.json>` to detect new page-size mismatches, more differing lines on a page, page counts moving farther from Word, and increases of more than 0.1 percentage points in page-level pixel differences. The comparison checks the baseline's exact document set, manifest, Word PDF digests, font hashes and renderer versions. It fails for missing documents or regressions. Add `--require-reference-metadata` to verify the source and PDF digests from the Word recorder. Use `--without-word` to exercise either candidate path while the native cache is being prepared.

Pass `--require-exact` to require verified reference metadata and zero differences in page counts, word sequences per line, and RGB rasters at 96 DPI. The report includes the exact number of differing pixels and compared pixels alongside the tolerance-based score used to rank regressions.

Use `--clock` to match the reference export time for date and time fields and `--short-date-format` to match the reference machine's regional short date for linked chart axes. The report records both options in its comparison profile.

## Compare with LibreOffice Writer

[`writer-regressions.json`](../../../scripts/docx-corpus/writer-regressions.json) adds 96 distinct DOCX fixtures from the same pinned LibreOffice Core revision. It covers Writer layout (24), OOXML import (20), OOXML export (24), editor behaviour (16), the Word 97 filter suite (8), cross-filter behaviour (3), and CJK text (1). The pinned release sample and its private baseline still run as before. LibreOffice's intentionally malformed equation fixture is excluded from PDF comparisons because its upstream test expects the document to fail to open.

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

## Check the browser viewer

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

## Run the checks for each release

Each successful release batch calls **Word PDF corpus** at the published commit on GitHub-hosted Windows. The job reads `documents/`, `references/` and `release-baseline.json` from the private repository named by `OOXML_DOCX_CORPUS_CACHE_REPOSITORY`. The `word-corpus-read` environment holds `OOXML_DOCX_CORPUS_READ_KEY`, a read-only deploy key for that repository.

Measure the release baseline on the same hosted Windows image used for the browser check. The private cache retains the original desktop comparison as `desktop-baseline.json` for reference. The initial desktop and hosted runs used the same Word PDFs. The release job installs the PDF comparison versions recorded in the accepted baseline. Use the requirements file to evaluate dependency upgrades, then review a complete hosted measurement before adopting those versions for releases.

The workflow uploads the two JSON reports. A separate job advances both baselines together once both comparisons pass. Its `word-corpus-write` environment holds `OOXML_DOCX_CORPUS_WRITE_KEY`, a write-enabled deploy key for the same private repository. Restrict both environments to the `main` branch. The public workflow artifacts contain only JSON statistics. A failing corpus check leaves the accepted baseline and the published packages available.

Dispatch **Word PDF corpus** on `main` to check the cache and the current revision without advancing the baseline. For an intentional manifest, Word reference, fonts, or renderer change, review a full comparison with the new setup before replacing the accepted baseline in private storage.

Run `python -m unittest discover -v -s scripts/docx-corpus` to check the harness with small generated PDFs.

## Regenerate the sample

Use the Parquet file from the [pinned SuperDoc revision](https://huggingface.co/datasets/superdoc-dev/docx-corpus/tree/86593bcc2041f2a134258574d7f368bedc694a02) and install PyArrow.

```sh
python scripts/docx-corpus/manifest.py select <train.parquet> --manifest <new-sample.json>
python scripts/docx-corpus/manifest.py add-libreoffice --manifest <new-sample.json>
python scripts/docx-corpus/manifest.py fetch <cache>/documents --manifest <new-sample.json> --pin
```

The LibreOffice selection keeps named feature cases and fills each collection with a seeded sample of the remaining DOCX files. The fetch command records the downloaded SHA-256 digests. Use a new reference set and baseline when the manifest changes.

Regenerate the expansion with `python scripts/docx-corpus/manifest.py select-writer-regressions --manifest <new-writer-sample.json>`, then fetch into a new cache with `--pin`. Selection excludes IDs already used by the release sample and uses its own seed.
