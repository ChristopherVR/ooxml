# Compare Word PDF export against the public DOCX corpus

The sample manifest for [issue #492](https://github.com/ChristopherVR/ooxml/issues/492) pins 384 DOCX files from four collections.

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

Keep local corpus files outside the public ooxml checkout. Store the release inputs and Word reference PDFs in the approved private cache. Keep candidate PDFs in temporary run output. SuperDoc's ODC-BY licence covers its metadata. The individual public documents have separate licensing terms. LibreOffice fixture provenance is preserved in the manifest.

## Run the comparison

```sh
python scripts/docx-corpus/compare.py <cache>/references <output> <report.json> --documents <cache>/documents --fonts <cache>/fonts.json
```

The report records the commit, document and page counts, the number of documents with identical lines, and the share of pixels that differ. It groups totals by source and records metrics per document and page. Text comparison matches normalized word sequences at corresponding line positions on each page and ignores whitespace-only extraction artifacts. Raster comparison uses 96 dpi, a one-pixel neighbourhood, and a 24-level per-channel tolerance. Use `--limit 3` with the same limit on the recording command for a smoke run.

Pass `--baseline <previous-report.json>` to detect new page-size mismatches, more differing lines on a page, page counts moving farther from Word, and increases of more than 0.1 percentage points in page-level pixel differences. The comparison checks the baseline's exact document set, manifest, Word PDF digests, font hashes and renderer versions. It fails for missing documents or regressions. Add `--require-reference-metadata` to verify the source and PDF digests from the Word recorder. Use `--without-word` to exercise either candidate path while the native cache is being prepared.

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
