# Compare Word PDF export against the public DOCX corpus

The sample manifest lists 240 documents from the [SuperDoc DOCX corpus](https://huggingface.co/datasets/superdoc-dev/docx-corpus).
It pins the dataset revision, the sampling seed, and the SHA-256 of each downloaded DOCX.
The download hashes are separate from the dataset IDs because the files served by the corpus host differ from the original bytes.

## Prepare the local cache

1. Run `python scripts/docx-corpus/manifest.py fetch <cache>/documents` with Python 3.11 or newer. The command requests the sample's document IDs from `docxcorp.us` and checks every download against the manifest.
2. On an isolated Windows runner with desktop Word, run `pwsh -File scripts/docx-corpus/record-word.ps1 -Documents <cache>/documents -References <cache>/references`. Install the chosen fonts in Word before recording. The command checks the source hashes and opens the documents read-only with macros and automatic link updates disabled.
3. Install PyMuPDF and Pillow in the comparison environment. Keep their versions fixed across comparisons.
4. To supply TrueType fonts to the exporter, add `<cache>/fonts.json`. Each entry has a `file` path relative to the manifest, a `family`, and optional `bold` and `italic` flags. Use the same font files as Word where their licences permit embedding.

Keep the DOCX cache and the Word PDFs outside version control. The dataset's ODC-BY licence covers its metadata. The individual documents have separate licensing terms.

## Run the comparison

```sh
python scripts/docx-corpus/compare.py <cache>/references <output> <report.json> --documents <cache>/documents --fonts <cache>/fonts.json
```

The report records the repository commit, document and page counts, whether words match line by line, and the share of pixels that differ. The pixel comparison renders both PDFs at 96 dpi and allows a one-pixel neighbourhood and a per-channel difference of 24. Use `--limit 3` with the same limit on the recording command for a smoke run.

For the next release, pass `--baseline <previous-report.json>` to detect new mismatches in page size or text lines, worse page counts, and increases of more than 0.1 percentage points in page-level pixel differences. The comparison checks the baseline's manifest, Word PDF digests, font hashes and renderer versions. It exits with a failure for missing documents or regressions.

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

The test verifies each cached DOCX, opens it through the Word demo, and records the number of pages rendered in Print Layout. It downloads the candidate PDF through **File**, **Export**, and **Create PDF**. The browser blocks network requests outside the local demo and uses the installed system fonts. The report compares the downloaded PDFs and tracks whether the on-screen page count matches Word. For a smoke run, set `OOXML_DOCX_CORPUS_LIMIT=3` and pass `--limit 3` to the comparison command.

When `OOXML_DOCX_CORPUS_VIEWER_OUTPUT` is unset, the browser spec runs one committed fixture.

## Run the checks before a release

Set the `OOXML_DOCX_CORPUS_CACHE` repository variable to the local cache path on a Windows Office runner. Save the previous release's headless and browser reports as `baseline.json` and `viewer-baseline.json` inside the cache. Dispatch **Word PDF corpus** at the release commit. The workflow uploads the two JSON reports. The documents and rendered PDFs stay on the runner.

## Regenerate the sample

Use the Parquet file from the [pinned dataset revision](https://huggingface.co/datasets/superdoc-dev/docx-corpus/tree/86593bcc2041f2a134258574d7f368bedc694a02).
Install PyArrow and run `python scripts/docx-corpus/manifest.py select <train.parquet> --manifest <new-sample.json>`. To record the downloaded file digests, run the fetch command with `--manifest <new-sample.json> --pin` and a fresh cache directory. A new manifest needs a new reference set and baseline.
