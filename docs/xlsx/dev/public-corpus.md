# Excel workbook and PDF parity corpus

The [pinned manifest](../../../scripts/xlsx-corpus/sample.json) contains 66 XLSX workbooks. The 54 Calc fixtures come from the [LibreOffice core test repository](https://github.com/LibreOffice/core/tree/8d2c7f9d472e7445b58f10df5fb1a365ebbb5573/sc/qa/unit). The other 12 are Excel-authored fixtures already in [the core test suite](../../../src/core/xlsx/__fixtures__/). Each entry records its source path, feature group and SHA-256. The sample covers Strict OOXML, shared and dynamic array formulas, data tables, date systems, styles, validations, pivot tables, drawings, and worksheet print settings.

## Record the references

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

## Measure a checkout

```powershell
python scripts/xlsx-corpus/run.py "$cache/documents" "$cache/results-1" `
  --calc "$cache/calc" --excel "$cache/excel" --soffice $soffice --fonts "$cache/fonts.json"
```

The run opens, saves and reloads each workbook through `ooxml-core`. It records reader warnings and the categories covered by `compareWorkbooks`, including formulas, cached values, effective cell formats, tables and validation. The workbook comparison also lists its coverage limits, which include drawings, PivotTables, page geometry and unmodelled parts. Excel's recorded worksheet inventory independently checks the reader's sheet names, order and visibility.

The PDF exporter runs on the original workbook. The report compares its output with each application's reference by page count, page size, extracted text and tolerant raster differences. Raster checks use the [Word corpus settings](../../docx/dev/public-corpus.md#run-the-comparison). Zero printable pages are recorded as a page-count outcome. With `--soffice`, Calc also exports the saved workbook so the report can measure what the round trip changed in the same reference application. PDFs, saved XLSX files and `report.json` land in a fresh output directory. The report includes exporter warnings, omitted objects and substituted fonts when the exporter produces pages.

Calc uses the display DPI when it imports the five-pixel padding of a base column width and legacy VML control offsets. Pass `--display-dpi` to `references.py` with the DPI of the LibreOffice session that records the PDFs. The recorder saves that value in each reference sidecar and `run.py` passes it to the Calc print profile. References without a recorded setting use 96 DPI. This setting is independent of the raster comparison's DPI.

Excel and Calc can print different page counts from the same workbook. For example, Excel produces no printable pages for the all-rows-hidden fixture, and Calc produces a blank page. The headless exporter defaults to Excel print behavior. To measure the Calc print profile against the recorded Calc PDFs, use a separate output directory and baseline.

```powershell
python scripts/xlsx-corpus/run.py "$cache/documents" "$cache/calc-results-1" `
  --calc "$cache/calc" --print-profile calc --fonts "$cache/fonts.json"
```

Call `exportXlsxPdf(workbook, { printProfile: 'calc' })` to use the same profile in an application. The profile uses Calc-style grid measurements, includes hidden drawing bounds in the print area, and skips empty pages when other pages contain printable content. The exporter produces a single page with the worksheet's header and footer when the selected workbook would otherwise be empty. Supply Arial Narrow in the font manifest to use it where the native Calc references substitute it for Aptos Narrow. The Chinese measure caption in `excel-pivot-captions-zh-compact` uses Microsoft YaHei in the native reference. Include the installed `msyh.ttc` as family `Microsoft YaHei` or supply an embeddable CJK font with the required glyphs.

Pass `calcDisplayDpi` when the target Calc session uses a display DPI other than 96.

`--calc`, `--excel` and `--fonts` can be omitted for a core-only run. `--soffice` requires `--calc` and the Calc version used to record those references. `fonts.json` uses the [Word font manifest format](../../docx/dev/public-corpus.md#prepare-the-local-cache). Pass the same `--limit` to the Python commands and `-Limit` to the Excel recorder for a smoke run. Native PDF content can vary with printers, fonts, locale and volatile date or time fields. The headless run uses a fixed date and locale.

For a native Excel reopen check, point the recorder at the run directory. It verifies each saved workbook against the run report before opening it and writes the results to a separate reference directory.

```powershell
pwsh -File scripts/xlsx-corpus/record-excel.ps1 -RoundTripRun "$cache/results-1" -References "$cache/excel-reopened"
```

An initial run reports all failures and returns a nonzero exit code for incomplete checks. Review the full report before accepting it as a baseline. Pass `--baseline <previous-report.json>` on a later run to detect new failures, increased round-trip differences and worsened PDF measurements. The baseline checks the case list, manifest, renderer and font fingerprints, reference versions and reference PDF hashes. Keep the baseline and reference PDFs together.

Run `python -m unittest discover -v -s scripts/xlsx-corpus` to exercise manifest validation, checksum checks and the comparison gate without downloading workbooks or starting Office applications.
