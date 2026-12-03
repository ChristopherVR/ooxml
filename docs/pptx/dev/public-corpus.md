# PowerPoint PDF corpus

The [sample manifest](../../../scripts/pptx-corpus/sample.json) pins 12 PPTX fixtures from LibreOffice's
Impress QA suite by upstream revision, path and SHA-256. It covers bullet indentation, rotated text,
group transforms, cropped and transparent pictures, tables, chart colors, SmartArt, themes, text
fitting and vertical layouts. The inputs stay in a local cache. [LibreOffice Impress QA fixtures](https://github.com/LibreOffice/core/tree/8d2c7f9d472e7445b58f10df5fb1a365ebbb5573/sd/qa/unit/data/pptx)

## Fetch the fixtures

Use Python 3.11 or newer and install the PDF comparison tools. The fetch command checks the pinned
digest of each cached and downloaded deck. It downloads from `raw.githubusercontent.com`.

```powershell
python -m pip install -r scripts/docx-corpus/requirements.txt
$cache = 'D:/corpus/pptx'
python scripts/docx-corpus/manifest.py fetch "$cache/documents" --manifest scripts/pptx-corpus/sample.json
```

## Record PowerPoint and LibreOffice references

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

## Export and compare

```powershell
python scripts/pptx-corpus/run.py compare "$cache/candidates" "$cache/report.json" "$cache/documents" --powerpoint "$cache/powerpoint" --libreoffice "$cache/libreoffice"
```

The runner opens each deck with `PptxHandler` and exports through `exportPptxPdf`. The report records
omissions and font substitutions, plus page counts, page sizes, extracted text lines and raster
differences against each supplied reference engine. Raster comparison uses 96 dpi with a one-pixel
neighborhood and a per-channel tolerance of 24. Use `--fonts` with the [Word corpus font manifest
format](../../docx/dev/public-corpus.md#prepare-the-local-cache) to supply embeddable TrueType fonts.

Use `--limit 3` on both commands for a smoke run. The comparison accepts either reference directory
independently, and it validates the headless exports on their own when neither is provided.

Once a report has been reviewed, pass a copy as `--baseline` to detect new page size differences,
an increase in page count error or text line differences, or a raster difference increase greater
than 0.1 percentage points on a page. Baselines bind the exact fixture set, renderer versions,
fonts and reference PDFs. Export failures and missing references fail the run. A report without a
baseline measures current differences. The corpus checks headless PDF output for these decks.
The existing PowerPoint [fixture round-trip suite](../../../src/core/pptx/__tests__/integration/fixture-corpus-roundtrip.ts)
covers save and reopen behavior.

Keep fixtures, reference PDFs, candidate PDFs and accepted baselines outside the checkout.

## Interpret differences between reference apps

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
