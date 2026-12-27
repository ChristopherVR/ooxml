# PDF export (Word, Excel and PowerPoint)

Headless PDF exporters live in `ooxml-core/docx/pdf-export`, `ooxml-core/xlsx/pdf-export` and
`ooxml-core/pptx/pdf-export`. Each runs in Node without a browser or canvas, takes an open document,
workbook or presentation model, and returns `{ bytes, report }`.

For font embedding and substitution rules across all three products, see
[font-loading.md](./font-loading.md).

## Word (`ooxml-core/docx/pdf-export`)

`exportDocxPdf(model, options)` (`src/core/docx/pdf-export/export-pdf.ts`; File > Export > Create a
PDF) lays the document out without the editor. Given `fonts` and no `measurer`, it measures with
those font files (`createFontFileMeasurer`), so line and page breaks come from the fonts it embeds;
`report.fontMeasurement` lists how each family was measured (`supplied`, `mapping`, `substitute` or
`estimated`). Output is deterministic for the same input, `fonts` and `now`. See the Node example
and Word comparison in `docs/docx/api.md` (Save as PDF in Node).

### PDF/A and PDF/UA

`exportDocxPdf(model, { pdfA: true })` (File > Export > Create a PDF with "PDF/A compliant") writes
an ISO 19005-2 (PDF/A-2) file. This section describes what that includes, how it is checked, and
what it does not claim.

#### What the file contains

- XMP metadata (`src/core/pdf/write/pdf-archive.ts`), uncompressed, with `pdfaid:part` 2 and the
  title, author, subject, keywords, producer and dates of the document information dictionary. Both
  copies are written from the same cleaned value (`infoText`): characters XML cannot hold (control
  characters, U+FFFE, U+FFFF) are dropped and unpaired surrogates become U+FFFD, so the dictionary
  and the XMP always agree (ISO 19005-2 6.6.2.3).
- An sRGB IEC61966-2.1 output intent (`pdf-srgb-icc.ts`): every colour the export writes is
  DeviceRGB or DeviceGray, and the output intent makes them device-independent. Transparency
  (watermarks, translucent fills, PNG alpha as soft masks) is allowed in PDF/A-2 and uses it.
- The trailer's file identifier, PDF 1.7 header, Flate compression only (no LZW), no encryption, no
  JavaScript, no external content.
- Fonts embedded as TrueType subsets (`pdf-embedded-font.ts`) with widths taken from the font
  program and a ToUnicode map for every character.
- Notes (comments) with their own appearance stream and the print flag; links with the print flag.

#### Conformance level and fonts

PDF/A requires every font to be embedded, and the export can only embed font files the host supplies
(`fonts`, see [font-loading.md](./font-loading.md)). With `pdfA`, text in a family no supplied font
is named for (a heading in Segoe UI, a chart in Aptos Narrow) is written with a supplied font that
has its characters, reported in `report.substitutedFonts`, instead of an unembedded standard PDF
font. Without `pdfA`, a family whose substitute (`fontSubstitutions`, then the substitution table:
Carlito for Calibri, Liberation Serif for Times New Roman...) is supplied is written with that file,
as Word substitutes a missing font; any other keeps a standard font.

The level the file declares follows what it contains (`pdfALevel`):

| Text in the file                      | Declares     | `report.pdfA`                                           |
| ------------------------------------- | ------------ | ------------------------------------------------------- |
| All in embedded fonts                 | PDF/A-2**u** | `{ conformant: true, part: 2, level: 'U', issues: [] }` |
| Some in standard fonts (not embedded) | PDF/A-2b     | `conformant: false`, the families in `issues`           |

Level U is level B plus a Unicode mapping for every character; every embedded font carries a
ToUnicode map, so a file that meets B meets U. Passing `pdfALevel: 'A'` checks the additional
PDF/A-2a requirements (structure tags, a document language and alternative text on every figure) and
declares level A only when all of them are met, otherwise falling back to level U or B and listing
the unmet requirements in `report.pdfA.issues`.

#### Select a PDF/A profile

Pass `pdfA: { part: 2, level: 'B' }` for PDF/A-2b. Parts 2 and 3 accept levels A, B and U. Part 1
accepts levels A and B and writes embedded font CID sets. If the page uses transparency, the
exporter preserves it in PDF/A-2 and records the change in `report.pdfA.issues`.

PDF/A-3 accepts associated files. Give each attachment a unique `name`, a `mimeType`, its `data`
bytes, and a `relationship`. Optional fields include `description` and `modifiedAt`.

```ts
const { bytes, report } = await exportDocxPdf(model, {
	fonts,
	pdfA: { part: 3, level: 'B' },
	attachments: [
		{
			name: 'invoice.xml',
			mimeType: 'application/xml',
			data: invoiceXml,
			relationship: 'Alternative',
		},
	],
});
```

Use `xmpExtensions` to append RDF descriptions for an XMP profile. Include the extension schema
declaration that defines any custom properties. The exporter validates the XML and reserves its
generated metadata namespaces. Use veraPDF to validate the resulting archive.

Passing `pdfUa: true` checks PDF/UA-1 (ISO 14289-1) conformance (structure tags, embedded fonts,
document title, language and alternative text on every figure). When all requirements are met, it
writes the PDF/UA-1 identification schema (`pdfuaid:part` = 1) in XMP and sets
`report.pdfUa.conformant` to `true`; otherwise it omits the claim and lists the issues in
`report.pdfUa.issues`.

The Visio viewer's File > Export > PDF has the same box. It never leaves a page in a standard font:
a page whose text no supplied font covers becomes a picture with its text as an invisible layer (it
stays selectable and searchable), and a file with a page PDF/A does not
allow (`pdfAPageIssues`: a side over 200 inches) is written without the PDF/A claim.

#### Validating with veraPDF

`scripts/checks/pdfa-validate.mjs` exports two corpora with `pdfA: true` and validates them with
[veraPDF](https://verapdf.org), the open-source reference validator. The Word corpus
(`src/core/docx/pdf-export/__fixtures__/pdfa-corpus.ts`) covers embedded fonts with accented and
non-WinAnsi characters, Unicode and XML-special metadata, a PNG with alpha and a JPEG, a table,
hyperlinks and links to bookmarks, the outline, the structure tree, headers, footers, a footnote,
tracked changes and comment notes (markup), a chart, shapes and a text box, a translucent text
watermark and a gradient fill. A second corpus
(`src/ui/src/visio/__fixtures__/pdfa-corpus.ts`, written as `visio-*.pdf`) covers the Visio export:
shapes with text, linear, radial and region gradients in fills and outlines (opaque, translucent and
fading), arrowheads, a shadow, a glow, soft edges, a reflection, and a page kept as a picture with a
text layer. The script also explicitly requests and validates PDF/A-1b, PDF/A-2b and
PDF/A-3b. The PDF/A-3b case includes an associated invoice XML file and a declared XMP extension
schema. A control file in standard fonts must fail.

The script never downloads veraPDF. To install it (it needs Java 11 or later):

1. Download `https://software.verapdf.org/releases/verapdf-installer.zip` and unzip it.
2. Install the command line unattended,
   `java -jar verapdf-izpack-installer-<version>.jar auto-install.xml`, with an `auto-install.xml`
   that selects the "veraPDF CLI" pack (see
   [automated installation](https://docs.verapdf.org/install/#automated-installation)).
3. Run it:

```sh
VERAPDF=/path/to/verapdf node scripts/checks/pdfa-validate.mjs
# options: --out <dir>  --flavours 2b,2u,2a,ua1  --fonts <a.ttf:b.ttf> | --fonts synthetic
```

`VERAPDF` names the `verapdf` (or `verapdf.bat`) command or the folder it is installed in. The fonts
are those given with `--fonts` or `PDFA_FONTS`, else a system sans-serif font when one is found,
else the corpus's synthetic TrueType font. The script exits with 1 if a requested basic profile
fails, a legacy corpus file fails PDF/A-2b, or the control passes PDF/A-2b. Further checks on the
legacy corpus are informational. The unit tests (`pdfa-corpus.test.ts`) also check the export report
and declared level without veraPDF.

Baseline results (veraPDF 1.30.4, 7 corpus documents plus control file, with Arial and with the
synthetic font): PDF/A-2b passes 7/7, PDF/A-2u passes 7/7 (declared U), PDF/A-2a only flags 6.6.4
when A is not declared, and the control file fails 2b (6.2.11.4.1, fonts not embedded) with
`conformant: false`. PDF/UA-1 is informational unless `pdfUa: true` is passed; page borders, line
numbers, watermarks and floats behind the header and footer are pagination artifacts (7.1).

---

## Excel and PowerPoint in Node (`ooxml-core/xlsx/pdf-export`, `ooxml-core/pptx/pdf-export`)

```ts
import { readFile, writeFile } from 'node:fs/promises';
import { PptxHandler } from 'ooxml-core/pptx';
import { exportPptxPdf } from 'ooxml-core/pptx/pdf-export';
import { loadWorkbook } from 'ooxml-core/xlsx/load';
import { exportXlsxPdf } from 'ooxml-core/xlsx/pdf-export';

const workbook = await loadWorkbook(await readFile('report.xlsx'));
const workbookPdf = await exportXlsxPdf(workbook, { sheets: 'visible', fileName: 'report.xlsx' });
await writeFile('report.pdf', workbookPdf.bytes);

const slideBytes = new Uint8Array(await readFile('briefing.pptx'));
const handler = new PptxHandler();
const presentation = await handler.load(slideBytes.buffer);
const slidePdf = await exportPptxPdf(presentation, {
	layout: 'slides',
	loadImage: (path) => handler.getMediaArrayBuffer(path),
});
await writeFile('briefing.pdf', slidePdf.bytes);
```

`exportPptxFilePdf(bytes, options)` does the PowerPoint part in one call: it opens the file (every
kind `PptxHandler` opens), prints it with its own pictures and closes it. It takes the options of
`exportPptxPdf` (`loadImage` replaces the file's own pictures) and `load`, the options of `PptxHandler.load`, for a `password` or
`limits`. It rejects when the file is protected and no password is given, past a limit, or not a
presentation.

`exportDocxPdf(model, { maxPages })` stops the Word layout at the first page past `maxPages` and
rejects with a `DocxPageLimitError` (`code: 'page-limit'`), for documents from untrusted sources. There
is no limit by default; any other value than a positive integer or `Infinity` is a `RangeError`.

To limit time or work, pass `onPage(pages)` to `exportDocxPdf` or `onSlide(slide)` to the PowerPoint
exports and throw from it: the export rejects with that error. They are called before each page or slide
(a Word page more than once, as it is laid out and written). Throw synchronously: a returned promise
is not awaited. The number of pages can go down again, as when a section is laid out by itself. An `AbortSignal` cannot stop the Word
layout, which lets no timer run.

Pass `fonts` with TrueType bytes and `fontSubstitutions` to control font selection. `pdfA: true`
requests PDF/A-2 and the report says whether the exporter embedded every font. Validate archived
documents against the profile you need.

The Excel and PowerPoint exporters also take the picture settings shared with the other PDF writers
(`optimizeFor`: `standard` or `minimumSize`, `targetPpi`, `jpegQuality`) and `now`, which dates the
header and footer fields and the PowerPoint date fields. The PDF/A level (B or U) is not an option:
the file declares the level its content meets (see the PDF/A section above). Excel's `maxPages`
caps the pages a sheet export may write.

### Excel options

`sheets` accepts `'visible'`, `'active'`, `'all'`, or an array of zero-based indices. Call
`listXlsxPdfSheets(workbook)` to get the indices, names, and visibility. Empty sheets add zero
pages.

`printProfile` picks the print profile: `'excel'` (the default) or `'calc'`, which prints as
LibreOffice Calc does and takes `calcDisplayDpi` (default 96) for its display metrics.

The workbook's print settings control paper size, orientation, margins, scale, fit to pages, print
area, repeated titles, manual breaks, centring, headings, gridlines, and the page order. Header and
footer fields use `fileName`, `locale`, and `now` when supplied. The report lists the page count for
every selected sheet, layout approximations, and unsupported drawings. Print pagination shares the
workbook preview's rules. A fit-to-page limit replaces manual breaks on its axis. An axis set to
Automatic keeps its manual breaks.

Rich-text cells print each run in its own font, size, weight, slant, underline, strikethrough and
colour; superscript and subscript runs print at two thirds of their size, raised by half or lowered
by a fifth of the base size, as Excel's own PDF measures. Wrapped cells break their lines across
runs at the spaces between words, and each line is aligned on its own. A run with its own
properties is a complete font, so the cell's underline or theme font does not carry into it.
Rotated and vertically stacked text keeps its run styles. Stacked text breaks at grapheme
boundaries, so a combining mark stays with its letter across a run boundary.

Header and footer text uses the Normal style's font, and pictures (`&G`, from the sheet's
`legacyDrawingHF`) print in their section with the Excel profile. On Excel's 600 dpi device
the printed width is 40/39 of the authored width and the height is 41/39 of the authored
height. A picture immediately after text gains about 0.13 em in width. The exporter draws
PNG and JPEG pictures and rasterizes supported EMF and WMF pictures. It reports pictures it
cannot draw. The Calc profile omits header and footer pictures and reports the omission.

Two options stand in for what Excel takes from the machine rather than the file. Without them the
export assumes en-US and Letter, as before:

- `defaultPaperSize` is the paper size code (`9` for A4, `1` for Letter) for sheets without a
  `<pageSetup>` or with `paperSize="0"`, as Excel takes it from the default printer. A sheet's own
  paper size always wins, and a `<pageSetup>` that omits `paperSize` means Letter (the schema
  default), as Excel prints it whatever the printer. A Letter sheet fit to pages is fit onto A4
  when `defaultPaperSize` is 9, as Excel's PDF export fits it onto an A4 printer's paper.
- `locale` (a BCP 47 tag such as `de-DE`) sets the header and footer dates and the locale-aware
  parts of number formats: the decimal and group separators of `.` and `,` in a format code and of
  General (`#,##0.00` shows `1.800,00`), the short date of built-in formats 14 and 22 (`03.12.2026`)
  and the month and weekday names of `mmm`, `mmmm`, `ddd` and `dddd`. Quoted and escaped literals
  and explicit date codes such as `dd/mm/yyyy` are kept. The settings come from `Intl` (CLDR), so
  abbreviations can differ slightly from a Windows locale (`Dez.` rather than `Dez`). The workbook
  model keeps format codes, not ids, so a declared `m/d/yyyy` format is treated as built-in 14 (the
  writer saves it as id 14 too). Currency symbols of formats 5 to 8 and AM/PM designators are not
  localised. `numberFormatLocale(tag)` from `ooxml-core/xlsx` resolves the same settings for
  `formatValue` (its `locale` option) and `cellView` (`numberLocale`); `paginateWorksheet` takes
  `defaultPaperSize`.

### PowerPoint options

`slides` accepts `'all'`, an inclusive `{ from, to }` range, or an array of zero-based indices. Set
`includeHidden: true` to include hidden slides. Pass the data of a full load: data from a load with
`slideIndices` is rejected, so select slides here instead. `layout` accepts `'slides'`, `'notes'`,
or `{ handouts: 1 | 2 | 3 | 4 | 6 | 9 }`.

Node and the viewer share slide selection, the slide renderer, page assembly, bookmarks, link
annotations and PDF writing. Node provides each scene from the presentation model. The viewer
provides measured text, paths, images, and rasterized effects from the mounted slide. The core
renderer paints text, geometry, and images for both inputs. Web, mail and telephone links and
explicit jumps to included slides can appear on shapes and text ranges.

The Node export writes selectable text, pictures, vector drawings, bookmarks and supported links.
Text fields use the exported slide's number and title, with `now` for date and time fields. Notes
use the saved paper size, with slide-specific thumbnail and speaker-notes frames taking precedence
over master frames. Notes runs retain supported font faces, sizes and colors. Notes pages render
local print fields, inheriting their master frames when needed. Handouts use the saved paper size
and render the master fields once per sheet. Three-slide handouts place writing rules beside the
thumbnails in portrait and below them in landscape. The report lists omissions and simplified
effects.

Ordinary bar, column, line, area, radar, scatter, bubble, 2-D pie, and doughnut charts use the
shared chart painter. The PDF retains supported rich title runs and selectable category, axis, and
legend labels. Supported automatic layouts use PowerPoint-specific print spacing for the plot and
legend. Labels for authored trendline equations and R-squared values are selectable where supported.

Equations are drawn as text and lines, and the text stays selectable and searchable. Characters come
from the supplied fonts, then from the standard Times and Symbol fonts, which every PDF reader has.
An equation with a character that none of them has is written as `[Equation]`, and the report notes
it. PDF/A takes characters from the supplied fonts only, so supply a font with mathematical
characters there. Text highlights are painted behind their text.

Hebrew, Arabic and other right-to-left text is written in the order the slide shows it, with Arabic
letters joined, numbers readable and brackets the right way round, in slides, tables, charts, notes
and outlines. Supply a font that has the letters: without one the drawing with such text is left out
and the report says so. As in the Word and Excel PDFs, letter spacing is not added between joined
letters or before vowel marks.
Syriac and N'Ko are put in order, but their letters are not joined.

Use `loadImage` for images, media posters and OLE previews when the loaded model contains archive
paths. The exporter reads raster parts only for slides it exports and reuses repeated parts. It reads
embedded PNG or JPEG data URLs directly from model elements and combines fixed picture opacity with
source alpha. It applies bi-level conversion to PNGs and JPEGs, including combinations with
grayscale, fixed opacity, and luminance adjustment. External image URLs, invalid package paths and
unreadable parts are reported as omissions.

PDF tables apply solid fills and text colours from the table style to headers and banded rows. The
report notes when column emphasis, total rows or unsupported fills cause a table to use the static
renderer's fallback.
