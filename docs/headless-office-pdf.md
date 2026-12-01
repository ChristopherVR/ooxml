# Export Excel and PowerPoint files to PDF in Node

Use the headless exporters with an open workbook or presentation model. Each returns PDF bytes and an export report.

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

Pass `fonts` with TrueType bytes and `fontSubstitutions` to control font selection. `pdfA: true` requests PDF/A-2 and the report says whether the exporter embedded every font. Validate archived documents against the profile you need.

## Excel options

`sheets` accepts `'visible'`, `'active'`, `'all'`, or an array of zero-based indices. Call `listXlsxPdfSheets(workbook)` to get the indices, names, and visibility. Empty sheets add zero pages.

The workbook's print settings control paper size, orientation, margins, scale, fit to pages, print area, repeated titles, manual breaks, centring, headings, gridlines, and the page order. Header and footer fields use `fileName`, `locale`, and `now` when supplied. The report lists the page count for every selected sheet, layout approximations, and unsupported drawings. Print pagination shares the workbook preview's rules. A fit-to-page limit replaces manual breaks on its axis. An axis set to Automatic keeps its manual breaks.

## PowerPoint options

`slides` accepts `'all'`, an inclusive `{ from, to }` range, or an array of zero-based indices. Set `includeHidden: true` to include hidden slides. Pass the data of a full load: data from a load with `slideIndices` is rejected, so select slides here instead. `layout` accepts `'slides'`, `'notes'`, or `{ handouts: 1 | 2 | 3 | 4 | 6 | 9 }`.

Node and the viewer share slide selection, the slide renderer, page assembly, bookmarks, link annotations and PDF writing. Node provides each scene from the presentation model. The viewer provides measured text, paths, images, and rasterized effects from the mounted slide. The core renderer paints text, geometry, and images for both inputs. Web, mail and telephone links and explicit jumps to included slides can appear on shapes and text ranges.

The Node export writes selectable text, pictures, vector drawings, bookmarks and supported links. Text fields use the exported slide's number and title, with `now` for date and time fields. Notes use the saved paper size, with slide-specific thumbnail and speaker-notes frames taking precedence over master frames. Notes runs retain supported font faces, sizes and colors. Notes pages render local print fields, inheriting their master frames when needed. Handouts use the saved paper size and render the master fields once per sheet. Three-slide handouts place writing rules beside the thumbnails in portrait and below them in landscape. The report lists omissions and simplified effects.

Ordinary bar, column, line, area, radar, scatter, bubble, 2-D pie, and doughnut charts use the shared chart painter. The PDF retains supported rich title runs and selectable category, axis, and legend labels. Supported automatic layouts use PowerPoint-specific print spacing for the plot and legend. Labels for authored trendline equations and R-squared values are selectable where supported.

Use `loadImage` for images, media posters and OLE previews when the loaded model contains archive paths. The exporter reads raster parts only for slides it exports and reuses repeated parts. It reads embedded PNG or JPEG data URLs directly from model elements and combines fixed picture opacity with source alpha. It applies bi-level conversion to PNGs and JPEGs, including combinations with grayscale, fixed opacity, and luminance adjustment. External image URLs, invalid package paths and unreadable parts are reported as omissions.

PDF tables apply solid fills and text colours from the table style to headers and banded rows. The report notes when column emphasis, total rows or unsupported fills cause a table to use the static renderer's fallback.
