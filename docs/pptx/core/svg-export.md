---
title: SVG Export
description: Export PPTX slides to standalone SVG strings with the headless SvgExporter - no browser DOM required. A vector alternative to the viewer packages' raster export.
---

# SVG Export

`SvgExporter` renders parsed slides to **SVG XML strings** with no browser DOM. Output is built by string concatenation, so it runs in any JavaScript runtime - Node, Bun, Deno, Workers, and server-side pipelines - with zero extra dependencies.

::: tip Vector, not raster
This is the headless, dependency-free way to get a vector rendering of each slide. The framework bindings' raster export (PNG/PDF/GIF/video) rasterizes the live DOM with html2canvas and needs a browser; `SvgExporter` does not. See [/react/](/react/).
:::

## Export a deck: `exportDeckSvg`

`exportDeckSvg` draws slides with the context of their deck, and is what the CLI and the MCP tools use. Prefer it for files people will open in a browser.

```ts
import { exportDeckSvg, PptxHandler } from 'pptx-viewer-core';

const handler = new PptxHandler();
// Pictures are only decoded during the load when you ask for them.
const data = await handler.load(buffer, { eagerDecodeImages: true });

const { svgs, slideIndices, warnings } = await exportDeckSvg(data, { slideIndices: [0, 2] });
for (const { message, slides } of warnings) console.warn(message, slides);
```

| Option              | Default               | Purpose                                                                                                                                                  |
| ------------------- | --------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `includeHidden`     | `false`               | Include hidden slides. A hidden slide named in `slideIndices` needs it as well.                                                                          |
| `slideIndices`      | all                   | 0-based slides to export.                                                                                                                                |
| `defaultFontFamily` | the theme's body font | Font of text that names none.                                                                                                                            |
| `defaultFontSize`   | 24                    | Size in CSS pixels of text that names none.                                                                                                              |
| `now`               | the current time      | The date that date and time fields show.                                                                                                                 |
| `idPrefix`          | none                  | Becomes part of every id, so that slides of several decks fit in one page. ASCII letters, digits, `_` and `-` only: anything else throws a `RangeError`. |
| `limits`            | see below             | Lower `elements` and `characters` limits for the markup.                                                                                                 |

Compared with `SvgExporter.exportAll` it adds:

- table style fills, borders and text, table backgrounds, cell gradients, patterns, pictures and diagonal lines;
- charts drawn by the chart painter the PDF export uses, with axes, gridlines, legends and data labels;
- each shared table edge drawn once, a cell's own line before one of the table style, and rows that grow to hold their text (when a font has no measured widths, a row that looks one line too low keeps its saved height);
- right-to-left tables, with their first column at the right;
- text placed inside the shape's text rectangle and insets, with vertical anchoring, autofit, paragraph spacing, indents and field values;
- vertical text in every direction (turned, East Asian, Mongolian and stacked), in shapes and table cells;
- equations, superscripts and subscripts, highlights, text outlines and gradients, underline styles, and right-to-left lines;
- fallback fonts, so that a missing Office font becomes a similar one.

In SVG and headless PDF, a word wider than the available line breaks between whole characters,
even when its formatting changes partway through. For example, an identifier can wrap inside a
narrow table cell and push the next row down. A text box with `textWrap: 'none'` keeps the word
on one line. Explicit line breaks still apply.

The shadows, glow, soft edges, blur and reflections of shapes, text, pictures, lines, groups, tables, charts and SmartArt are written as SVG filters and mirrored copies. Scaled and skewed shadows and reflections lie where PowerPoint puts them. A mirrored copy is a reference (`<use>`) to the object, so it is written once; a slide holds copies of at most 20,000 elements (a copied filter counts as 100), and shadows and reflections past that are left out with a warning. Copies are hidden from screen readers (`aria-hidden`). A group casts one shadow around all its shapes (as in PowerPoint, a chart, table or SmartArt drawing directly in it gets none), and the text of a table is neither shadowed nor mirrored. The inner shadow and the reflection of a chart are not drawn, and the text of a SmartArt shape is missing from its reflection; both give a warning. The reflection of text starts at its baseline. Text columns, compound lines, picture bullets, and pattern and picture text fills are drawn. A picture that fills text is stretched over the whole line. TIFF, EMF and WMF pictures are written as PNG data.

`warnings` lists what is known to be left out or simplified, with 1-based slide numbers: 3-D formatting, effect overlays, combined effects (an effect DAG with siblings, blends or offsets is drawn as one list of effects), vertical text of WordArt, phonetic guides, the inner shadow and reflection of charts, SmartArt text in reflections, linked pictures, pictures that could not be converted (such as JPEG XR), and objects shown as a placeholder. Its `kind` is `missing` for content the file lacks, shows as a stand-in or cannot be read as authored (a linked picture, an equation that could not be drawn, phonetic guides), and `approximated` for content that is there and looks different (a shape drawn without its 3-D). A slide without a warning can still differ from PowerPoint, most often in line breaks when a font has no measured widths.

The markup the exporter writes has no script, event attribute or `foreignObject` and names no address outside the file. Linked pictures and link targets are left out, and a paint is only written when it is a plain colour or one of the file's own gradients and patterns. An SVG picture in the deck is embedded unchanged in a `data:` address, with any script it holds. Browsers do not run that script while the picture is shown as part of the slide, but do not take the picture out and open it as a page of its own without checking it. One slide is limited to 250,000 SVG elements and 128 Mi characters, and one export to 2 million elements and 512 Mi characters; backgrounds and objects past a limit are left out with a warning. An export also stops drawing after five minutes and warns about what it left out; `timeLimitMs` sets another limit. The clock is looked at between objects and while text is laid out, so one slow object can run past it: run the export of files you do not trust in a process or worker you can stop.

## API

`SvgExporter` draws single slides without the deck's context. It is a class with two static methods (verified against `src/core/pptx/converter/SvgExporter.ts`):

```ts
class SvgExporter {
	static exportSlide(
		slide: PptxSlide,
		width: number,
		height: number,
		options?: SvgExportOptions,
	): string;

	static exportAll(data: PptxData, options?: SvgExportOptions): string[];
}
```

- `exportSlide` renders one slide to a complete `<svg>` document string with `xmlns`, `xmlns:xlink`, a `viewBox`, and explicit `width`/`height`. Pass the viewport in pixels (typically `data.width` / `data.height`).
- `SvgExporter` writes the picture addresses it is given. In a browser the loader hands out `blob:` addresses, which stop working outside that page, so use `exportDeckSvg`, which embeds them, for files.
- `exportAll` iterates `data.slides`, applies the `slideIndices` filter, skips hidden slides unless `includeHidden` is set, and returns one SVG string per exported slide. Filtering happens **only** in `exportAll`; `exportSlide` always renders the slide you give it.

## `SvgExportOptions`

| Field                     | Type                               | Default                                | Purpose                                                                                                                             |
| ------------------------- | ---------------------------------- | -------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------- |
| `includeHidden`           | `boolean`                          | `false`                                | Include hidden slides when exporting all.                                                                                           |
| `slideIndices`            | `number[]`                         | -                                      | 0-based indices to export (`exportAll` only). Omit for all.                                                                         |
| `defaultFontFamily`       | `string`                           | `'Arial'`                              | Fallback font family when an element specifies no font.                                                                             |
| `defaultFontSize`         | `number`                           | `18`                                   | Fallback font size in CSS pixels when an element specifies no size.                                                                 |
| `transparentBackground`   | `boolean`                          | `false`                                | Omits the slide background, for a transparent Zoom preview.                                                                         |
| `backgroundPictureTiling` | `boolean`                          | `false`                                | Writes background picture tiles as separate elements, as the PDF writer expects.                                                    |
| `tileSize`                | `SvgTileSize`                      | `undefined`                            | Knows the pictures of the PDF writer, whose tiled pictures and picture fills repeat only with this.                                 |
| `hyperlinkColor`          | `string`                           | theme colour                           | Colour for linked runs that have no authored colour override.                                                                       |
| `wrapSmartArtLabels`      | `boolean`                          | `false`                                | Reflows SmartArt text in its authored frame when the host supplies the presentation fonts.                                          |
| `physicalTextSize`        | `boolean`                          | `false`                                | Applies text box insets and shrink-to-fit, for a physical-size export.                                                              |
| `textPaths`               | `boolean`                          | `true`                                 | Set `false` to disable WordArt text paths and envelopes, for consumers that only understand positioned text.                        |
| `measureText`             | `SvgTextMeasurer`                  | measured tables                        | Host font metrics. Headless exports fall back to the measured font tables.                                                          |
| `knowsTextWidth`          | `(text, font) => boolean`          | whether `measureText` returns a number | Tells whether `measureText` knows the font the deck names. A table row grows by a single line only for text whose widths are known. |
| `idNamespace`             | `number \| string`                 | element count                          | Part of every id. ASCII letters, digits, `_` and `-` only: `exportSlide` throws a `RangeError` for anything else.                   |
| `hasSymbolGlyph`          | `(family, character) => boolean`   | -                                      | Tells whether the output can draw a bullet with a native symbol font.                                                               |
| `substituteTextWidth`     | `SvgTextWidthOverride`             | -                                      | The authored advance to keep when a run is drawn with a substitute font.                                                            |
| `fieldText`               | `(segment) => string`              | -                                      | Resolves an authored text field (such as a slide number) for this slide.                                                            |
| `chartSvg`                | `(element) => string \| undefined` | default drawing                        | Supplies a chart's own SVG markup. An omitted result uses the default drawing.                                                      |
| `onPlaceholder`           | `(kind) => void`                   | -                                      | Reports each element whose drawing falls back to a placeholder.                                                                     |

## What gets rendered

Every element type in the model has a renderer; nothing throws on exotic content:

| Element type                                     | Rendering                                                                                     |
| ------------------------------------------------ | --------------------------------------------------------------------------------------------- |
| `text`, `shape`                                  | Shape body (fill/border via the preset geometry) plus laid-out text runs.                     |
| `connector`                                      | Routed path with `<marker>` line ends in their authored shape and size, shared in `<defs>`.   |
| `image`, `picture`                               | `<image>` element; PowerPoint picture effects become SVG `<filter>` defs.                     |
| `table`                                          | Grid of rects and text runs.                                                                  |
| `group`                                          | Recursively rendered children inside a transformed `<g>`.                                     |
| `ink`                                            | Ink stroke paths.                                                                             |
| `chart`                                          | Full inline chart rendering (falls back to a labelled placeholder if the data is incomplete). |
| `smartArt`                                       | SmartArt shape rendering (placeholder fallback).                                              |
| `ole`, `media`, `model3d`, `contentPart`, `zoom` | Preview/poster rendering (placeholder fallback).                                              |
| `unknown`                                        | Labelled placeholder box.                                                                     |
| slide background                                 | Solid colour rect, or the background image with `preserveAspectRatio="xMidYMid slice"`.       |

Hidden elements (`el.hidden`) are skipped, element `opacity` and flip/rotation transforms are applied on the wrapping `<g>`, and gradient and pattern fills become `<linearGradient>`, `<radialGradient>` and `<pattern>` definitions.

## Export all slides

```ts
import { PptxHandler, SvgExporter } from 'pptx-viewer-core';

const handler = new PptxHandler();
const data = await handler.load(buffer);

const svgs = SvgExporter.exportAll(data, { includeHidden: false });
console.log(`${svgs.length} slides exported`); // string[]
```

## Export a single slide

```ts
const svg = SvgExporter.exportSlide(data.slides[0], data.width, data.height, {
	defaultFontFamily: 'Inter',
});
```

## Write SVG files to disk (Node / Bun)

::: code-group

```ts [Node fs]
import { readFile, writeFile } from 'node:fs/promises';

import { PptxHandler, SvgExporter } from 'pptx-viewer-core';

const file = await readFile('deck.pptx');
const buffer = file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength);

const handler = new PptxHandler();
const data = await handler.load(buffer as ArrayBuffer);

const svgs = SvgExporter.exportAll(data);
await Promise.all(svgs.map((svg, i) => writeFile(`slide_${i + 1}.svg`, svg, 'utf8')));
```

```ts [Bun]
import { PptxHandler, SvgExporter } from 'pptx-viewer-core';

const buffer = await Bun.file('deck.pptx').arrayBuffer();

const handler = new PptxHandler();
const data = await handler.load(buffer);

const svgs = SvgExporter.exportAll(data);
await Promise.all(svgs.map((svg, i) => Bun.write(`slide_${i + 1}.svg`, svg)));
```

```ts [From raw bytes (no handler juggling)]
// The CLI command handler wraps load + export in one call:
import { handleExportSvg } from 'pptx-viewer-core/cli';

const { slideCount, svgs, warnings } = await handleExportSvg(bytes, {
	includeHidden: true,
	slideIndices: [0, 2],
});
```

:::

::: info In the browser
Since each SVG is just a string, you can drop it into the DOM (`el.innerHTML = svg`), wrap it in a `Blob` of type `image/svg+xml` for download, or convert it to a data URL. `exportDeckSvg` embeds the pictures, so its output is self-contained.
:::

## See also

- The [CLI](/core/cli) `export-svg` command wraps `exportDeckSvg` for one-shot file export (`pptx export-svg deck.pptx ./out`).
- The [Geometry Engine](/core/geometry) provides the preset-shape path evaluation the exporter uses for shape outlines.
