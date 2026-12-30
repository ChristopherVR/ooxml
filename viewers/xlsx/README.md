<div align="center">

# Excel viewer and editor

**Edit spreadsheets in the browser. Change a value and see formulas and charts update together.**

[![CI](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml/badge.svg)](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml)
[![@christophervr/xlsx-react-viewer on npm](https://img.shields.io/npm/v/%40christophervr%2Fxlsx-react-viewer?label=%40christophervr%2Fxlsx-react-viewer)](https://www.npmjs.com/package/@christophervr/xlsx-react-viewer)
[![license](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](LICENSE)

[**Open Excel**](https://christophervr.github.io/ooxml/apps/excel/) · [**Try a sample**](#samples) · [**Packages**](#packages) · [**Quick start**](#quick-start) · [**Live demo**](https://christophervr.github.io/ooxml/xlsx/demo/) · [**Docs**](https://christophervr.github.io/ooxml/xlsx/) · [**Changelog**](CHANGELOG.md)

<a href="https://christophervr.github.io/ooxml/apps/excel/?sample=financial-model">
  <picture>
    <source media="(prefers-reduced-motion: reduce)" srcset="../../samples/thumbnails/financial-model.webp">
    <img src="../../docs/xlsx/public/hero-editor.gif" width="900" alt="Adding a chart and a SUM formula, then changing the values in Excel">
  </picture>
</a>

[OOXML Office](../../.github/README.md) · [Word](../docx/README.md) · **Excel** · [PowerPoint](../pptx/README.md) · [Visio](../visio/README.md) · [OpenTeams](../teams/README.md)

</div>

<!-- product-overview -->

[Open the five-year model](https://christophervr.github.io/ooxml/apps/excel/?sample=financial-model) and change an input. Follow the result through dependent formulas and charts. The workbook keeps numbers, formulas and display formats separate, so you can tell what a cell stores and what the grid shows.

**Optional AI.** Connect your model to the workbook tools and review edits before applying them. For files on disk, the [Excel MCP server](https://www.npmjs.com/package/xlsx-viewer-mcp) can preview how a proposed change affects dependent cells.

<!-- /product-overview -->

## Packages

**Install one package for your framework.** Each package includes the spreadsheet editor and workbook API. For React, keep the `@christophervr/` prefix in both the install command and the import. The other five viewer packages use unscoped names.

| Framework guide                                | Install                                        | Component or function        | Registry                                                              |
| ---------------------------------------------- | ---------------------------------------------- | ---------------------------- | --------------------------------------------------------------------- |
| [React 18+](packages/react/README.md)          | `npm install @christophervr/xlsx-react-viewer` | `SpreadsheetEditor`          | [npm](https://www.npmjs.com/package/@christophervr/xlsx-react-viewer) |
| [Vue 3.5+](packages/vue/README.md)             | `npm install xlsx-vue-viewer`                  | `SpreadsheetEditor`          | [npm](https://www.npmjs.com/package/xlsx-vue-viewer)                  |
| [Angular 19+](packages/angular/README.md)      | `npm install xlsx-angular-viewer`              | `SpreadsheetEditorComponent` | [npm](https://www.npmjs.com/package/xlsx-angular-viewer)              |
| [Svelte 5](packages/svelte/README.md)          | `npm install xlsx-svelte-viewer`               | `XlsxEditor`                 | [npm](https://www.npmjs.com/package/xlsx-svelte-viewer)               |
| [Solid 1.9](packages/solid/README.md)          | `npm install xlsx-solid-viewer`                | `SpreadsheetEditor`          | [npm](https://www.npmjs.com/package/xlsx-solid-viewer)                |
| [Plain JavaScript](packages/vanilla/README.md) | `npm install xlsx-vanilla-viewer`              | `mountEditor`                | [npm](https://www.npmjs.com/package/xlsx-vanilla-viewer)              |

### Excel without the editor

- [`@christophervr/xlsx-core`](https://www.npmjs.com/package/@christophervr/xlsx-core) lets you read and write workbooks in a script or worker. See the [core examples](packages/core/README.md).
- [`xlsx-viewer-mcp`](https://www.npmjs.com/package/xlsx-viewer-mcp) gives an MCP client access to Excel tools. See [server setup](mcp/README.md).

## Quick start

Start with a blank workbook in React 18 or newer. Add `.sheet { height: 80vh; }` to your stylesheet, enter a formula and download the result.

```bash
npm install @christophervr/xlsx-react-viewer
```

```tsx
import { useRef } from 'react';
import { SpreadsheetEditor, type EditorHandle } from '@christophervr/xlsx-react-viewer';

export function Budget() {
	const editor = useRef<EditorHandle>(null);
	return (
		<>
			<button onClick={() => void editor.current?.download('Budget.xlsx')}>Download</button>
			<SpreadsheetEditor ref={editor} className="sheet" />
		</>
	);
}
```

To open an existing workbook, pass a URL in `src`, file contents in `bytes` or a model in `workbook`. Use `saveBytes()` on the editor ref to send the result to your own storage. See the [bindings guide](../../docs/xlsx/bindings.md).

## Samples

Choose a sample to open it in Excel, or [download the files](https://christophervr.github.io/ooxml/samples/) to try in your own app.

<table>
<tr>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/excel/?sample=financial-model"><img alt="Five-year financial model in Excel" src="../../samples/thumbnails/financial-model.webp"><br><strong>Five-year financial model</strong></a></td>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/excel/?sample=sales-analysis"><img alt="Sales analysis in Excel" src="../../samples/thumbnails/sales-analysis.webp"><br><strong>Sales analysis</strong></a></td>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/excel/?sample=operations-tracker"><img alt="Operations tracker in Excel" src="../../samples/thumbnails/operations-tracker.webp"><br><strong>Operations tracker</strong></a></td>
</tr>
</table>

## Features

- **The Excel window:** ribbon with Tell me, Name Box, formula bar, grid with frozen panes, sheet tabs, status bar, File backstage, Find and Replace, undo and redo, read-only mode.
- **Formulas:** more than 500 functions with dynamic arrays, `LET` and `LAMBDA`; automatic or manual and iterative calculation. Each formula has a work budget, a slow calculation on open runs in a worker, and a slow recalculation after an edit runs in short steps while you keep working.
- **Formatting:** fonts, fills, borders, number formats, merged cells, tables, outline groups, data validation and conditional formatting with colour scales, data bars and icon sets.
- **Objects:** charts drawn from live values with Chart Design and a Format pane, SmartArt, shapes, pictures, sparklines, worksheet PivotTables, slicers, form controls linked to cells, and ink from the Draw tab.
- **Files:** `.xlsx`, `.xlsm` (macros require Enable Content), `.xltx`, password-protected workbooks, legacy `.xls` and `.xlsb` (saved as `.xlsx`), `.ods`, `.fods` and `.csv`.
- **Collaboration:** optional real-time co-editing between tabs or through a y-websocket compatible server you run ([collaboration](../../docs/xlsx/collaboration.md)).
- **Your storage:** `storage` and `fileProviders` send File > Save and Open to your backend, OneDrive or your own cloud places ([OneDrive](../../docs/xlsx/onedrive.md)).
- **Accessibility and languages:** F6 regions, Excel's shortcuts, a grid that reads as a table, forced-colours support; interface in English, French, German, Spanish, Simplified Chinese, Japanese and Korean.

## Status and limits

Excel is **Stable** under the [stability policy](../../docs/project/stability.md): a frozen API under semver, a [preservation guarantee](../../docs/xlsx/preservation.md), a written feature list and native Excel save and reopen checks. Importing `.xlsb`, `.ods` or `.fods` can drop charts and validation rules. Check the load notices before saving. Power Query stays inactive, PivotTables from external or OLAP sources are read-only, ink has no Ink to Math, and older OLE objects appear as placeholders. See [features and limitations](../../docs/xlsx/features.md) and the [parity checklist](../../docs/project/parity-checklist.md).

## Privacy and network use

Workbooks open, calculate, edit and save on the device, and nothing collects analytics or telemetry. The editor loads workers and on-demand code (languages, chart, PivotTable, picture and shape tools) from the page's own origin, downloads fonts only when the reader or the host (`googleFonts`) turns that on, registers font files the host supplies (`fonts`) without fetching anything unless an entry is a URL the host names, and otherwise contacts only destinations the host configures (`src`, `collaboration`, `fileProviders`, `imageProvider`, `customization.dataSources`, and the `customization.proofing` Spelling, Thesaurus and Translate providers, which receive text only after the reader starts the command; `customization.account` and `customization.help` links open only when clicked) or a sharing server the reader types in File > Share. Typing `@` in a comment asks only the host's `customization.people` provider, when there is one. See [PRIVACY.md](../../PRIVACY.md#word-excel-and-visio).

## Documentation

[Getting started](../../docs/xlsx/getting-started.md) · [Architecture](../../docs/xlsx/architecture.md) · [Framework bindings](../../docs/xlsx/bindings.md) · [Element API](../../docs/xlsx/api.md) · [Building blocks](../../docs/xlsx/building-blocks.md) · [Theming](../../docs/xlsx/theming.md) · [Localization](../../docs/xlsx/localization.md) · [Collaboration](../../docs/xlsx/collaboration.md) · [Features and limitations](../../docs/xlsx/features.md) · [Functions](../../docs/xlsx/functions.md) · [Preservation](../../docs/xlsx/preservation.md). The published site is https://christophervr.github.io/ooxml/xlsx/, and the [ooxml repository](https://github.com/ChristopherVR/ooxml#readme) covers the other products.

## Development

All Excel logic lives in `src/core/xlsx` and the editor DOM in `src/ui/src/xlsx`; this folder holds the bindings, packaging and docs site (see [AGENTS.md](AGENTS.md)).

```bash
bun install               # once, at the repository root
cd viewers/xlsx
bun run demo              # demo dev server; add ?framework=react|vue|angular|svelte|solid
bun run typecheck         # tsc and svelte-check
bun run test              # Vitest (binding contract tests)
bun run test:scripts      # publish guards and viewer script tests
bun run check:shared      # @christophervr/xlsx-core stays a logic-free re-export
bun run build             # production build of the demo
bun run build:packages    # build the publishable packages into packages/*/dist
bun run check:published   # tarballs import only allowed packages
bun run pack:smoke        # pack, install into a clean consumer, load .xlsx and .xls
bun run test:browser      # Playwright specs in e2e/xlsx (PLAYWRIGHT_PORT, default 4180)
bun run lint && bun run fmt:check
bun install --cwd docs && bun run --cwd docs docs:build   # docs site
```

The demo is `demos/xlsx/demo-vanilla` and the browser specs are `e2e/xlsx`, both at the repository root. Releases are automated ([releasing](../../docs/xlsx/releasing.md)).

## License

[Apache License 2.0](LICENSE). See [NOTICE](NOTICE) for attributions.
