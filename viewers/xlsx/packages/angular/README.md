# xlsx-angular-viewer

**Embed the Excel editor in Angular.** Open, calculate and save `.xlsx` workbooks in the browser. The editor also reads `.xlsm`, `.xltx`, legacy `.xls` and CSV files.

[![npm version](https://img.shields.io/npm/v/xlsx-angular-viewer.svg)](https://www.npmjs.com/package/xlsx-angular-viewer)
[![license](https://img.shields.io/npm/l/xlsx-angular-viewer.svg)](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/LICENSE)
[![types](https://img.shields.io/npm/types/xlsx-angular-viewer.svg)](https://www.npmjs.com/package/xlsx-angular-viewer)

[Live demo](https://christophervr.github.io/ooxml/xlsx/demo-angular/) · [Documentation](https://christophervr.github.io/ooxml/xlsx/) · [Angular guide](https://christophervr.github.io/ooxml/xlsx/frameworks/angular) · [Changelog](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/packages/angular/CHANGELOG.md) · [Report a bug](https://github.com/ChristopherVR/ooxml/issues)

[![The Excel editor in use: selecting a range, inserting a column chart, adding a SUM formula and changing values while the chart and the total update](https://raw.githubusercontent.com/ChristopherVR/ooxml/main/docs/xlsx/public/hero-editor.gif)](https://christophervr.github.io/ooxml/apps/excel/)

<!-- product-overview -->

[Open the five-year model](https://christophervr.github.io/ooxml/apps/excel/?sample=financial-model) and change an input. Follow the result through dependent formulas and charts. The workbook keeps numbers, formulas and display formats separate, so you can tell what a cell stores and what the grid shows.

**Optional AI.** Connect your model to the workbook tools and review edits before applying them. For files on disk, the [Excel MCP server](https://www.npmjs.com/package/xlsx-viewer-mcp) can preview how a proposed change affects dependent cells.

<!-- /product-overview -->

## Install

```bash
npm install xlsx-angular-viewer
```

- Peer dependency: `@angular/core` `>=19` (tested with Angular 22).
- Bundled: the `<xlsx-editor>` web component and the Angular adapter. Installed with it: `@christophervr/xlsx-core` (the workbook model, re-exported from this package), `ooxml-core` and `ooxml-ui`.
- Use one Excel editor package per application: each registers the same `<xlsx-editor>` element.

## Quick start

```ts
import { Component, ViewChild } from '@angular/core';
import { SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-budget',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<button (click)="download()">Download</button>
		<spreadsheet-editor
			style="display: block; height: 80vh"
			src="/files/budget.xlsx"
			fileName="Budget.xlsx"
			[(readOnly)]="readOnly"
			(dirtyChange)="dirty = $event"
		/>
	`,
})
export class BudgetComponent {
	@ViewChild(SpreadsheetEditorComponent) editor!: SpreadsheetEditorComponent;
	readOnly = false;
	dirty = false;
	download() {
		void this.editor.download('Budget.xlsx');
	}
}
```

Give `<spreadsheet-editor>` a block display and a height: the editor fills it and scrolls inside it. There is no stylesheet to import: the element carries its own styles. Without `src`, `bytes` or `workbook` the editor starts with a blank workbook.

## Props

| Input                                  | What it does                                                                                                                                                                                  |
| -------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `workbook`, `bytes`, `src`, `fileName` | What to show: a workbook model, file bytes or a URL, and the name used by the title bar, Save and Download (default `Book1.xlsx`).                                                            |
| `readOnly`                             | Opens in Viewing mode (default `false`).                                                                                                                                                      |
| `locale`                               | Interface language (see [Localisation](#localisation)).                                                                                                                                       |
| `theme`, `themeColors`                 | `light`, `dark` or `auto` (default), and `--xve-*` token overrides (see [Theming](#theming)).                                                                                                 |
| `showToolbar`, `showFormulaBar`        | Show or hide the ribbon and the formula bar (both default `true`).                                                                                                                            |
| `hiddenActions`, `ribbonAddIns`        | Hide ribbon commands by stable id, or add your own tabs after Excel's.                                                                                                                        |
| `customization`                        | Capabilities, hidden ribbon tabs (File included), extra File pages and context-menu commands.                                                                                                 |
| `storage`, `fileProviders`             | Send File > Save and Open to your own storage, and add OneDrive or your own cloud places to File > Open.                                                                                      |
| `collaboration`                        | Join a shared room while set; `null` leaves it.                                                                                                                                               |
| `imageProvider`                        | Opt in to `IMAGE` formulas with your own fetcher (without one they show `#BLOCKED!`).                                                                                                         |
| `googleFonts`                          | Turn font downloads off (`false`) or point them at Google Fonts or your mirror (`{ baseUrl }`); unset leaves it to the reader (off by default).                                               |
| `fonts`                                | Font files you supply (`{ family, data, bold?, italic? }`, `FontFace` or `{ family, src }`), used for layout, drawing and printing before the workbook is first shown. Keep the array stable. |
| `authorName`, `validateReplace`        | The author of new comments (default `Author`), and whether Replace applies data validation (default `false`).                                                                                 |

Props are forwarded only when their value changes, so a re-render never undoes what the user changed inside the editor (Editing or Viewing, theme, language, Customize Ribbon). Keep `customization`, `fileProviders` and `ribbonAddIns` stable between renders.

The component instance is the editor handle once the view is initialised. `[(readOnly)]` two-way binds the user's Editing / Viewing switch. The handle has `load(bytes, fileName?)`, `newWorkbook()`, `save()`, `saveBytes('xlsx' | 'csv' | 'ods')`, `download(fileName?)`, `markClean()`, `openCloudFile(file)`, `select(ref)`, `getSelection()`, `setActiveSheet(index)`, `getActiveSheet()`, `share()`, `setLiveEnabled(isEnabled)`, `undo()`, `redo()`, `canUndo()`, `canRedo()`, `getZoom()`, `setZoom(percent)`, `getMode()`, `setMode('edit' | 'view')`, and the `dirty` and `element` properties. A method called before the editor has mounted throws `Editor is not mounted`.

Full reference: [framework bindings](https://christophervr.github.io/ooxml/xlsx/bindings) and the [element API](https://christophervr.github.io/ooxml/xlsx/api).

## Events

| Output                  | Receives                                                                                                                 |
| ----------------------- | ------------------------------------------------------------------------------------------------------------------------ |
| `(workbookChange)`      | The edited `Workbook`.                                                                                                   |
| `(dirtyChange)`         | `true` while there are unsaved edits.                                                                                    |
| `(workbookLoad)`        | `{ workbook, fileName, sheetCount }` each time a file finishes opening (not for `newWorkbook()`).                        |
| `(modeChange)`          | The effective mode, `'edit'` or `'view'` (then `{ mode, locked }`).                                                      |
| `(zoomChange)`          | The shown sheet's zoom in percent (then `{ zoom, sheet }`).                                                              |
| `(workbookError)`       | An `Error` when a file or a `src` fetch fails to open.                                                                   |
| `(fileCommand)`         | The cancelable `file-command` event: call `$event.preventDefault()` to run New, Open, Save, Print and the rest yourself. |
| `(selectionChange)`     | `{ sheet, ref, active }`.                                                                                                |
| `(sheetChange)`         | `{ index, name }` of the new active sheet.                                                                               |
| `(readOnlyChange)`      | The user's Editing / Viewing choice; or use `[(readOnly)]`.                                                              |
| `(workbookWarning)`     | The loader's notes about content it could not read.                                                                      |
| `(ribbonAction)`        | `{ id }` of a command that ran.                                                                                          |
| `(ribbonCustomize)`     | The new hidden-action list after Customize Ribbon.                                                                       |
| `(ribbonAddIn)`         | `{ tab, command }` of a host tab command.                                                                                |
| `(collaborationChange)` | The sharing state.                                                                                                       |
| `(liveStatus)`          | Live changes (AutoSave): the state changed, such as saved, saving, waiting for a locked file or in conflict.             |
| `(ready)`               | The `<xlsx-editor>` element, once mounted.                                                                               |

See [callbacks and events](https://christophervr.github.io/ooxml/xlsx/bindings#callbacks-and-events).

## Reactive state

`state()` is a signal of the editor's state (`dirty`, `readOnly`, `mode`, `zoom`, `activeSheet`, `selection`, `loading`, `canUndo`, `canRedo` and `fileName`); it is `null` before the view initialises. `(error)` is the standard name for `(workbookError)`. `SpreadsheetEditorSignalsComponent` (`<spreadsheet-editor-signals>`) is the same editor written with signal `input()`s, a `model()` for `[(readOnly)]`, `output()`s and a `handle` field; `SpreadsheetEditorComponent` is unchanged. [More](https://christophervr.github.io/ooxml/xlsx/frameworks/angular#reactive-state).

## Open and save files

The editor opens `.xlsx`, `.xlsm` (macros never run), `.xltx`, password-protected workbooks, legacy `.xls`, OpenDocument `.ods` and `.fods` and `.csv`; `.xls` and `.csv` are saved as `.xlsx`, while `.ods` and `.fods` are saved as `.ods`. `save()` resolves to an `.xlsx` Blob (an `.ods` package for an `.ods` file name) and does not clear `dirty`: call `markClean()` once you have stored it, or use `download()`, which does both. `saveBytes('csv')` exports the active sheet. The model API (`createWorkbook`, `loadWorkbook`, `saveWorkbook`, `detectWorkbookFormat` and the rest of `@christophervr/xlsx-core`) is re-exported here, so headless work needs no second install. The editor mounts in `ngAfterViewInit`, and inputs are forwarded only when they change, so it works with zoneless change detection.

## Collaboration, defaults and assistant

`injectExcelCollaboration(editor)` returns `{ state, join, leave, reconnect }`, with `state` a signal of the room (`active`, `people`, `owner`, `error`, ...); the `collaboration` input still wins. `injectExcelAssistant(editor, options)` serves the workbook tools to your own model and holds each edit in `state().pending` until `approve(id)` or `reject(id)`. Both take a `viewChild` signal and must be called in an injection context. `provideOfficeDefaults(source)` in `providers` sets `theme`, `themeColors` and `locale` for the editors below it, and `injectOfficeDefaults()` reads them; an input on an editor still wins.

```ts
import { viewChild } from '@angular/core';
import {
	injectExcelAssistant,
	injectExcelCollaboration,
	SpreadsheetEditorComponent,
} from 'xlsx-angular-viewer';

export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor); // sharing.join({ roomId: 'budget-2026' })
	readonly assistant = injectExcelAssistant(this.editor, () => ({ mode: 'review' })); // assistant.state().pending
}
```

The package ships no chat panel or model, and the assistant makes no network request. An approved edit changes the open workbook in place: the active sheet and selection stay, and the undo history starts over. [More](https://christophervr.github.io/ooxml/xlsx/host-features).

## Theming

`theme` picks `light`, `dark` or `auto`, and `themeColors` sets `--xve-*` tokens on the editor (for example `{ primary: '#1f9d63', radius: '6px' }`). The chrome also follows the shared `--office-*` tokens and a `data-office-theme` attribute on any ancestor; install them once with `installOfficeUiTheme()` from `ooxml-ui/theme`. Theme changes never alter workbook colours. See [theming](https://christophervr.github.io/ooxml/xlsx/theming).

## Localisation

The interface is available in English (`en`, the default, built in), French (`fr`), German (`de`), Spanish (`es`), Simplified Chinese (`zh-CN`), Japanese (`ja`) and Korean (`ko`), set with `locale`. A tag that maps to one (`de-DE`, `zh-Hans`) works; any other falls back to English. Other languages load on demand. Workbook content and function names are never translated. See [localization](https://christophervr.github.io/ooxml/xlsx/localization).

## Status and limits

Excel is **Stable** under the [stability policy](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/stability.md): a frozen API under semver, a [preservation guarantee](https://christophervr.github.io/ooxml/xlsx/preservation) and native Excel save and reopen checks. It does not match Microsoft Excel feature for feature.

- `.xlsb` and `.ods` do not open.
- Macros never run (a `.xlsm` keeps its VBA project). External links, data connections and Power Query are kept with their cached values and never refreshed.
- PivotTables from external or OLAP sources and advanced pivot filters are kept but not editable; the sparkline style gallery is missing.
- Ink is drawn, erased and saved as Excel ink from the Draw tab, with the Ruler, and shared in a shared workbook (Ink to Math needs a handwriting recognizer the host supplies with `setInkMathRecognizer`; none is built in). Older OLE objects show as placeholders; form controls cannot be moved or resized, and buttons run no macro.
- In a shared room, ActiveX controls, embedded objects, 3D models, and shapes, SmartArt or pictures in a form the room cannot carry stay with the person who has them.

See [features and limitations](https://christophervr.github.io/ooxml/xlsx/features) and the [parity checklist](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-checklist.md).

## Privacy and network use

Workbooks open, calculate, render, edit and save on the device. Nothing is uploaded, and nothing collects analytics or telemetry.

- **Same-origin assets.** Workers, the selected non-English language, and chart, PivotTable, picture and shape tool code load on demand from your app's origin, carrying only the asset URL. Keep `locale` at `en` to skip language requests.
- **@mentions.** Off unless the host sets `customization.people`. Typing `@` in a comment or reply box then passes the lower-cased words after the `@` (also when the caret enters an existing `@` token) to the host's `search` function, after a short pause. The editor makes no request itself and sends nothing from the workbook.
- **Fonts.** Off by default. Fonts the device lacks are downloaded from `fonts.googleapis.com` and `fonts.gstatic.com` only when the reader turns on File > Options > Trust Center "Download fonts that are not installed or embedded", or the host sets the `googleFonts` input: `false` turns downloads off and locks the toggle, `{ baseUrl }` points at Google Fonts or your own mirror. Only public font family names are sent. Font files you pass in the `fonts` input are registered on the page and fetched only when an entry is a URL you name; they are removed when the editor is removed.
- **Linked content.** Linked pictures are not fetched, external links and connections are refreshed only through a `customization.dataSources` provider you pass (Data > Edit Links, Queries & Connections), linked data is not refreshed, and `WEBSERVICE` is not evaluated. `IMAGE` formulas fetch only through an `imageProvider` you pass.
- **Destinations you choose.** `src` fetches the URL you pass; sharing (`collaboration`, or a server URL the reader types in File > Share) talks only to that server, and without one connects tabs of the same browser only; OneDrive and other `fileProviders` only when you add them. Hyperlinks and the Forms link open only when the reader follows them.
- **On the device.** Small preferences, such as the font-download choice (`ooxml.xlsx.allowFontDownloads`), stay in localStorage.

See [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md#word-excel-and-visio).

## Browser support

The last two major versions of Chrome, Edge, Firefox and Safari, and Safari 16.4 at least ([browser support](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/browser-support.md)). Angular 19 or newer, with or without zone.js. Node.js 22.3 or newer for builds, tests and server rendering. A slow calculation on open runs in a module worker from your origin, so a Content Security Policy must allow `worker-src 'self'`; without workers it runs on the page under the same time limit.

## Documentation and demos

- [Documentation](https://christophervr.github.io/ooxml/xlsx/), the [Angular guide](https://christophervr.github.io/ooxml/xlsx/frameworks/angular) and the [live demo](https://christophervr.github.io/ooxml/xlsx/demo-angular/).
- Your own interface around the grid: `SpreadsheetBuildingBlocks` with `SpreadsheetCanvasComponent`, `ToolbarComponent`, `FormulaBarComponent` and `SheetTabsComponent` ([building blocks](https://christophervr.github.io/ooxml/xlsx/building-blocks)). The state includes `availability`, which says why an action cannot run now (`read-only`, `protected`, `nothing-to-undo`, ...), and `runBlockAction` reports `{ ok, code }`.
- Other frameworks: [`@christophervr/xlsx-react-viewer`](https://www.npmjs.com/package/@christophervr/xlsx-react-viewer) · [`xlsx-vue-viewer`](https://www.npmjs.com/package/xlsx-vue-viewer) · [`xlsx-svelte-viewer`](https://www.npmjs.com/package/xlsx-svelte-viewer) · [`xlsx-solid-viewer`](https://www.npmjs.com/package/xlsx-solid-viewer) · [`xlsx-vanilla-viewer`](https://www.npmjs.com/package/xlsx-vanilla-viewer).
- Headless and agents: [`@christophervr/xlsx-core`](https://www.npmjs.com/package/@christophervr/xlsx-core) (the workbook model) and [`xlsx-viewer-mcp`](https://www.npmjs.com/package/xlsx-viewer-mcp) (MCP tools).
- Source: the [ooxml repository](https://github.com/ChristopherVR/ooxml).

## License

[Apache-2.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/LICENSE). See [NOTICE](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/NOTICE) for attributions.
