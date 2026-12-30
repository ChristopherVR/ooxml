# xlsx-vanilla-viewer

**Embed the Excel editor in plain JavaScript.** Open, calculate and save `.xlsx` workbooks in the browser. The editor also reads `.xlsm`, `.xltx`, legacy `.xls` and CSV files.

[![npm version](https://img.shields.io/npm/v/xlsx-vanilla-viewer.svg)](https://www.npmjs.com/package/xlsx-vanilla-viewer)
[![license](https://img.shields.io/npm/l/xlsx-vanilla-viewer.svg)](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/LICENSE)
[![types](https://img.shields.io/npm/types/xlsx-vanilla-viewer.svg)](https://www.npmjs.com/package/xlsx-vanilla-viewer)

[Live demo](https://christophervr.github.io/ooxml/xlsx/demo-vanilla/) · [Documentation](https://christophervr.github.io/ooxml/xlsx/) · [Vanilla guide](https://christophervr.github.io/ooxml/xlsx/frameworks/vanilla) · [Changelog](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/packages/vanilla/CHANGELOG.md) · [Report a bug](https://github.com/ChristopherVR/ooxml/issues)

[![The Excel editor in use: selecting a range, inserting a column chart, adding a SUM formula and changing values while the chart and the total update](https://raw.githubusercontent.com/ChristopherVR/ooxml/main/docs/xlsx/public/hero-editor.gif)](https://christophervr.github.io/ooxml/apps/excel/)

<!-- product-overview -->

[Open the five-year model](https://christophervr.github.io/ooxml/apps/excel/?sample=financial-model) and change an input. Follow the result through dependent formulas and charts. The workbook keeps numbers, formulas and display formats separate, so you can tell what a cell stores and what the grid shows.

**Optional AI.** Connect your model to the workbook tools and review edits before applying them. For files on disk, the [Excel MCP server](https://www.npmjs.com/package/xlsx-viewer-mcp) can preview how a proposed change affects dependent cells.

<!-- /product-overview -->

## Install

```bash
npm install xlsx-vanilla-viewer
```

- No framework peer dependency.
- Bundled: the `<xlsx-editor>` web component and `mountEditor`. Installed with it: `@christophervr/xlsx-core` (the workbook model, re-exported from this package), `ooxml-core` and `ooxml-ui`.
- Use one Excel editor package per application: each registers the same `<xlsx-editor>` element.

## Quick start

```ts
import { mountEditor } from 'xlsx-vanilla-viewer';

const container = document.querySelector<HTMLElement>('#editor')!;
container.style.height = '80vh';

const editor = mountEditor(container, {
	fileName: 'Budget.xlsx',
	onDirtyChange: (dirty) => console.log('unsaved edits:', dirty),
	onWorkbookError: (error) => console.error(error),
});

const bytes = new Uint8Array(await (await fetch('/files/budget.xlsx')).arrayBuffer());
await editor.load(bytes, 'Budget.xlsx');
// later
await editor.download('Budget.xlsx');
editor.destroy();
```

Give the container a height: the editor fills it and scrolls inside it. To use the element directly instead, call `defineXlsxEditor()` and add `<xlsx-editor>` to the page; it takes the same settings as attributes and properties ([element API](https://christophervr.github.io/ooxml/xlsx/api)). There is no stylesheet to import: the element carries its own styles. Without `src`, `bytes` or `workbook` the editor starts with a blank workbook.

## Options

| Option                                 | What it does                                                                                                                                                                                  |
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

Options are forwarded on `update()` only when their value changes, so an update never undoes what the user changed inside the editor (Editing or Viewing, theme, language, Customize Ribbon).

`mountEditor(container, options)` returns the editor handle plus `update(options)` and `destroy()`. `mountEditorSurface(host, options)` mounts only the grid, without title bar, ribbon or backstage. Set `surfaceOnly` on a bare element before it is attached. The handle has `load(bytes, fileName?)`, `newWorkbook()`, `save()`, `saveBytes('xlsx' | 'csv' | 'ods')`, `download(fileName?)`, `markClean()`, `openCloudFile(file)`, `select(ref)`, `getSelection()`, `setActiveSheet(index)`, `getActiveSheet()`, `share()`, `setLiveEnabled(isEnabled)`, `undo()`, `redo()`, `canUndo()`, `canRedo()`, `getZoom()`, `setZoom(percent)`, `getMode()`, `setMode('edit' | 'view')`, and the `dirty` and `element` properties. A method called before the editor has mounted throws `Editor is not mounted`.

Full reference: [framework bindings](https://christophervr.github.io/ooxml/xlsx/bindings) and the [element API](https://christophervr.github.io/ooxml/xlsx/api).

## Events

| Option                  | Element event                   | Receives                                                                                                     |
| ----------------------- | ------------------------------- | ------------------------------------------------------------------------------------------------------------ |
| `onWorkbookChange`      | `workbook-change`               | The edited `Workbook`.                                                                                       |
| `onDirtyChange`         | `dirty-change`                  | `true` while there are unsaved edits.                                                                        |
| `onLoad`                | `workbook-load`                 | `{ workbook, fileName, sheetCount }` each time a file finishes opening (not for `newWorkbook()`).            |
| `onModeChange`          | `mode-change`                   | The effective mode, `'edit'` or `'view'` (then `{ mode, locked }`).                                          |
| `onZoomChange`          | `zoom-change`                   | The shown sheet's zoom in percent (then `{ zoom, sheet }`).                                                  |
| `onWorkbookError`       | `workbook-error`                | An `Error` when a file or a `src` fetch fails to open.                                                       |
| `onFileCommand`         | `file-command`                  | The cancelable event: call `event.preventDefault()` to run New, Open, Save, Print and the rest yourself.     |
| `onSelectionChange`     | `selection-change`              | `{ sheet, ref, active }`.                                                                                    |
| `onSheetChange`         | `sheet-change`                  | `{ index, name }` of the new active sheet.                                                                   |
| `onReadOnlyChange`      | `readonly-change`               | `(readOnly, { readOnly, locked, hostReadOnly })`.                                                            |
| `onWorkbookWarning`     | `workbook-warning`              | The loader's notes about content it could not read.                                                          |
| `onRibbonAction`        | `ribbon-action`                 | `{ id }` of a command that ran.                                                                              |
| `onRibbonCustomize`     | `ribbon-customize`              | The new hidden-action list after Customize Ribbon.                                                           |
| `onRibbonAddIn`         | `office-ribbon-add-in`          | `{ tab, command }` of a host tab command.                                                                    |
| `onCollaborationChange` | `collaboration-change`          | The sharing state.                                                                                           |
| `onLiveStatus`          | `live-status`                   | Live changes (AutoSave): the state changed, such as saved, saving, waiting for a locked file or in conflict. |
| `onReady`               | none (a `mountEditor` callback) | The `<xlsx-editor>` element, once mounted.                                                                   |

On a bare `<xlsx-editor>`, listen with `addEventListener`; the payload is in `event.detail` (for example `event.detail.workbook`).

See [callbacks and events](https://christophervr.github.io/ooxml/xlsx/bindings#callbacks-and-events).

## Reactive state

`createSpreadsheetEditorState(binding)` follows the editor's state (`dirty`, `readOnly`, `mode`, `zoom`, `activeSheet`, `selection`, `loading`, `canUndo`, `canRedo` and `fileName`): `current`, `subscribe(run)` (also a Svelte store) and `dispose()`. `onError` is the standard name for `onWorkbookError`. [More](https://christophervr.github.io/ooxml/xlsx/frameworks/vanilla#reactive-state).

## Open and save files

The editor opens `.xlsx`, `.xlsm` (macros never run), `.xltx`, password-protected workbooks, legacy `.xls`, OpenDocument `.ods` and `.fods` and `.csv`; `.xls` and `.csv` are saved as `.xlsx`, while `.ods` and `.fods` are saved as `.ods`. `save()` resolves to an `.xlsx` Blob (an `.ods` package for an `.ods` file name) and does not clear `dirty`: call `markClean()` once you have stored it, or use `download()`, which does both. `saveBytes('csv')` exports the active sheet. The model API (`createWorkbook`, `loadWorkbook`, `saveWorkbook`, `detectWorkbookFormat` and the rest of `@christophervr/xlsx-core`) is re-exported here, so headless work needs no second install. The package imports without a DOM; `defineXlsxEditor()` and `mountEditor` are browser calls.

## Collaboration, defaults and assistant

`createExcelCollaboration()` is a store: `follow(editor)` takes what `mountEditor` returned (or an `<xlsx-editor>` element), `getSnapshot()` and `subscribe(run)` give the room (`active`, `people`, `owner`, `error`, ...), and `join`, `leave`, `reconnect` and `release` act on it; the `collaboration` option still wins. `createExcelAssistant(options)` works the same way: `describe()`, `call(name, call)`, `approve(id)` and `reject(id)`, with `getSnapshot().pending` holding the edits that wait for a person. There is no defaults provider here; set `theme` and `locale` in each mount's options.

```ts
import { createExcelAssistant, createExcelCollaboration, mountEditor } from 'xlsx-vanilla-viewer';

const editor = mountEditor(container, { src: '/files/budget.xlsx' });
const sharing = createExcelCollaboration();
sharing.follow(editor); // await sharing.join({ roomId: 'budget-2026' })
const assistant = createExcelAssistant({ mode: 'review' });
assistant.follow(editor); // assistant.getSnapshot().pending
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
- **Fonts.** Off by default. Fonts the device lacks are downloaded from `fonts.googleapis.com` and `fonts.gstatic.com` only when the reader turns on File > Options > Trust Center "Download fonts that are not installed or embedded", or the host sets the `googleFonts` option: `false` turns downloads off and locks the toggle, `{ baseUrl }` points at Google Fonts or your own mirror. Only public font family names are sent. Font files you pass in the `fonts` option are registered on the page and fetched only when an entry is a URL you name; they are removed when the editor is removed.
- **Linked content.** Linked pictures are not fetched, external links and connections are refreshed only through a `customization.dataSources` provider you pass (Data > Edit Links, Queries & Connections), linked data is not refreshed, and `WEBSERVICE` is not evaluated. `IMAGE` formulas fetch only through an `imageProvider` you pass.
- **Destinations you choose.** `src` fetches the URL you pass; sharing (`collaboration`, or a server URL the reader types in File > Share) talks only to that server, and without one connects tabs of the same browser only; OneDrive and other `fileProviders` only when you add them. Hyperlinks and the Forms link open only when the reader follows them.
- **On the device.** Small preferences, such as the font-download choice (`ooxml.xlsx.allowFontDownloads`), stay in localStorage.

See [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md#word-excel-and-visio).

## Browser support

The last two major versions of Chrome, Edge, Firefox and Safari, and Safari 16.4 at least ([browser support](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/browser-support.md)). No framework. Node.js 22.3 or newer for builds, tests and server rendering. A slow calculation on open runs in a module worker from your origin, so a Content Security Policy must allow `worker-src 'self'`; without workers it runs on the page under the same time limit.

## Documentation and demos

- [Documentation](https://christophervr.github.io/ooxml/xlsx/), the [vanilla guide](https://christophervr.github.io/ooxml/xlsx/frameworks/vanilla) and the [live demo](https://christophervr.github.io/ooxml/xlsx/demo-vanilla/).
- Your own interface around the grid: `createViewerBuildingBlocks` with the `toolbarRenderer`, `formulaBarRenderer` and `sheetTabsRenderer` helpers ([building blocks](https://christophervr.github.io/ooxml/xlsx/building-blocks)). The state includes `availability`, which says why an action cannot run now (`read-only`, `protected`, `nothing-to-undo`, ...), and `runBlockAction` reports `{ ok, code }`.
- Other frameworks: [`@christophervr/xlsx-react-viewer`](https://www.npmjs.com/package/@christophervr/xlsx-react-viewer) · [`xlsx-vue-viewer`](https://www.npmjs.com/package/xlsx-vue-viewer) · [`xlsx-angular-viewer`](https://www.npmjs.com/package/xlsx-angular-viewer) · [`xlsx-svelte-viewer`](https://www.npmjs.com/package/xlsx-svelte-viewer) · [`xlsx-solid-viewer`](https://www.npmjs.com/package/xlsx-solid-viewer).
- Headless and agents: [`@christophervr/xlsx-core`](https://www.npmjs.com/package/@christophervr/xlsx-core) (the workbook model) and [`xlsx-viewer-mcp`](https://www.npmjs.com/package/xlsx-viewer-mcp) (MCP tools).
- Source: the [ooxml repository](https://github.com/ChristopherVR/ooxml).

## License

[Apache-2.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/LICENSE). See [NOTICE](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/NOTICE) for attributions.
