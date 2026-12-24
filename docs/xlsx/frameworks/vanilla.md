# Vanilla JavaScript

No framework: `mountEditor(container, options)` creates `<xlsx-editor>` in a container and returns
the handle plus `update(options)` and `destroy()`. Every framework binding is built on it.

## Install

```sh
npm install xlsx-vanilla-viewer
```

No peer dependency. The package also registers the plain element (`defineXlsxEditor`), see
[Web component](/frameworks/web-component), and re-exports the workbook model API.

## Mount an editor

```ts
import { mountEditor } from 'xlsx-vanilla-viewer';

const editor = mountEditor(document.querySelector('#editor')!, {
	fileName: 'Budget.xlsx',
	onLoad: ({ fileName, sheetCount }) => console.log(fileName, sheetCount),
	onWorkbookError: (error) => console.error(error),
	onZoomChange: (zoom) => (zoomLabel.textContent = `${zoom}%`),
	onModeChange: (mode) => document.body.classList.toggle('viewing', mode === 'view'),
});
await editor.load(bytes, 'Budget.xlsx');
editor.setZoom(120);
editor.update({ readOnly: true, fileName: 'Budget.xlsx' });
const blob = await editor.save();
editor.destroy();
```

`update(options)` takes the whole option set each time: props that did not change are not
written again, and callbacks are replaced.

## Options

| Prop              | Type                               | Notes                                                                               |
| ----------------- | ---------------------------------- | ----------------------------------------------------------------------------------- |
| `workbook`        | `Workbook`                         | A model to show; assigned only when a new object is passed, never echoed back.      |
| `bytes`           | `Uint8Array \| ArrayBuffer`        | File bytes (.xlsx, .xlsm, .xltx, .xls, .csv); loaded again for each new array.      |
| `src`             | `string`                           | URL fetched and opened when it changes; the name defaults to the last URL segment.  |
| `fileName`        | `string`                           | Title bar and Save name (default `Book1.xlsx`); forwarded only when you change it.  |
| `readOnly`        | `boolean`                          | The host's read-only switch (default `false`).                                      |
| `locale`          | `string`                           | `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` or a tag mapping to one (default `en`). |
| `theme`           | `'light' \| 'dark' \| 'auto'`      | Default `auto` (follows the operating system).                                      |
| `authorName`      | `string`                           | Recorded on new comments (default `Author`).                                        |
| `validateReplace` | `boolean`                          | Replace checks data validation (default `false`, like Excel).                       |
| `showToolbar`     | `boolean`                          | The ribbon (default `true`).                                                        |
| `showFormulaBar`  | `boolean`                          | Name box and formula bar (default `true`).                                          |
| `hiddenActions`   | `string[]`                         | Ribbon, title-bar and menu commands to hide, by stable id.                          |
| `ribbonAddIns`    | `RibbonAddInTab[]`                 | Host tabs after Excel's own ([add-in tabs](/bindings#ribbon-add-in-tabs)).          |
| `themeColors`     | `XlsxThemeColors`                  | Token overrides ([theming](/theming)).                                              |
| `collaboration`   | `XlsxCollaborationOptions \| null` | Shares the workbook in a room while set ([collaboration](/collaboration)).          |
| `storage`         | `DocumentStorage \| null`          | Host-owned Save, Save As and Open.                                                  |
| `fileProviders`   | `CloudFileProvider[]`              | Cloud places in File > Open ([OneDrive](/onedrive)); keep the array stable.         |
| `imageProvider`   | `ImageProvider`                    | Opt-in for `IMAGE` formulas.                                                        |
| `googleFonts`     | `false \| { baseUrl }`             | Webfont fallback; unset leaves it to the Trust Center (off).                        |
| `fonts`           | `HostFont[]`                       | Font files the host supplies, registered before layout and printing.                |
| `limits`          | `XlsxLoadLimits`                   | Package limits for later loads (`maxInputBytes`, ...).                              |
| `customization`   | `ExcelCustomization \| null`       | Capabilities, hidden tabs, File pages and menu commands; keep it stable.            |

## Callbacks

| Option                  | Element event          | Arguments                                       | When                                                                                                         |
| ----------------------- | ---------------------- | ----------------------------------------------- | ------------------------------------------------------------------------------------------------------------ |
| `onReady`               | (binding)              | the `<xlsx-editor>` element                     | Once, after the element is attached.                                                                         |
| `onLoad`                | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | A file finished opening (not `newWorkbook()` or a model).                                                    |
| `onWorkbookChange`      | `workbook-change`      | `Workbook`                                      | After an edit, a load or a new workbook.                                                                     |
| `onWorkbookError`       | `workbook-error`       | `Error`                                         | A load, fetch, save or command failed.                                                                       |
| `onError`               | `workbook-error`       | `Error`                                         | The standard name for the same callback: the same `Error`, once per failure.                                 |
| `onWorkbookWarning`     | `workbook-warning`     | `string[]`                                      | Content the loader read but could not model.                                                                 |
| `onDirtyChange`         | `dirty-change`         | `boolean`                                       | Unsaved changes flipped.                                                                                     |
| `onReadOnlyChange`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Mirror `hostReadOnly`, never `readOnly`.                                                                     |
| `onModeChange`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | The effective mode flipped.                                                                                  |
| `onZoomChange`          | `zoom-change`          | percent, `{ zoom, sheet }`                      | The shown sheet's zoom changed.                                                                              |
| `onSelectionChange`     | `selection-change`     | `{ sheet, ref, active }`                        | A1 text of the selection and active cell.                                                                    |
| `onSheetChange`         | `sheet-change`         | `{ index, name }`                               | The active sheet changed.                                                                                    |
| `onFileCommand`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Cancelable: `preventDefault()` takes the command over.                                                       |
| `onRibbonAction`        | `ribbon-action`        | `{ id }`                                        | A command ran.                                                                                               |
| `onRibbonCustomize`     | `ribbon-customize`     | `string[]`                                      | Customize Ribbon changed the hidden commands.                                                                |
| `onRibbonAddIn`         | `office-ribbon-add-in` | `{ tab, command }`                              | A host tab command was chosen.                                                                               |
| `onCollaborationChange` | `collaboration-change` | `XlsxCollaborationState`                        | Sharing, connection or people changed.                                                                       |
| `onLiveStatus`          | `live-status`          | `LiveStatus`                                    | Live changes (AutoSave): the state changed, such as saved, saving, waiting for a locked file or in conflict. |

## Handle {#handle}

The returned binding is the handle (plus `update` and `destroy`).

| Member                      | Effect                                                                                                                      |
| --------------------------- | --------------------------------------------------------------------------------------------------------------------------- |
| `element`                   | the `<xlsx-editor>` element                                                                                                 |
| `load(bytes, fileName?)`    | Opens `.xlsx`, `.xlsm`, `.xls`, `.csv` bytes; rejects on failure.                                                           |
| `newWorkbook()`             | A blank `Book1.xlsx`.                                                                                                       |
| `save()`                    | Resolves to an `.xlsx` Blob; does not clear `dirty`.                                                                        |
| `saveBytes(format?)`        | `'xlsx'` (default), `'csv'` (active sheet) or `'ods'` bytes.                                                                |
| `download(fileName?)`       | Saves, downloads and marks clean.                                                                                           |
| `markClean()`               | Clears `dirty` after you persisted the bytes.                                                                               |
| `openCloudFile(file)`       | Opens a `CloudFileProvider` file with its name, read-only state and storage.                                                |
| `select(ref)`               | Selects `'B2:D8'` or `'Sheet2!A1'` and scrolls to it.                                                                       |
| `getSelection()`            | The selection as A1 text.                                                                                                   |
| `setActiveSheet(index)`     | Switches sheet.                                                                                                             |
| `getActiveSheet()`          | The index of the sheet shown.                                                                                               |
| `share()`                   | Opens the Share dialog (or the surface's `onOpenShareDialog`).                                                              |
| `undo()`                    | Undoes the last edit; while shared, only this window's.                                                                     |
| `redo()`                    | Redoes the last undone edit.                                                                                                |
| `canUndo()`                 | Whether `undo()` would do something now.                                                                                    |
| `canRedo()`                 | Whether `redo()` would do something now.                                                                                    |
| `setLiveEnabled(isEnabled)` | Turns live changes on or off for the open workbook, as the AutoSave switch does. Does nothing for a storage without `live`. |
| `getZoom()`                 | The shown sheet's zoom in percent.                                                                                          |
| `setZoom(percent)`          | Sets it, clamped to 10 to 400; saved with the sheet, not an undo step.                                                      |
| `getMode()`                 | `'edit'` or `'view'`.                                                                                                       |
| `setMode(mode)`             | Sets the host's read-only switch; reported through the read-only callback.                                                  |
| `dirty`                     | Unsaved edits (`false` before mount).                                                                                       |

## Reactive state

`createSpreadsheetEditorState(binding)` follows the editor until you dispose it: `current` is the
latest snapshot and `subscribe(run)` calls `run` now and on every change (it is a Svelte store
too).

```ts
import { createSpreadsheetEditorState, mountEditor } from 'xlsx-vanilla-viewer';

const binding = mountEditor(host, { bytes });
const state = createSpreadsheetEditorState(binding);
const stop = state.subscribe((value) => {
	undoButton.disabled = !value?.canUndo;
	status.textContent = value?.dirty ? 'Unsaved changes' : 'Saved';
});
// Later:
stop();
state.dispose();
binding.destroy();
```

For the grid alone with your own controls, `createViewerBuildingBlocks` gives `getState()` and
`subscribe(listener)`.

The state has these fields:

| Field         | Type               | Meaning                                                             |
| ------------- | ------------------ | ------------------------------------------------------------------- |
| `dirty`       | `boolean`          | Unsaved changes since the last load, save or `markClean()`.         |
| `readOnly`    | `boolean`          | The effective read-only state (host switch, `viewer` role or caps). |
| `mode`        | `'edit' \| 'view'` | Editing or Viewing.                                                 |
| `zoom`        | `number`           | The shown sheet's zoom, in percent.                                 |
| `activeSheet` | `number`           | Index of the shown sheet.                                           |
| `selection`   | `string`           | The selection as A1 text.                                           |
| `loading`     | `boolean`          | A file is being opened.                                             |
| `canUndo`     | `boolean`          | Undo has something to undo.                                         |
| `canRedo`     | `boolean`          | Redo has something to redo.                                         |
| `fileName`    | `string`           | The current file name.                                              |

The snapshot is a new object only when a value changed, so it is safe to compare by identity. It is `null` before the editor mounts and after it unmounts.

## Building blocks

`createViewerBuildingBlocks(options)` mounts the grid alone; `mountCanvas`, `mountToolbar`,
`mountFormulaBar` and `mountSheetTabs` each return a disposer, and `getState()` returns
`toolbarProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration`, `editError`
and `availability`. `toolbarModel`, `selectReference` and `runBlockAction` are exported for custom
renderers. See [Building blocks](/building-blocks#vanilla).

## Cleanup

`destroy()` removes the element and its listeners, cancels a `src` fetch and leaves a shared room.
Calling it twice is harmless.

## Collaboration

Set the `collaboration` option to a room (`roomId`, `serverUrl` or `provider`, `user`); a new
object rejoins and `null` leaves. `onCollaborationChange` reports `{ active, roomId, status, synced, people }`.
A `viewer` role makes the editor read-only: `onModeChange` reports `'view'` with `locked: true`, and
the read-only callback keeps `hostReadOnly` unchanged so a controlled parent never stores the lock.
Unmounting leaves the room. See [Collaboration](/collaboration).

## Hooks and the assistant

Import the controllers from the package. `createExcelCollaboration()` is a store with `follow`,
`subscribe`, `getSnapshot`, `join`, `leave`, `reconnect` and `release`. `createExcelAssistant(options)`
is the same kind of store with `describe`, `call`, `approve`, `reject` and `bridge`. Both take what
`mountEditor` returned, or an `<xlsx-editor>` element, in `follow`. There is no defaults provider in
vanilla JavaScript: set `theme` and `locale` in each mount's options.

```ts
import { createExcelAssistant, createExcelCollaboration, mountEditor } from 'xlsx-vanilla-viewer';

const editor = mountEditor(host, { src: '/files/budget.xlsx' });
const sharing = createExcelCollaboration();
sharing.follow(editor); // sharing.getSnapshot().active, await sharing.join({ roomId: 'budget-2026' })
const assistant = createExcelAssistant({ mode: 'review' });
assistant.follow(editor); // assistant.getSnapshot().pending, assistant.approve(id)
```

The rules, the state fields and the limits are on [Collaboration, defaults and the assistant](/host-features).

## Theming

`theme` (`'light'`, `'dark'` or `'auto'`) and `themeColors` (token overrides, applied as
`--xve-*` custom properties) are options; the editor also inherits the host's
`data-office-theme` and `--office-*` tokens. Changing either keeps the open workbook, selection
and undo history. See [Theming](/theming).

See the [complete binding contract](/bindings), the [element API](/api) or [try the Vanilla JavaScript demo](/demo-vanilla/).
