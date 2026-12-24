# Svelte

The package root is a Svelte 5 component (default export) with the shared props, lower-case
callback props and the handle as component exports. The plain-JavaScript helpers (`mountEditor`,
`createWorkbook`, `loadWorkbook`, the building blocks and the shared types) are under
`xlsx-svelte-viewer/runtime`.

## Install

```sh
npm install xlsx-svelte-viewer
```

Svelte 5 is a peer dependency.

## Use the component

```svelte
<script lang="ts">
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { createWorkbook } from 'xlsx-svelte-viewer/runtime';

	let workbook = $state.raw(createWorkbook());
	let zoom = $state(100);
	let editor: XlsxEditor;
</script>

<button onclick={() => editor.undo()}>Undo</button>
<button onclick={() => editor.setZoom(zoom + 10)}>Zoom in ({zoom}%)</button>
<button disabled={!editor?.dirty} onclick={() => editor.download('Budget.xlsx')}>Download</button>
<XlsxEditor
	bind:this={editor}
	{workbook}
	onworkbookchange={(next) => (workbook = next)}
	onzoomchange={(percent) => (zoom = percent)}
	onload={({ fileName }) => console.log('opened', fileName)}
	class="sheet"
/>
```

## Props

`class` and `style` apply to the host `<div>`.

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

## Callback props

Callbacks are the lower-case option names.

| Callback prop           | Element event          | Arguments                                       | When                                                                                                         |
| ----------------------- | ---------------------- | ----------------------------------------------- | ------------------------------------------------------------------------------------------------------------ |
| `onready`               | (binding)              | the `<xlsx-editor>` element                     | Once, after the element is attached.                                                                         |
| `onload`                | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | A file finished opening (not `newWorkbook()` or a model).                                                    |
| `onworkbookchange`      | `workbook-change`      | `Workbook`                                      | After an edit, a load or a new workbook.                                                                     |
| `onworkbookerror`       | `workbook-error`       | `Error`                                         | A load, fetch, save or command failed.                                                                       |
| `onerror`               | `workbook-error`       | `Error`                                         | The standard name for the same callback: the same `Error`, once per failure.                                 |
| `onworkbookwarning`     | `workbook-warning`     | `string[]`                                      | Content the loader read but could not model.                                                                 |
| `ondirtychange`         | `dirty-change`         | `boolean`                                       | Unsaved changes flipped.                                                                                     |
| `onreadonlychange`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Mirror `hostReadOnly`, never `readOnly`.                                                                     |
| `onmodechange`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | The effective mode flipped.                                                                                  |
| `onzoomchange`          | `zoom-change`          | percent, `{ zoom, sheet }`                      | The shown sheet's zoom changed.                                                                              |
| `onselectionchange`     | `selection-change`     | `{ sheet, ref, active }`                        | A1 text of the selection and active cell.                                                                    |
| `onsheetchange`         | `sheet-change`         | `{ index, name }`                               | The active sheet changed.                                                                                    |
| `onfilecommand`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Cancelable: `preventDefault()` takes the command over.                                                       |
| `onribbonaction`        | `ribbon-action`        | `{ id }`                                        | A command ran.                                                                                               |
| `onribboncustomize`     | `ribbon-customize`     | `string[]`                                      | Customize Ribbon changed the hidden commands.                                                                |
| `onribbonaddin`         | `office-ribbon-add-in` | `{ tab, command }`                              | A host tab command was chosen.                                                                               |
| `oncollaborationchange` | `collaboration-change` | `XlsxCollaborationState`                        | Sharing, connection or people changed.                                                                       |
| `onlivestatus`          | `live-status`          | `LiveStatus`                                    | Live changes (AutoSave): the state changed, such as saved, saving, waiting for a locked file or in conflict. |

## Handle {#handle}

`bind:this` gives the component, whose exports are the handle. `element`, `dirty` and `editorState` are live
properties (reactive in templates); `isDirty()` and `getElement()` remain as deprecated aliases.
Methods throw `Editor is not mounted` before mount.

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
| `editorState`               | The editor's state (see [Reactive state](#reactive-state)); `null` before mount.                                            |

## Reactive state

`editor.editorState` is the editor's state, reactive like `editor.dirty` (read it in markup or in
`$derived`). For code that holds the element or the vanilla binding, `createSpreadsheetEditorState`
returns a Svelte store.

```svelte
<script lang="ts">
	import XlsxEditor from 'xlsx-svelte-viewer';
	let editor: XlsxEditor;
	const current = $derived(editor?.editorState);
</script>

<p>{current?.dirty ? 'Unsaved changes' : 'Saved'} - {current?.zoom ?? 100}%</p>
<button disabled={!current?.canUndo} onclick={() => editor.undo()}>Undo</button>
<XlsxEditor bind:this={editor} {bytes} />
```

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

`createViewerBuildingBlocks(options)` from `xlsx-svelte-viewer/runtime` (call it during component
initialisation) returns a store: `$blocks` holds `toolbarProps`, `loading`, `error`, `mode`,
`dirty`, `selection`, `collaboration`, `editError` and `availability`; forward reactive options with
`$effect(() => blocks.update(options))`. `SpreadsheetCanvas.svelte`, `Toolbar.svelte`,
`FormulaBar.svelte` and `SheetTabs.svelte` are published subpaths. See
[Building blocks](/building-blocks#svelte-5).

## Cleanup

Destroying the component removes the element and its listeners and leaves a shared room; the
building-block store is destroyed with the component that created it.

## Collaboration

Set the `collaboration` prop to a room (`roomId`, `serverUrl` or `provider`, `user`); a new
object rejoins and `null` leaves. `oncollaborationchange` reports `{ active, roomId, status, synced, people }`.
A `viewer` role makes the editor read-only: `onmodechange` reports `'view'` with `locked: true`, and
the read-only callback keeps `hostReadOnly` unchanged so a controlled parent never stores the lock.
Unmounting leaves the room. See [Collaboration](/collaboration).

## Hooks, defaults and the assistant

The hooks are plain TypeScript, exported from `/runtime`. `useExcelCollaboration(() => editor?.element)`
returns `{ state, join, leave, reconnect }`, and `useExcelAssistant(() => editor?.element, () => options)`
serves the workbook tools to your own model. Call them while the component initialises. The defaults
are `setOfficeDefaults(source)` in a layout component and `getOfficeDefaults()` below it, both
exported from the main entry.

```svelte
<script>
	import XlsxEditor, { setOfficeDefaults } from 'xlsx-svelte-viewer';
	import { useExcelCollaboration } from 'xlsx-svelte-viewer/runtime';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme }));
	let editor = $state();
	const sharing = useExcelCollaboration(() => editor?.element); // sharing.state.active, sharing.join(...)
</script>

<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

The rules, the state fields and the limits are on [Collaboration, defaults and the assistant](/host-features).

## Theming

`theme` (`'light'`, `'dark'` or `'auto'`) and `themeColors` (token overrides, applied as
`--xve-*` custom properties) are props; the editor also inherits the host's
`data-office-theme` and `--office-*` tokens. Changing either keeps the open workbook, selection
and undo history. See [Theming](/theming).

See the [complete binding contract](/bindings), the [element API](/api) or [try the Svelte demo](/demo-svelte/).
