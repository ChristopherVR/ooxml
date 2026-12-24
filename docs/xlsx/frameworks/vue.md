# Vue

`SpreadsheetEditor` is a Vue 3 component with the shared props, kebab-case events, `v-model:readOnly`
and the imperative handle on its template ref.

## Install

```sh
npm install xlsx-vue-viewer
```

Vue 3.5 or later is a peer dependency. The package re-exports the workbook model API
(`createWorkbook`, `loadWorkbook`, ...).

## Use the component

```vue
<script setup lang="ts">
import { shallowRef, useTemplateRef } from 'vue';
import { createWorkbook, SpreadsheetEditor, type EditorHandle } from 'xlsx-vue-viewer';

const workbook = shallowRef(createWorkbook());
const readOnly = shallowRef(false);
const zoom = shallowRef(100);
const editor = useTemplateRef<EditorHandle>('editor');
</script>

<template>
	<button @click="editor?.setZoom(zoom + 10)">Zoom in ({{ zoom }}%)</button>
	<button @click="editor?.undo()">Undo</button>
	<SpreadsheetEditor
		ref="editor"
		v-model:read-only="readOnly"
		:workbook="workbook"
		file-name="Budget.xlsx"
		@workbook-change="workbook = $event"
		@zoom-change="zoom = $event"
		@workbook-load="({ fileName }) => console.log('opened', fileName)"
	/>
</template>
```

Use `shallowRef` for the workbook: it is a large plain object and deep reactivity adds nothing.

## Props

Declared as Vue props; write them in kebab-case in templates (`file-name`, `show-toolbar`).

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

`v-model:read-only` (or `v-model:readOnly`) binds the host's switch: the update carries
`hostReadOnly`, so a collaboration `viewer` lock is never written back.

## Events

Every element event is emitted under its own name, with the callback's arguments.

| Event                   | Element event          | Arguments                                       | When                                                                                                         |
| ----------------------- | ---------------------- | ----------------------------------------------- | ------------------------------------------------------------------------------------------------------------ |
| `@ready`                | (binding)              | the `<xlsx-editor>` element                     | Once, after the element is attached.                                                                         |
| `@workbook-load`        | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | A file finished opening (not `newWorkbook()` or a model).                                                    |
| `@workbook-change`      | `workbook-change`      | `Workbook`                                      | After an edit, a load or a new workbook.                                                                     |
| `@workbook-error`       | `workbook-error`       | `Error`                                         | A load, fetch, save or command failed.                                                                       |
| `@error`                | `workbook-error`       | `Error`                                         | The standard name for the same callback: the same `Error`, once per failure.                                 |
| `@workbook-warning`     | `workbook-warning`     | `string[]`                                      | Content the loader read but could not model.                                                                 |
| `@dirty-change`         | `dirty-change`         | `boolean`                                       | Unsaved changes flipped.                                                                                     |
| `@readonly-change`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Mirror `hostReadOnly`, never `readOnly`.                                                                     |
| `@mode-change`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | The effective mode flipped.                                                                                  |
| `@zoom-change`          | `zoom-change`          | percent, `{ zoom, sheet }`                      | The shown sheet's zoom changed.                                                                              |
| `@selection-change`     | `selection-change`     | `{ sheet, ref, active }`                        | A1 text of the selection and active cell.                                                                    |
| `@sheet-change`         | `sheet-change`         | `{ index, name }`                               | The active sheet changed.                                                                                    |
| `@file-command`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Cancelable: `preventDefault()` takes the command over.                                                       |
| `@ribbon-action`        | `ribbon-action`        | `{ id }`                                        | A command ran.                                                                                               |
| `@ribbon-customize`     | `ribbon-customize`     | `string[]`                                      | Customize Ribbon changed the hidden commands.                                                                |
| `@office-ribbon-add-in` | `office-ribbon-add-in` | `{ tab, command }`                              | A host tab command was chosen.                                                                               |
| `@collaboration-change` | `collaboration-change` | `XlsxCollaborationState`                        | Sharing, connection or people changed.                                                                       |
| `@live-status`          | `live-status`          | `LiveStatus`                                    | Live changes (AutoSave): the state changed, such as saved, saving, waiting for a locked file or in conflict. |

## Handle {#handle}

The template ref is an `EditorHandle`. Before mount, `element` reads `undefined` in templates
and methods throw `Editor is not mounted`.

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

`useSpreadsheetEditorState(templateRef)` returns the editor's state as a readonly `shallowRef`
that follows the template ref (mount, replacement, unmount):

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useSpreadsheetEditorState, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const state = useSpreadsheetEditorState(editor);
</script>

<template>
	<p>{{ state?.dirty ? 'Unsaved changes' : 'Saved' }} - {{ state?.zoom ?? 100 }}%</p>
	<button :disabled="!state?.canUndo" @click="editor?.undo()">Undo</button>
	<SpreadsheetEditor ref="editor" :bytes="bytes" />
</template>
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

`useViewerBuildingBlocks(() => options)` (call it in `setup`) mounts the grid alone and returns
`canvasProps`, `handle` and computed refs: `toolbarProps`, `loading`, `error`, `mode`, `dirty`,
`selection`, `collaboration`, `editError` and `availability`. Pass a getter so reactive inputs and
permission changes are tracked. `SpreadsheetCanvas`, `Toolbar`, `FormulaBar` and `SheetTabs`
are components taking `toolbar-props`. See [Building blocks](/building-blocks#vue).

## Cleanup

Unmounting the component (or disposing the scope that called `useViewerBuildingBlocks`) removes
the element, its listeners and any fetch in flight, and leaves a shared room.

## Collaboration

Set the `collaboration` prop to a room (`roomId`, `serverUrl` or `provider`, `user`); a new
object rejoins and `null` leaves. `@collaboration-change` reports `{ active, roomId, status, synced, people }`.
A `viewer` role makes the editor read-only: `@mode-change` reports `'view'` with `locked: true`, and
the read-only callback keeps `hostReadOnly` unchanged so a controlled parent never stores the lock.
Unmounting leaves the room. See [Collaboration](/collaboration).

## Hooks, defaults and the assistant

Import the composables and the provider from the package. `useExcelCollaboration(editor)` returns
`{ state, join, leave, reconnect }` for the editor behind a template ref, `useExcelAssistant(editor, options)`
serves the workbook tools to your own model, and `provideOfficeDefaults(source)` (or the
`OfficeDefaultsProvider` component) sets `theme`, `themeColors` and `locale` for the editors below.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import {
	SpreadsheetEditor,
	useExcelAssistant,
	useExcelCollaboration,
	type EditorHandle,
} from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const sharing = useExcelCollaboration(editor);
const assistant = useExcelAssistant(editor, { mode: 'review' });
</script>

<template>
	<button @click="sharing.join({ roomId: 'budget-2026' })">Share</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

The rules, the state fields and the limits are on [Collaboration, defaults and the assistant](/host-features).

## Theming

`theme` (`'light'`, `'dark'` or `'auto'`) and `themeColors` (token overrides, applied as
`--xve-*` custom properties) are props; the editor also inherits the host's
`data-office-theme` and `--office-*` tokens. Changing either keeps the open workbook, selection
and undo history. See [Theming](/theming).

See the [complete binding contract](/bindings), the [element API](/api) or [try the Vue demo](/demo-vue/).
