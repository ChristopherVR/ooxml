# Framework bindings

All bindings mount `<xlsx-editor>` through the same `mountEditor` function in `packages/bindings/src/index.ts`, so every framework gets identical semantics.

All bindings, including `mountEditorSurface`, accept `limits?: XlsxLoadLimits`. For example, `limits: { maxInputBytes: 100 * 1024 * 1024 }` raises the XLSX package input limit from 50 MiB to 100 MiB. Omitted fields retain their defaults. Updates apply to subsequent loads, including `bytes`, `src`, `load(bytes)` and File > Open. Set `<xlsx-editor>.limits` when using the element directly.

## Props

| Prop              | Type                          | Default                      | Notes                                                                                                                                                                                                                                    |
| ----------------- | ----------------------------- | ---------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `workbook`        | `Workbook`                    | none                         | Shown when a **new object** is passed. The workbook the editor emits is never assigned back (no loop).                                                                                                                                   |
| `bytes`           | `Uint8Array \| ArrayBuffer`   | none                         | File bytes; loaded again whenever a new array is passed.                                                                                                                                                                                 |
| `src`             | `string`                      | none                         | URL fetched and loaded when the string changes; the file name defaults to the URL's last segment.                                                                                                                                        |
| `fileName`        | `string`                      | `Book1.xlsx`                 | Forwarded only when the parent changes it, so File > Open in the editor can rename the workbook.                                                                                                                                         |
| `readOnly`        | `boolean`                     | `false`                      |                                                                                                                                                                                                                                          |
| `locale`          | `string`                      | `en`                         | `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` or a tag that maps to one (`de-DE`).                                                                                                                                                         |
| `theme`           | `'light' \| 'dark' \| 'auto'` | `auto`                       | `auto` follows the operating system.                                                                                                                                                                                                     |
| `authorName`      | `string`                      | the user name, else `Author` | Recorded on new comments.                                                                                                                                                                                                                |
| `validateReplace` | `boolean`                     | `false`                      | Check each replacement against the cell's data validation in Replace and Replace All and leave refused cells unchanged. Excel does not.                                                                                                  |
| `showToolbar`     | `boolean`                     | `true`                       | The ribbon.                                                                                                                                                                                                                              |
| `showFormulaBar`  | `boolean`                     | `true`                       | The name box and formula bar.                                                                                                                                                                                                            |
| `hiddenActions`   | `string[]`                    | `[]`                         | Ribbon controls, title-bar items and context-menu entries to hide, by stable id. `file.encrypt` removes the Protect Workbook card on File > Info and its Encrypt Workbook command in Tell me (a read-only workbook never offers either). |
| `ribbonAddIns`    | `RibbonAddInTab[]`            | none                         | Tabs the host adds after the built-in ones; see [Ribbon add-in tabs](#ribbon-add-in-tabs).                                                                                                                                               |
| `themeColors`     | `Partial<Record<...>>`        | `{}`                         | Token overrides, see [theming](/theming).                                                                                                                                                                                                |
| `collaboration`   | `XlsxCollaborationOptions`    | none                         | Shares the open workbook in a room while set; a new object rejoins, `null` leaves. See [collaboration](/collaboration).                                                                                                                  |
| `storage`         | `DocumentStorage`             | none                         | Host-owned storage: Save and Save As go to `storage.save()`, and File > Open to `storage.open()` when it has one.                                                                                                                        |
| `fileProviders`   | `CloudFileProvider[]`         | none                         | Cloud places File > Open offers next to "This device"; a workbook opened from one saves back to that file. Keep the array stable.                                                                                                        |
| `customization`   | `ExcelCustomization`          | none                         | `capabilities`, `ribbon.hiddenTabs`, `backstage.extraPages` and `contextMenu.extraCommands`; keep the object stable (`null` restores the defaults).                                                                                      |
| `imageProvider`   | `ImageProvider`               | none                         | Host opt-in for `IMAGE` formulas. Without it the function returns `#NAME?`.                                                                                                                                                              |
| `googleFonts`     | `false \| { baseUrl }`        | Trust Center                 | Webfont fallback for fonts the reader has neither installed nor embedded. Unset, the Trust Center choice applies (off by default).                                                                                                       |
| `fonts`           | `HostFont[]`                  | none                         | Font files the host supplies (bytes, `FontFace` objects or `{ family, src }` URLs), registered before a workbook is laid out and used when printing.                                                                                     |

## Callbacks and events

| Callback (React, Solid, vanilla) | Vue event              | Angular output        | Svelte prop             | Payload                                           |
| -------------------------------- | ---------------------- | --------------------- | ----------------------- | ------------------------------------------------- |
| `onWorkbookChange`               | `workbook-change`      | `workbookChange`      | `onworkbookchange`      | `Workbook`                                        |
| `onLoad`                         | `workbook-load`        | `workbookLoad`        | `onload`                | `{ workbook, fileName, sheetCount }`              |
| `onWorkbookError`                | `workbook-error`       | `workbookError`       | `onworkbookerror`       | `Error`                                           |
| `onSelectionChange`              | `selection-change`     | `selectionChange`     | `onselectionchange`     | `{ sheet, ref, active }`                          |
| `onDirtyChange`                  | `dirty-change`         | `dirtyChange`         | `ondirtychange`         | `boolean`                                         |
| `onReadOnlyChange`               | `readonly-change`      | `readOnlyChange`      | `onreadonlychange`      | `boolean`                                         |
| `onModeChange`                   | `mode-change`          | `modeChange`          | `onmodechange`          | `'edit' \| 'view'`, then `{ mode, locked }`       |
| `onZoomChange`                   | `zoom-change`          | `zoomChange`          | `onzoomchange`          | percent, then `{ zoom, sheet }`                   |
| `onFileCommand`                  | `file-command`         | `fileCommand`         | `onfilecommand`         | `CustomEvent<FileCommandDetail>`, cancelable      |
| `onWorkbookWarning`              | `workbook-warning`     | `workbookWarning`     | `onworkbookwarning`     | `string[]`                                        |
| `onRibbonAction`                 | `ribbon-action`        | `ribbonAction`        | `onribbonaction`        | `{ id }`                                          |
| `onRibbonCustomize`              | `ribbon-customize`     | `ribbonCustomize`     | `onribboncustomize`     | `string[]` (hidden actions)                       |
| `onSheetChange`                  | `sheet-change`         | `sheetChange`         | `onsheetchange`         | `{ index, name }`                                 |
| `onRibbonAddIn`                  | `office-ribbon-add-in` | `ribbonAddIn`         | `onribbonaddin`         | `{ tab, command }`                                |
| `onCollaborationChange`          | `collaboration-change` | `collaborationChange` | `oncollaborationchange` | `XlsxCollaborationState`                          |
| `onLiveStatus`                   | `live-status`          | `liveStatus`          | `onlivestatus`          | `LiveStatus`                                      |
| `onError`                        | `error`                | `error`               | `onerror`               | `Error` (the standard name for `onWorkbookError`) |
| `onReady`                        | `ready`                | `ready`               | `onready`               | the `<xlsx-editor>` element                       |

`onReady` fires once, when the element is created and attached; `onLoad` fires each time a file
finishes opening (`bytes`, `src`, `load()`, `openCloudFile()` or File > Open), after loading has
cleared, so it is the place to read the workbook or restore a selection. `onModeChange` is the
effective mode (a `viewer` role or `capabilities.edit` can hold `view`), while `onReadOnlyChange`
also reports the host's own switch for a controlled `readOnly` prop.

Load failures (corrupt, encrypted or unsupported files) reach `onWorkbookError` and its standard alias `onError` (each called once per failure); a failed `src` fetch does too. A `src` fetch still in flight is dropped when new `bytes` or a new `workbook` arrive, or `src` is cleared or changed.

`onFileCommand` receives the cancelable `file-command` event itself, not its detail: call `event.preventDefault()` to take a File command (New, Open, Save, Save As, Export, Export CSV, Print, Share) over, and read `event.detail.command` to see which one. Vue, Angular and Svelte emit or call back with the same event object. Every other callback receives its payload directly. See the [element API](/api).

Every prop is forwarded only when its value changes (`hiddenActions` and `themeColors` are compared by value), so a parent re-render never undoes what the user changed inside the editor: Editing / Viewing, File > Options theme or language, or Customize Ribbon. A controlled parent keeps its state in step through `onReadOnlyChange` and `onRibbonCustomize` (in Angular, `[(readOnly)]`).

## Ribbon add-in tabs

A host can add its own ribbon tabs after Excel's own, as an Office add-in does.
`ribbonAddIns` takes plain data and is a prop of every binding; a chosen command
runs its `run` callback and is reported through `onRibbonAddIn` (Vue
`office-ribbon-add-in`, Angular `ribbonAddIn`, Svelte `onribbonaddin`) with
`{ tab, command }`.

```tsx
const tabs = [
	{
		id: 'reports',
		label: 'Reports',
		groups: [
			{
				label: 'Export',
				commands: [
					{ id: 'export', label: 'Export', icon: 'save', run: () => exportReport() },
					{ id: 'options', label: 'Options', size: 'small' },
					{ id: 'send', label: 'Send', items: [{ id: 'send-mail', label: 'By mail' }] },
				],
			},
		],
	},
];

<SpreadsheetEditor ribbonAddIns={tabs} onRibbonAddIn={({ tab, command }) => track(tab, command)} />;
```

`size: 'small'` commands fill columns of three and `items` makes a drop-down.
Passing an equal descriptor again, as a framework does on every render, keeps
the panels and only replaces the callbacks; leaving the prop out removes the
tabs. A tab cannot take the id of a built-in tab, and its commands never reach
the editor's own command handling. The same descriptor (`RibbonAddInTab`, from
`ooxml-core/ribbon`, re-exported by every framework package) works in the Word,
Excel, PowerPoint and Visio editors. No add-in tab ships with the editor.

## Handle

Every adapter exposes the same handle: React through `ref`, Vue through the template ref, Angular through the component instance, Solid through `editorRef`, Svelte through the component's exports and vanilla as the return value of `mountEditor`.

| Member                          | Effect                                                                                                                      |
| ------------------------------- | --------------------------------------------------------------------------------------------------------------------------- |
| `element`                       | The mounted `<xlsx-editor>`.                                                                                                |
| `load(bytes, fileName?)`        | Opens `.xlsx`, `.xlsm`, `.xls` or `.csv` bytes; rejects on failure.                                                         |
| `newWorkbook()`                 | Replaces the workbook with a blank one.                                                                                     |
| `save()`                        | Resolves to an `.xlsx` Blob. Does not clear `dirty`.                                                                        |
| `saveBytes(format?)`            | `'xlsx'` (default), `'csv'` (active sheet) or `'ods'` bytes.                                                                |
| `download(fileName?)`           | Saves, downloads in the browser and marks the workbook clean.                                                               |
| `markClean()`                   | Clears `dirty` after you persisted a saved Blob yourself.                                                                   |
| `select(ref)`, `getSelection()` | Selection as an A1 reference (`'B2:D8'`).                                                                                   |
| `setActiveSheet(index)`         | Switches sheet.                                                                                                             |
| `getActiveSheet()`              | The index of the sheet shown.                                                                                               |
| `undo()`, `redo()`              | Undo or redo the last edit; while shared, only this window's edits.                                                         |
| `canUndo()`, `canRedo()`        | Whether undo or redo would do something now.                                                                                |
| `setLiveEnabled(isEnabled)`     | Turns live changes on or off for the open workbook, as the AutoSave switch does. Does nothing for a storage without `live`. |
| `getZoom()`, `setZoom(percent)` | The shown sheet's zoom in percent; `setZoom` clamps to 10 to 400 and is not an undo step.                                   |
| `getMode()`, `setMode(mode)`    | `'edit'` or `'view'`. `setMode` sets the host's read-only switch and reports it through `onReadOnlyChange`.                 |
| `share()`                       | Opens the Share dialog. Unmounting the editor leaves any shared room.                                                       |
| `openCloudFile(file)`           | Opens a file from a `CloudFileProvider` as File > Open > OneDrive does: its name, read-only state and storage for Save.     |
| `dirty`                         | Unsaved edits. Svelte's `isDirty()` is deprecated; read `dirty`.                                                            |

Calling a handle method before the editor is mounted throws `Editor is not mounted`. The
framework pages show the handle in each framework: [React](/frameworks/react#handle),
[Vue](/frameworks/vue#handle), [Angular](/frameworks/angular#handle),
[Svelte](/frameworks/svelte#handle), [Solid](/frameworks/solid#handle),
[vanilla](/frameworks/vanilla#handle) and the [web component](/frameworks/web-component).

## Reactive state

Every framework reads the same snapshot of the editor, `SpreadsheetEditorState`: `dirty`,
`readOnly`, `mode`, `zoom`, `activeSheet`, `selection`, `loading`, `canUndo`, `canRedo` and
`fileName`. It is a new object only when a value changed, and `null` before mount and after
unmount.

| Framework     | Accessor                                                                                    |
| ------------- | ------------------------------------------------------------------------------------------- |
| React         | `useSpreadsheetEditorState(ref)`                                                            |
| Vue           | `useSpreadsheetEditorState(templateRef)`, a readonly `shallowRef`                           |
| Angular       | `state()`, a signal on `SpreadsheetEditorComponent` and `SpreadsheetEditorSignalsComponent` |
| Svelte        | `editorState`, a reactive export of the component                                           |
| Solid         | `createSpreadsheetEditorState(handleAccessor)`                                              |
| Vanilla       | `createSpreadsheetEditorState(binding)`: `current`, `subscribe(run)`, `dispose()`           |
| Web component | `subscribeEditorState(listener)` and the element's properties                               |

Angular also has `SpreadsheetEditorSignalsComponent` (`<spreadsheet-editor-signals>`), written
with signal `input()`s, a `model()` for `[(readOnly)]`, `output()`s and a `handle` field; see the
[Angular page](/frameworks/angular#signal-component).

## Collaboration, defaults and the assistant

Each framework package exports one collaboration helper, one assistant helper and, for the theme
and locale defaults, one provider. React: `useExcelCollaboration`, `useExcelAssistant`,
`OfficeDefaultsProvider`. Vue: the same names, plus `provideOfficeDefaults`. Solid:
`createExcelCollaboration`, `createExcelAssistant`, `OfficeDefaultsProvider`. Angular:
`injectExcelCollaboration`, `injectExcelAssistant`, `provideOfficeDefaults`. Svelte (`/runtime`):
`useExcelCollaboration`, `useExcelAssistant`, and `setOfficeDefaults` from the main entry. Vanilla:
`createExcelCollaboration`, `createExcelAssistant`. The usage, the rules and the limits are on
[Collaboration, defaults and the assistant](/host-features).

## Server rendering

Every package imports without a DOM. Registration (`defineXlsxEditor`) and mounting are client operations.
