# Angular

`SpreadsheetEditorComponent` (`<spreadsheet-editor>`) is a standalone component with one input per
prop, camelCase outputs, `[(readOnly)]` two-way binding and the handle on the component instance.
It works with zoneless change detection.

## Install

```sh
npm install xlsx-angular-viewer
```

Angular 19 or later is a peer dependency. The package re-exports the workbook model API.

## Use the component

```ts
import { Component, viewChild } from '@angular/core';
import { createWorkbook, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-editor',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<button (click)="editor().undo()">Undo</button>
		<button (click)="editor().setZoom(zoom + 10)">Zoom in ({{ zoom }}%)</button>
		<spreadsheet-editor
			#editor
			[workbook]="workbook"
			[(readOnly)]="readOnly"
			(workbookChange)="workbook = $event"
			(dirtyChange)="dirty = $event"
			(zoomChange)="zoom = $event"
			(workbookLoad)="opened($event.fileName)"
		/>
	`,
})
export class EditorComponent {
	readonly editor = viewChild.required<SpreadsheetEditorComponent>('editor');
	workbook = createWorkbook();
	readOnly = false;
	dirty = false;
	zoom = 100;
	opened(name: string) {
		console.log('opened', name);
	}
}
```

## Inputs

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

## Outputs

Each output emits the first argument of the matching callback.

| Output                  | Element event          | Arguments                                       | When                                                                                                         |
| ----------------------- | ---------------------- | ----------------------------------------------- | ------------------------------------------------------------------------------------------------------------ |
| `(ready)`               | (binding)              | the `<xlsx-editor>` element                     | Once, after the element is attached.                                                                         |
| `(workbookLoad)`        | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | A file finished opening (not `newWorkbook()` or a model).                                                    |
| `(workbookChange)`      | `workbook-change`      | `Workbook`                                      | After an edit, a load or a new workbook.                                                                     |
| `(workbookError)`       | `workbook-error`       | `Error`                                         | A load, fetch, save or command failed.                                                                       |
| `(error)`               | `workbook-error`       | `Error`                                         | The standard name for the same callback: the same `Error`, once per failure.                                 |
| `(workbookWarning)`     | `workbook-warning`     | `string[]`                                      | Content the loader read but could not model.                                                                 |
| `(dirtyChange)`         | `dirty-change`         | `boolean`                                       | Unsaved changes flipped.                                                                                     |
| `(readOnlyChange)`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Mirror `hostReadOnly`, never `readOnly`.                                                                     |
| `(modeChange)`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | The effective mode flipped.                                                                                  |
| `(zoomChange)`          | `zoom-change`          | percent, `{ zoom, sheet }`                      | The shown sheet's zoom changed.                                                                              |
| `(selectionChange)`     | `selection-change`     | `{ sheet, ref, active }`                        | A1 text of the selection and active cell.                                                                    |
| `(sheetChange)`         | `sheet-change`         | `{ index, name }`                               | The active sheet changed.                                                                                    |
| `(fileCommand)`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Cancelable: `preventDefault()` takes the command over.                                                       |
| `(ribbonAction)`        | `ribbon-action`        | `{ id }`                                        | A command ran.                                                                                               |
| `(ribbonCustomize)`     | `ribbon-customize`     | `string[]`                                      | Customize Ribbon changed the hidden commands.                                                                |
| `(ribbonAddIn)`         | `office-ribbon-add-in` | `{ tab, command }`                              | A host tab command was chosen.                                                                               |
| `(collaborationChange)` | `collaboration-change` | `XlsxCollaborationState`                        | Sharing, connection or people changed.                                                                       |
| `(liveStatus)`          | `live-status`          | `LiveStatus`                                    | Live changes (AutoSave): the state changed, such as saved, saving, waiting for a locked file or in conflict. |

`(readOnlyChange)` pairs with `[readOnly]` for `[(readOnly)]`: it carries the host's own switch and
fires only when that differs from the input, so a `viewer` role lock is never written back.
`(fileCommand)` emits the cancelable event itself. `(workbookLoad)` is the `onLoad` callback of the other bindings: `load` is the handle's
method on this class.

## Handle {#handle}

The component instance is the handle: get it with `viewChild` (or a template reference) and call
its members. `element` is `undefined` before the view is initialised; methods throw `Editor is
not mounted` until then.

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
| `state`                     | A signal of the editor's state (see [Reactive state](#reactive-state)); `null` before the view initialises.                 |

## Reactive state

Both components expose the editor's state as a signal, `state()`:

```ts
@Component({
	selector: 'app-workbook',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<p>
			{{ editor().state()?.dirty ? 'Unsaved changes' : 'Saved' }} - {{ editor().state()?.zoom }}%
		</p>
		<spreadsheet-editor #editor [bytes]="bytes" />
	`,
})
export class WorkbookComponent {
	readonly editor = viewChild.required<SpreadsheetEditorComponent>('editor');
	readonly canUndo = computed(() => this.editor().state()?.canUndo ?? false);
	bytes?: Uint8Array;
}
```

### Signal component

`SpreadsheetEditorSignalsComponent` (`<spreadsheet-editor-signals>`) is the same editor written
with signals: every input is an `input()`, `readOnly` is a `model()` (so `[(readOnly)]` works),
every output is an `output()`, and the handle is its `handle` field rather than methods on the
class. Its outputs are the ones in the table above, except that `onLoad` is `(load)` (there is
no `load` method on this class to clash with). `SpreadsheetEditorComponent` is unchanged, so
existing templates keep working; choose either.

```ts
@Component({
	standalone: true,
	imports: [SpreadsheetEditorSignalsComponent],
	template: `
		<spreadsheet-editor-signals
			#editor
			[bytes]="bytes()"
			[(readOnly)]="locked"
			(load)="opened($event)"
		/>
		<button (click)="editor.handle.undo()" [disabled]="!editor.state()?.canUndo">Undo</button>
	`,
})
export class WorkbookComponent {
	readonly bytes = input<Uint8Array>();
	readonly locked = signal(false);
	opened(detail: WorkbookLoadDetail) {
		console.log(detail.fileName, detail.sheetCount);
	}
}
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

Provide `ViewerBuildingBlocks` (also exported as `SpreadsheetBuildingBlocks`) per host and inject
it. `options` is a writable signal; `toolbarProps`, `loading`, `error`, `mode`, `dirty`,
`selection`, `collaboration`, `editError` and `availability` are computed signals; `handle` is the
usual handle. `<spreadsheet-canvas>`, `<spreadsheet-toolbar>`, `<spreadsheet-formula-bar>` and
`<spreadsheet-sheet-tabs>` take `[toolbarProps]`. See [Building blocks](/building-blocks#angular).

## Cleanup

`ngOnDestroy` removes the element and its listeners and leaves a shared room; the building-block
service follows its injector's `DestroyRef`.

## Collaboration

Set the `collaboration` input to a room (`roomId`, `serverUrl` or `provider`, `user`); a new
object rejoins and `null` leaves. `(collaborationChange)` reports `{ active, roomId, status, synced, people }`.
A `viewer` role makes the editor read-only: `(modeChange)` reports `'view'` with `locked: true`, and
the read-only callback keeps `hostReadOnly` unchanged so a controlled parent never stores the lock.
Unmounting leaves the room. See [Collaboration](/collaboration).

## Hooks, defaults and the assistant

Import the injection helpers and the provider from the package, and call them in an injection
context, such as a field initialiser. `injectExcelCollaboration(editor)` returns
`{ state, join, leave, reconnect }`, with `state` a signal. `injectExcelAssistant(editor, options)`
serves the workbook tools to your own model. `provideOfficeDefaults(source)` in `providers` sets
`theme`, `themeColors` and `locale`, and `injectOfficeDefaults()` reads them. Both helpers work with
`SpreadsheetEditorComponent` and `SpreadsheetEditorSignalsComponent`.

```ts
import { viewChild } from '@angular/core';
import { injectExcelCollaboration, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor); // sharing.state().active, sharing.join({ roomId })
}
```

The rules, the state fields and the limits are on [Collaboration, defaults and the assistant](/host-features).

## Theming

`theme` (`'light'`, `'dark'` or `'auto'`) and `themeColors` (token overrides, applied as
`--xve-*` custom properties) are inputs; the editor also inherits the host's
`data-office-theme` and `--office-*` tokens. Changing either keeps the open workbook, selection
and undo history. See [Theming](/theming).

See the [complete binding contract](/bindings), the [element API](/api) or [try the Angular demo](/demo-angular/).
