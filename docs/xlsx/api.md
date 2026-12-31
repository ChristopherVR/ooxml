# Element API

`<xlsx-editor>` (class `XlsxEditorElement`) is the one editor every package mounts. Register it with `defineXlsxEditor()` (exported by every package; registration is idempotent and does nothing without `customElements`), or let `mountEditor` and the framework components do it for you.

```ts
import { defineXlsxEditor } from 'xlsx-vanilla-viewer';

defineXlsxEditor();
const editor = document.createElement('xlsx-editor');
editor.fileName = 'Budget.xlsx';
document.body.append(editor);
await editor.load(bytes, 'Budget.xlsx');
```

## Attributes and properties

| Attribute          | Property         | Type                                                              | Default                                        |
| ------------------ | ---------------- | ----------------------------------------------------------------- | ---------------------------------------------- |
| `locale`           | `locale`         | `en \| fr \| de \| es \| zh-CN \| ja \| ko` (any tag maps to one) | `en`                                           |
| `read-only`        | `readOnly`       | boolean                                                           | `false`                                        |
| `file-name`        | `fileName`       | string                                                            | `Book1.xlsx`                                   |
| `author-name`      | `authorName`     | string                                                            | the User name in File > Options, else `Author` |
| `theme`            | `theme`          | `light \| dark \| auto`                                           | `auto`                                         |
| `show-toolbar`     | `showToolbar`    | boolean (`"false"` hides)                                         | `true`                                         |
| `show-formula-bar` | `showFormulaBar` | boolean (`"false"` hides)                                         | `true`                                         |

Setting `locale` to French, German, Spanish, Simplified Chinese, Japanese or Korean loads that language on demand.
The editor uses English while it loads and relabels the live interface when it is ready.

Properties only:

| Property             | Type                                 | Notes                                                                                                                                                                                                                                                                                                                                                         |
| -------------------- | ------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `themeColors`        | `Partial<Record<...>>`               | Token overrides applied as `--xve-*` custom properties ([theming](/theming)).                                                                                                                                                                                                                                                                                 |
| `validateReplace`    | `boolean`                            | Replace and Replace All check data validation; refused cells stay unchanged (default `false`, like Excel).                                                                                                                                                                                                                                                    |
| `hiddenActions`      | `string[]`                           | Ribbon controls, title-bar items and context-menu entries to hide, by stable id. `file.encrypt` removes the Protect Workbook card on File > Info and its Encrypt Workbook command in Tell me (a read-only workbook never offers either).                                                                                                                      |
| `ribbonAddIns`       | `RibbonAddInTab[]`                   | Tabs the host adds after the built-in ones ([bindings](/bindings#ribbon-add-in-tabs)).                                                                                                                                                                                                                                                                        |
| `workbook`           | `Workbook \| null`                   | Get the open workbook, or set one to replace it. Reading it finishes a recalculation still under way.                                                                                                                                                                                                                                                         |
| `dirty`              | `boolean` (read only)                | Unsaved edits.                                                                                                                                                                                                                                                                                                                                                |
| `activeSheet`        | `number`                             | Zero-based index of the visible sheet.                                                                                                                                                                                                                                                                                                                        |
| `zoom`               | `number`                             | The shown sheet's zoom in percent (100 with no workbook). Setting it clamps to 10 to 400 as View > Zoom does and is saved with the sheet; not an undo step. Fires `zoom-change`.                                                                                                                                                                              |
| `mode`               | `'edit' \| 'view'`                   | Excel's Editing / Viewing. Setting it sets `readOnly`; `edit` stays `view` while a `viewer` role, a read-only file or `capabilities.edit` holds the workbook. Fires `mode-change`.                                                                                                                                                                            |
| `collaboration`      | `XlsxCollaborationOptions \| null`   | Shares the open workbook in a room while set ([collaboration](/collaboration)).                                                                                                                                                                                                                                                                               |
| `collaborationState` | `XlsxCollaborationState` (read only) | Whether sharing, the connection status and who is in the room.                                                                                                                                                                                                                                                                                                |
| `customization`      | `ExcelCustomization \| null`         | Capabilities, hidden ribbon tabs (File included), host File tab pages and host menu commands, plus `proofing` (Spelling, Thesaurus and Translate providers), `account` (File > Account profile) and `help` (Help, Training and Feedback links) ([below](#customization)).                                                                                     |
| `googleFonts`        | `false \| { baseUrl }`               | Webfont fallback for fonts the reader has neither installed nor embedded. Unset, the reader's Trust Center choice applies (off by default).                                                                                                                                                                                                                   |
| `fonts`              | `HostFont[] \| null`                 | Font files the host supplies: `{ family, data, bold?, italic? }` bytes, `FontFace` objects or `{ family, src }` URLs. Registered before a loaded workbook is first laid out and used when printing; changing it replaces the faces and lays text out again, and they are removed when the element is removed. Nothing is fetched except a URL the host names. |
| `surfaceOnly`        | boolean                              | Set before mounting to omit application UI; pair it with `surfaceActions`.                                                                                                                                                                                                                                                                                    |
| `surfaceActions`     | `SurfaceHostActions`                 | Host callbacks that stand in for dialogs when `surfaceOnly` is set. A workflow without a callback is reported as not enabled in `getToolbarProps().enabled`.                                                                                                                                                                                                  |
| `loading`            | `boolean` (read only)                | Whether a workbook is being opened.                                                                                                                                                                                                                                                                                                                           |
| `limits`             | `XlsxLoadLimits \| undefined`        | Package limits for subsequent loads (for example `maxInputBytes`); omitted fields keep the core defaults. The bindings forward it as the `limits` prop.                                                                                                                                                                                                       |

## Customization

`customization` takes one `ExcelCustomization` object, the shared contract of `ooxml-core/embedding` that Word, PowerPoint and Visio take too. Every binding forwards it as the `customization` prop or input. It is applied when the object identity changes, so keep it stable; `null` restores the defaults.

```ts
editor.customization = {
	capabilities: { print: false, export: false, copy: false },
	backstage: { extraPages: [{ id: 'policies', label: 'Policies', render: 'acme-policies' }] },
	contextMenu: {
		extraCommands: [{ id: 'send', label: 'Send range', onSelect: ({ ref }) => send(ref) }],
	},
};
```

| Field                       | Effect                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| --------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `capabilities`              | `false` removes every path to the capability (`EXCEL_CAPABILITY_IDS`): `edit` (read-only whatever `readOnly` says), `open` (New, Open), `save`, `export` (Save As, Export), `print`, `share`, `settings` (Options), `copy` (Copy, Cut, which then do nothing, and native copy from the formula bar and dialogs), `comment` (New and Delete Comment) and `find` (Find, Replace). The commands are hidden through the same registry as `hiddenActions` (ribbon, Tell me, context menus, shortcuts, title bar) and refuse to run, and their File tab pages go. `hiddenActions` is unchanged; the two are unioned.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| `ribbon.hiddenTabs`         | Native ribbon tabs to remove (`EXCEL_RIBBON_TAB_IDS`), contextual tabs included. `file` removes the File tab and its backstage at every width: no key tip (Alt, F) or other UI path opens it, the Info, Save As, Options and Encrypt Workbook commands (Tell me included) are hidden and refused, and the status bar compatibility notes go with it, and an open backstage closes and returns focus to the ribbon. Save, Ctrl+S, Ctrl+O, Ctrl+P, Quick Access Save, `storage` and `file-command` keep working unless a capability removes them. A hidden selected tab hands over to the first remaining one; host tabs (`ribbonAddIns`) are not affected. The signature badge and message bar keep showing the verification state as plain text, and Tell me leaves out commands that live only on hidden tabs. Changes apply at runtime per instance.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| `people`                    | The host's people directory for @mentions in threaded comments: `{ search({ query, limit, signal }) }` returning `{ id, displayName, userId?, providerId?, email?, avatarUrl? }` records (synchronously or as a promise). Typing `@` in a comment or reply box then opens a suggestion list (arrow keys, Enter or Tab to pick, Escape to close); a picked person is saved as a mention and a person record. Absent: `@` is plain text and nothing is requested.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| `backstage.extraPages`      | Host File tab pages `{ id, label, group?, order?, render }` after the built-in pages of their group. `render` is a mount function `(container, context) => cleanup \| { update, destroy }`, a custom element tag or `{ element, properties }`; it mounts the first time the page is shown, receives an `ExcelRegionContext` (`editor`, `fileName`, `locale`, `canEdit`, `activeSheet`, `close`) and is torn down when the page is removed or the editor disconnects.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| `dataSources`               | Opt in to refreshing what Data > Edit Links and Queries & Connections list. `linkedWorkbooks.resolve({ target, index, purpose, signal })` returns the bytes of a linked workbook for Update Values; `connections.refresh({ connection, maxRows, maxColumns, signal })` returns `{ columns?, rows }` for a connection's query tables (optional `canRefresh(connection)` turns a connection off). `getData: { kinds, load({ kind, maxRows, maxColumns, signal }) }` turns on Get Data > From Web, From Database and From Other Sources for the listed `kinds` (`web`, `database`, `other`): the host shows its own picker and returns `{ name?, columns?, rows }`, which becomes a table on a new sheet, or `undefined` when the user cancels. With `connection: { name, description?, source? }` in the result the workbook keeps a connection, and Refresh asks `connections.refresh` for it again, also after reopening. Those texts are saved in the file, so leave out passwords and tokens. Without them these commands stay off with a reason; the editor itself never fetches. Calls time out after 60 seconds, results are bounded (rows, columns, cells, text) and only become cell values. Links and connections are read only while the workbook is read only or shared. See [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md#excel-data-connections-and-external-links). |
| `customLists`               | The user's custom lists (File > Options > Advanced > Edit Custom Lists and the Sort dialog) from the host's own profile: `{ lists, save?(lists) }`. `lists` holds the lists the user has now; pass a new object when they change. An edit of the user stays until `lists` differs from what it was, also when an object with the old lists is passed again. The first 255 lists are used, and one whose joined items pass 8,192 characters is not offered; `save` still receives such entries unchanged in their place. `save` receives every list after each change (a promise is allowed, a rejection is shown to the user). The browser's localStorage is then neither read nor written for them. Absent: they are kept in localStorage.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| `allowExternalContent`      | Off by default. `true` lets the browser load pictures that a workbook links to on the web, which tells those servers that the workbook was opened; otherwise their frame says that the picture was not downloaded.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| `contextMenu.extraCommands` | Host commands `{ id, label, icon?, group?, when?, disabled?, onSelect }` in the cell, row header, column header and sheet-tab menus, above (`top`, default) or below (`bottom`) the built-in entries. `onSelect` runs after the menu closes with an `ExcelMenuContext` (`menu`: `cell`, `row`, `column` or `sheetTab`; `sheet`, `sheetName`, `ref`, `active`, `readOnly`); use `when` to offer a command in some menus only. Labels are shown as given.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| `activeContent`             | `{ fileOrigin?, linkedMacros?, activeX? }`: what the host allows of the macros and controls in a file. `fileOrigin: 'internet'` blocks its macros: the message bar is red and has no Enable Content. `linkedMacros: false` keeps buttons with a macro of another workbook inert. It never enables anything, and `disable-macros` overrides it. See [Macros and controls in files](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/embedding.md#macros-and-controls-in-files).                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |

`edit: false` is a read-only lock of its own beside the host's `readOnly` and a collaboration `viewer` role: none of them lifts another, and leaving a room keeps it. `readonly-change` reports it in `readOnly` with `locked: false` (only a `viewer` role sets `locked`) and leaves `hostReadOnly` alone, so a binding that mirrors `hostReadOnly` never writes the capability back. Capabilities are UI policy, not workbook protection. Region replacement (the Options dialog, panes) is not offered for Excel yet. All products side by side are mapped in the [embedding guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/embedding.md).

## Methods

| Method                           | Returns                   | Notes                                                                                                                                                                                                                             |
| -------------------------------- | ------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `load(bytes, fileName?)`         | `Promise<void>`           | `.xlsx`, `.xlsm`, `.xltx`, `.xls`, `.csv`; the format is sniffed from the bytes. Emits `workbook-error` and rejects on failure.                                                                                                   |
| `newWorkbook()`                  | `void`                    | A blank workbook named `Book1.xlsx`.                                                                                                                                                                                              |
| `replaceContent(bytes)`          | `Promise<void>`           | Replaces the open workbook with `bytes` as an in-place edit. Resolves when applied; rejects with an `AbortError` and leaves the workbook as it was when refused. See [host features](/host-features#replacing-the-open-workbook). |
| `save()`                         | `Promise<Blob>`           | `.xlsx`. Does not clear `dirty`.                                                                                                                                                                                                  |
| `saveBytes(format?)`             | `Promise<Uint8Array>`     | `'xlsx'` (default), `'csv'` (the active sheet, formatted values) or `'ods'` (an OpenDocument Spreadsheet).                                                                                                                        |
| `download(name?)`                | `Promise<void>`           | Saves, downloads, then `markClean()`.                                                                                                                                                                                             |
| `markClean()`                    | `void`                    |                                                                                                                                                                                                                                   |
| `select(ref)`                    | `void`                    | An A1 cell or range on the active sheet (`'C3'`, `'A1:D20'`).                                                                                                                                                                     |
| `getSelection()`                 | `string`                  | The current selection as an A1 reference.                                                                                                                                                                                         |
| `setActiveSheet(index)`          | `void`                    |                                                                                                                                                                                                                                   |
| `calculateNow()`                 | `void`                    | Recalculates the whole workbook, for example after a host image provider finishes loading.                                                                                                                                        |
| `undo()`, `redo()`               | `void`                    | While shared, only this window's edits are undone.                                                                                                                                                                                |
| `canUndo()`, `canRedo()`         | `boolean`                 | Whether `undo()` or `redo()` would do something now (false while read-only or loading).                                                                                                                                           |
| `setLiveEnabled(isEnabled)`      | `void`                    | Turns live changes on or off for the open workbook, as the AutoSave switch does. Does nothing for a storage without `live`.                                                                                                       |
| `startCollaboration(options)`    | `Promise<void>`           | Joins a room; rejects when already sharing or no workbook is open.                                                                                                                                                                |
| `stopCollaboration()`            | `void`                    | Leaves the room and clears `collaboration`; the workbook stays as it is.                                                                                                                                                          |
| `reconnectCollaboration()`       | `void`                    | Restarts the connection, keeping changes made offline.                                                                                                                                                                            |
| `share()`                        | `void`                    | Opens the Share dialog.                                                                                                                                                                                                           |
| `focusGrid()`                    | `void`                    | Moves keyboard focus to the grid so typing edits the active cell.                                                                                                                                                                 |
| `openCloudFile(file)`            | `Promise<void>`           | Opens a file a host got from a `CloudFileProvider`, as File > Open > OneDrive does: read-only when `file.canEdit` is false, Save and Save As routed to `file.storage`. Rejects when the load fails.                               |
| `commitEdit()`                   | `boolean`                 | Commits an in-progress cell edit before a host navigates or persists. `false` means validation blocked it.                                                                                                                        |
| `getToolbarProps()`              | `SpreadsheetToolbarProps` | The headless toolbar state and `enabled` flags for custom controls ([building blocks](/building-blocks)).                                                                                                                         |
| `subscribeEditorState(listener)` | `() => void`              | Calls `listener` on each editor state change; returns the unsubscribe function.                                                                                                                                                   |

## Events

All events are `CustomEvent`s that bubble and cross the shadow boundary (`composed`).

| Event                  | `detail`                                                                                                         | Notes                                                                                                                               |
| ---------------------- | ---------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------- |
| `workbook-change`      | `{ workbook }`                                                                                                   | After an edit, a load or a new workbook, and when a slow recalculation has settled (until then `workbook.valuesStale` is set).      |
| `workbook-load`        | `{ workbook, fileName, sheetCount }`                                                                             | A file finished opening without an error (`load()`, `openCloudFile()`, File > Open). Not for `newWorkbook()` or a `workbook` model. |
| `workbook-error`       | `{ error, message }`                                                                                             | A load or save failed.                                                                                                              |
| `workbook-warning`     | `{ warnings }`                                                                                                   | Content the loader read but could not model.                                                                                        |
| `readonly-change`      | `{ readOnly, locked, hostReadOnly }`                                                                             | The effective read-only state. `locked` is set by a collaboration `viewer` role; `hostReadOnly` is the host's own switch.           |
| `mode-change`          | `{ mode, locked }`                                                                                               | The effective mode flipped between `edit` and `view`; fires with `readonly-change` when the effective value changes.                |
| `zoom-change`          | `{ zoom, sheet }`                                                                                                | The shown sheet's zoom changed (View > Zoom, the status bar slider, `zoom`, a sheet switch or a load).                              |
| `ribbon-action`        | `{ id }`                                                                                                         | A ribbon command ran.                                                                                                               |
| `ribbon-customize`     | `{ hiddenActions }`                                                                                              | The user changed which ribbon commands are shown (File > Options > Customize Ribbon).                                               |
| `file-command`         | `{ command: 'new' \| 'open' \| 'save' \| 'saveAs' \| 'export' \| 'exportCsv' \| 'print' \| 'share' \| 'close' }` | **Cancelable**: `preventDefault()` to handle it yourself.                                                                           |
| `selection-change`     | `{ sheet, ref, active }`                                                                                         | `ref` is the selected range, `active` the active cell.                                                                              |
| `sheet-change`         | `{ index, name }`                                                                                                |                                                                                                                                     |
| `dirty-change`         | `{ dirty }`                                                                                                      |                                                                                                                                     |
| `office-ribbon-add-in` | `{ tab, command }`                                                                                               | A command of a host tab (`ribbonAddIns`) was chosen.                                                                                |
| `collaboration-change` | `{ active, roomId, status, synced, people }`                                                                     | Sharing started or stopped, the connection changed, or someone joined or left.                                                      |
| `live-status`          | `{ state, connection, received }`                                                                                | Live changes (AutoSave): the state changed, such as saved, saving, waiting for a locked file or in conflict.                        |
| `validation-error`     | `{ message, title?, ref, style? }`                                                                               | A cell edit in progress failed validation and stays open until corrected or canceled.                                               |

The framework bindings forward every event but `validation-error` (which `mountEditorSurface` reports as `onValidationError`), including `workbook-load` (`onLoad`), `mode-change` (`onModeChange`) and `zoom-change` (`onZoomChange`) (for example `onFileCommand`, `fileCommand` and `onfilecommand`); see [framework bindings](/bindings#callbacks-and-events).

```ts
editor.addEventListener('file-command', (event) => {
	if (event.detail.command === 'save') {
		event.preventDefault();
		void editor
			.save()
			.then(uploadToMyStorage)
			.then(() => editor.markClean());
	}
});
```

## Host-owned storage

`storage` (a property of the element and a prop of every binding) takes a `DocumentStorage` from
`ooxml-core/embedding`. When it is set:

- File > Save, Save As and Ctrl+S hand the saved workbook to `storage.save(bytes, meta)` instead of
  downloading it. `meta` is `{ fileName, mimeType, reason }`, with `reason` `'save'` or `'saveAs'`;
  `.xls` and `.csv` sources are saved as `.xlsx`, as a download is. Once it resolves the workbook
  is marked clean; if it resolves with `{ fileName }` the title bar takes that name. A rejection is
  reported as `workbook-error` and the workbook stays dirty.
- What `save` answers decides where the next Save goes. Reject when the user cancels. Resolve with
  `{ keepOriginal: true }` when you stored a separate copy: the open workbook stays what it was. Any
  other success means that the workbook now is the file you stored, under the returned `fileName` or
  else the name you were given, and a later `'save'` means that file.
- File > Open calls `storage.open()` when the storage has one and opens the `{ bytes, fileName }`
  it resolves with (`undefined` means the user canceled). Without `open` the file picker is used.
- A workbook started with File > New has no file yet. Its first save arrives with `reason: 'saveAs'`,
  whatever command ran and whatever `fileName` you set meanwhile, so do not write it over the file
  you opened. Once `save` resolves, the workbook has the returned name and Save is a plain `'save'`
  again. Opening a file ends it too. New also leaves a shared room, so nobody else gets the new
  workbook in place of theirs. `workbook-change` carries it like any other change: if you store from
  that event, handle the `new` `file-command` and switch to a new file there.
  A template raises the same event, with `detail.document()` to build its `{ fileName, bytes }`.
  A workbook you start yourself (`newWorkbook()`) saves as before.
- One save runs at a time: Save while a save is pending is ignored, not queued (while live changes
  save by themselves, it waits for that save and then runs). An edit made while
  the host save runs keeps the workbook dirty, since the saved bytes do not contain it.
- `file-command` still fires first; a host that calls `preventDefault()` handles the command
  itself and `storage` is not called.

### Live changes

A storage, or an opened cloud file, with a `live` source (the OneDrive provider with `live: true`)
keeps the open workbook and the stored file together while the workbook is open:

- What others store appears as a change of the open workbook. Only what differs is written; the
  selection, the cells on screen and the undo steps move with their rows and columns. Undo never
  takes back what others wrote. An undo step that cannot follow such a change safely is dropped.
- When a version cannot be applied like that (another default cell style, file format or date
  system, changed macros or signatures), it opens in place of the workbook: sheet, selection and
  zoom stay, and the undo history starts again.
- Edits are saved without being asked. `storage.save` then gets `isAutomatic: true` in its `meta`,
  and no `file-command` fires. Workbooks for which File > Save would ask something, run a macro or
  make a copy are not saved like this: read-only, new, converted, `.csv` and macro-event workbooks.
- The title bar gets an AutoSave switch; `setLiveEnabled(isEnabled)` does the same from a host's own
  chrome. `live-status` reports each change of `{ state, connection, received }`.
- Encrypted workbooks and workbooks in a shared room (`collaboration`) have no live changes.

Export, Save as CSV and Print still download or print in the browser. File > Options > Save enables
AutoRecover for named workbooks. Supply `readRecovery`, `writeRecovery`, and `clearRecovery` to keep
the copies in host storage. Excel skips password-protected workbooks.

```ts
editor.storage = {
	save: (bytes, { fileName }) => myDrive.put(fileName, bytes),
	open: () => myDrive.pick(), // resolves { bytes, fileName } or undefined
};
```

## Cloud places in File > Open

`fileProviders` (a property of the element and a prop of every binding) takes an array of
`CloudFileProvider` (`ooxml-core/embedding`), for example `createOneDriveFileProvider` from
`ooxml-core/embedding/onedrive`. Empty or omitted, File > Open is unchanged. With providers, File >
Open lists "This device" (Browse) and one place per provider, which shows the shared
`<office-ui-cloud-files>` browser limited to `.xlsx`. Its strings follow the editor `locale`.

- Opening a file asks to discard unsaved changes, as Open does, then loads the bytes through the
  normal load path, takes the file's name and closes the File view.
- The workbook then saves through the file's own `storage`, not the host `storage`: Save and Ctrl+S
  write to the same item, Save As writes a copy, and the workbook is marked clean only after the
  provider resolved. A rejected save is reported as `workbook-error` and the workbook stays dirty.
  Opening, creating or loading another workbook returns Save to the host `storage`.
- A file the provider reports as `canEdit: false` opens read-only (`readOnly` is true, a
  `readonly-change` event fires). The stricter of the host's `readOnly` and the file wins, and the
  host's own value is not changed.

```ts
import { createOneDriveFileProvider } from 'ooxml-core/embedding/onedrive';
import { mergeWorkbookSnapshots } from 'ooxml-core/xlsx/collab';

editor.fileProviders = [
	createOneDriveFileProvider({
		getAccessToken,
		signIn,
		mergers: {
			xlsx: ({ base, local, remote, choices }) =>
				mergeWorkbookSnapshots(base.bytes, local, remote.bytes, { choices }),
		},
	}),
];
```

## Host menus and workflows {#host-menus-and-workflows}

A host-owned surface (the [building blocks](/building-blocks), or `<xlsx-editor>` with `surfaceOnly` and `surfaceActions`) has no context menus, Format Cells, Find and Replace or Insert Function dialogs of its own. The host draws them through the callbacks below, or through the operations on `toolbarProps`. The behaviour is described in [Context menus and workflow operations](/building-blocks#context-menus-and-workflow-operations); this section gives the types and the refusal conditions.

The callbacks are set on `surfaceActions`, or passed as options to `useViewerBuildingBlocks`, `createViewerBuildingBlocks` and `mountEditorSurface`.

### Context menu callbacks {#context-menu-callbacks}

```ts
onContextMenu?: (request: ContextMenuRequest) => boolean | void;
onContextMenuItems?: (request: ContextMenuRequest) => ContextMenuCustomization | void;
```

`onContextMenu` runs for a right click or Shift+F10 on a cell, a row header, a column header or a sheet tab. Return `true` to suppress the native menu and draw your own; any other return value shows the native menu. `onContextMenuItems` runs only when `onContextMenu` did not return `true`. It filters and extends the native menu, which still draws.

```ts
type ContextMenuKind = 'cell' | 'row' | 'column' | 'tab';

interface SurfaceActionContext {
	sheet: number;
	sheetName: string;
	selection: string; // A1 text
	activeCell: string; // A1 text
}

interface ContextMenuItem {
	id: string;
	label: string; // localized
	command?: string;
	enabled: boolean;
	checked?: boolean;
	shortcut?: string;
	separatorBefore?: boolean;
}

interface ContextMenuModel extends SurfaceActionContext {
	menu: ContextMenuKind;
	menuSheet: number; // the clicked tab for 'tab', the active sheet otherwise
	readOnly: boolean;
	items: ContextMenuItem[];
	execute(id: string): Promise<boolean>;
}

interface ContextMenuRequest extends ContextMenuModel {
	x: number; // client coordinates of the right click
	y: number;
}

interface HostContextMenuItem {
	id: string; // unique among the host items of one menu; an empty or repeated id is ignored
	label: string;
	enabled?: boolean | (() => boolean); // a function is evaluated again when the item runs
	requiresEdit?: boolean; // disabled, and refused when run, in a read-only workbook
	checked?: boolean;
	separatorBefore?: boolean;
	position?: 'top' | 'bottom'; // default 'top'
	onSelect(request: ContextMenuRequest): void | Promise<void>;
}

interface ContextMenuCustomization {
	hide?: readonly string[]; // native item ids from request.items
	add?: readonly HostContextMenuItem[];
}
```

`request.execute(id)` resolves `true` when the item ran. It resolves `false` when the cell edit in progress fails validation (the edit stays open), when `id` is not in `items`, or when the item cannot run at that moment (read-only, sheet protection, or a command that is not available in surface mode). A tab menu activates its sheet first. Host items from `onContextMenuItems` run `onSelect(request)` after the menu closes, unless they are disabled by then.

### toolbarProps.contextMenu {#toolbarprops-contextmenu}

```ts
contextMenu(menu: ContextMenuKind, sheet?: number): ContextMenuModel;
```

Returns the same model without a right click, for a host that draws its own sheet tabs or toolbar. `sheet` defaults to the active sheet and is the tab a `'tab'` menu is for. Items whose command is not available in surface mode are listed with `enabled: false`. Format Cells is enabled when `onOpenFormatCells` is installed and the workbook is editable. Entries that run an action of the bundled tab strip, such as Rename, are listed disabled.

### Workflow callbacks {#workflow-callbacks}

```ts
onOpenFormatCells?: (request: FormatCellsRequest) => void;
onOpenFindReplace?: (request: FindReplaceRequest) => void;
onOpenInsertFunction?: (request: InsertFunctionRequest) => void;

interface FormatCellsRequest extends SurfaceActionContext, FormatCellsOperations {}
interface FindReplaceRequest extends SurfaceActionContext, FindOperations {}
interface InsertFunctionRequest extends SurfaceActionContext, InsertFunctionOperations {}
```

Each request carries the context above plus the operations of that workflow, described below. The callback runs only when the workflow is available: Format Cells and Insert Function need edit rights, Find and Replace does not. The pending cell edit is committed first. The `onOpen*` functions on `toolbarProps` return a `Promise<boolean>`, which is `false` when the callback is missing, the edit rights are missing, or the pending edit fails validation.

### toolbarProps.workflows {#toolbarprops-workflows}

`toolbarProps.workflows` holds the same operations without a callback, so a panel that is always open needs no `onOpen*` callback. Each operation re-reads read-only state, sheet protection and the pending cell edit when it runs.

#### Format Cells {#format-cells-operations}

```ts
interface FormatCellsOperations {
	getState(): FormatCellsState;
	canApply(): boolean;
	apply(patch: StylePatch): boolean;
}

interface FormatAspect<T> {
	value: T; // the properties every examined cell agrees on
	mixed: string[]; // the names of the properties that differ
}

interface FormatCellsState {
	font: FormatAspect<Font>;
	alignment: FormatAspect<Alignment>;
	border: FormatAspect<Border>;
	protection: FormatAspect<Protection>;
	numFmt: string | null; // null when the selection mixes formats
	fill: Fill | null; // null when the selection mixes fills
	complete: boolean; // false when the selection has more than 4096 cells
}
```

- `getState()` returns the formatting of the selection. When `complete` is `false`, the mixed lists are partial.
- `canApply()` is true when the workbook is editable and sheet protection allows formatting.
- `apply(patch)` applies a `StylePatch` to the selection as one undo step. It returns `false`, with nothing changed, when `canApply()` is false or the pending cell edit fails validation.

#### Find and Replace {#find-and-replace-operations}

```ts
interface FindQuery {
	text: string;
	sheet?: number;
	range?: CellRange; // only with sheet
	matchCase?: boolean;
	wholeCell?: boolean;
	lookIn?: 'formulas' | 'values' | 'comments';
	wildcards?: boolean; // default true
	order?: 'rows' | 'columns';
}

interface FindMatch {
	sheet: number;
	row: number;
	col: number;
	text: string;
}

interface FindOperations {
	canReplace(): boolean;
	findAll(query: FindQuery): FindMatch[];
	findNext(query: FindQuery, options?: { backwards?: boolean }): FindMatch | undefined;
	select(match: FindMatch): boolean;
	replace(query: FindQuery, replacement: string, options?: ReplaceOptions): boolean;
	replaceAll(query: FindQuery, replacement: string, options?: ReplaceOptions): number;
}
```

- `canReplace()` is true when the workbook is editable. Finding never needs edit rights.
- `findAll(query)` returns every match and works in a read-only workbook. It returns `[]` for an empty `text`, or when the editor is not connected or is loading.
- `findNext(query, { backwards })` selects the next (or previous) match after the active cell, wrapping. It returns `undefined` when there is no match or the pending cell edit fails validation.
- `select(match)` selects a match from `findAll`. It returns `false` when the editor is not ready or the sheet does not exist.
- `replace(query, replacement)` replaces the match at the active cell, if there is one, and selects the next match. It returns `true` only when a cell was replaced. It returns `false` when the workbook is read-only, the pending edit fails validation, or the active cell is a locked cell on a protected sheet. Like Excel's own Replace, it does not apply data validation.
- `replaceAll(query, replacement)` returns how many cells changed. It returns `0` when the workbook is read-only or the pending edit fails validation. Cells locked by sheet protection are skipped. Data validation is not applied.

Both take an optional third argument `{ validate?, onRefused? }` (`ReplaceOptions`). With `validate: true`, or the editor's `validateReplace` option, a value the cell's data validation refuses is left unchanged and reported once per call to `onRefused` as `{ sheet, row, col, ref, value, message, title? }`; `validate: false` opts one call out of the editor option.

#### Insert Function {#insert-function-operations}

```ts
interface FunctionDoc {
	name: string;
	category: string;
	syntax: string; // for example SUM(number1, [number2], ...)
	description: string; // localized
}

interface InsertFunctionOperations {
	categories(): string[];
	search(options?: { text?: string; category?: 'all' | 'recent' | string }): FunctionDoc[];
	canInsert(): boolean;
	insert(name: string, args?: string): { text: string; caret: number } | undefined;
}
```

- `categories()` returns the distinct category names, sorted.
- `search(options)` matches `text` against the name first, then the description words. `category` is `'all'` (the default), `'recent'` for recently used functions, or a category name.
- `canInsert()` is true when the workbook is editable.
- `insert(name, args?)` inserts `NAME(`, or `NAME(args)` when `args` is given, at the caret of the open formula draft. When no draft is open it starts `=NAME(`. The insertion never goes before the leading `=`. It returns the draft `text` and `caret` afterwards, so input can continue from there. It returns `undefined`, and changes nothing, when the workbook is read-only, `name` is not a documented function, or the open draft is plain text (one that does not start with `=`).

### toolbarProps.enabled flags {#toolbarprops-enabled}

| Flag                 | True when                                                                                                    |
| -------------------- | ------------------------------------------------------------------------------------------------------------ |
| `contextMenu`        | `onContextMenu` is installed and the editor is connected.                                                    |
| `find`               | The editor is connected, loaded and has a session. No edit rights needed.                                    |
| `replace`            | The workbook is editable (`workflows.find.canReplace()`).                                                    |
| `applyFormatCells`   | Formatting may be applied now: editable and sheet protection allows it (`workflows.formatCells.canApply()`). |
| `insertFunctionCall` | The workbook is editable (`workflows.insertFunction.canInsert()`).                                           |
| `formatCells`        | `onOpenFormatCells` is installed and the workbook is editable.                                               |
| `findReplace`        | `onOpenFindReplace` is installed.                                                                            |
| `insertFunction`     | `onOpenInsertFunction` is installed and the workbook is editable.                                            |

The flags are computed for each `toolbarProps` snapshot. Each operation checks its state again when it runs.

### toolbarProps.availability {#toolbarprops-availability}

`availability` has the same keys as `enabled` (plus `undo`, `redo` and the formatting controls),
each `{ available, reason? }`. `available` always equals the `enabled` flag; when it is false,
`reason` is a code, not text, so a host shows its own message in its own language:

| Code              | Meaning                                                                                        |
| ----------------- | ---------------------------------------------------------------------------------------------- |
| `not-ready`       | Not connected, no workbook open, or a file is still loading.                                   |
| `read-only`       | Viewing, a `viewer` role, a read-only file or `capabilities.edit` off.                         |
| `protected`       | Sheet protection forbids it on the active sheet.                                               |
| `hidden`          | The host hid the command (`hiddenActions` or `customization`).                                 |
| `nothing-to-undo` | Undo has no history to undo (`nothing-to-redo` for Redo).                                      |
| `no-host-action`  | The workflow needs a host callback (`onOpenFormatCells`, `onOpenShareDialog`, ...) not passed. |
| `edit-invalid`    | Only from `runBlockAction`: the cell edit in progress refused to commit.                       |
| `unavailable`     | Not possible here for another reason.                                                          |

Every framework package exports `runBlockAction(toolbarProps, id, run)`, which returns `{ ok: true }`
or `{ ok: false, code }` with one of these codes.

### Example {#host-menus-and-workflows-example}

```tsx
import { useViewerBuildingBlocks } from '@christophervr/xlsx-react-viewer';

const { toolbarProps } = useViewerBuildingBlocks({
	workbook,
	canEdit: true,
	onContextMenu(request) {
		if (request.menu !== 'cell') return; // headers and tabs keep the native menu
		showMyMenu(request.x, request.y, request.items, (id) => request.execute(id));
		return true; // suppress the native menu
	},
	onOpenFindReplace: ({ findAll, select }) => showFindPanel({ findAll, select }),
});

// Later, from a panel of your own (toolbarProps is null until the canvas mounts):
toolbarProps?.workflows.formatCells.apply({ font: { bold: true } });
```

## Shadow parts

The element exposes its regions as CSS shadow parts, for styling with `xlsx-editor::part(grid)` and for tests: `ribbon`, `name-box`, `formula-bar`, `grid`, `sheet-tabs`, `status-bar`, `title-bar`, `backstage` and `page-layout` (Page Layout view).
