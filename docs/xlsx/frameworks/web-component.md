# Web component

`<xlsx-editor>` is the editor itself: every framework binding wraps this one element. Use it
directly from plain HTML or from any framework that renders custom elements.

## Install and register

```sh
npm install xlsx-vanilla-viewer
```

```ts
import { defineXlsxEditor } from 'xlsx-vanilla-viewer';

defineXlsxEditor(); // registers <xlsx-editor> once; a no-op without a DOM
```

The element also ships in `ooxml-ui/xlsx`, which `xlsx-vanilla-viewer` re-exports.

## Use the element

```html
<xlsx-editor id="sheet" locale="de" theme="auto" style="display:block;height:600px"></xlsx-editor>
```

```ts
const sheet = document.querySelector('xlsx-editor')!;
sheet.addEventListener('workbook-load', (event) => console.log(event.detail.sheetCount));
sheet.addEventListener('zoom-change', (event) => (label.textContent = `${event.detail.zoom}%`));
sheet.addEventListener('mode-change', (event) => console.log(event.detail.mode));
await sheet.load(bytes, 'Budget.xlsx');
sheet.zoom = 125;
sheet.mode = 'view';
```

## Attributes and properties

Attributes: `locale`, `read-only`, `file-name`, `author-name`, `theme`, `show-toolbar`,
`show-formula-bar`. Every option of the bindings is a property of the same name (`workbook`,
`hiddenActions`, `themeColors`, `collaboration`, `storage`, `fileProviders`, `imageProvider`,
`googleFonts`, `fonts`, `limits`, `customization`, ...), plus `zoom`, `mode`, `activeSheet`,
`dirty`, `loading` and `collaborationState`. The [element API](/api#attributes-and-properties) lists
them all.

## Events

All events are `CustomEvent`s that bubble and are composed.

| Event                  | `detail`                                        | When                                                                                                         |
| ---------------------- | ----------------------------------------------- | ------------------------------------------------------------------------------------------------------------ |
| `workbook-load`        | `{ workbook, fileName, sheetCount }`            | A file finished opening (not `newWorkbook()` or a model).                                                    |
| `workbook-change`      | `Workbook`                                      | After an edit, a load or a new workbook.                                                                     |
| `workbook-error`       | `Error`                                         | A load, fetch, save or command failed.                                                                       |
| `workbook-warning`     | `string[]`                                      | Content the loader read but could not model.                                                                 |
| `dirty-change`         | `boolean`                                       | Unsaved changes flipped.                                                                                     |
| `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Mirror `hostReadOnly`, never `readOnly`.                                                                     |
| `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | The effective mode flipped.                                                                                  |
| `zoom-change`          | percent, `{ zoom, sheet }`                      | The shown sheet's zoom changed.                                                                              |
| `selection-change`     | `{ sheet, ref, active }`                        | A1 text of the selection and active cell.                                                                    |
| `sheet-change`         | `{ index, name }`                               | The active sheet changed.                                                                                    |
| `file-command`         | `CustomEvent<FileCommandDetail>`                | Cancelable: `preventDefault()` takes the command over.                                                       |
| `ribbon-action`        | `{ id }`                                        | A command ran.                                                                                               |
| `ribbon-customize`     | `string[]`                                      | Customize Ribbon changed the hidden commands.                                                                |
| `office-ribbon-add-in` | `{ tab, command }`                              | A host tab command was chosen.                                                                               |
| `collaboration-change` | `XlsxCollaborationState`                        | Sharing, connection or people changed.                                                                       |
| `live-status`          | `LiveStatus`                                    | Live changes (AutoSave): the state changed, such as saved, saving, waiting for a locked file or in conflict. |
| `validation-error`     | `{ message, title?, ref, style? }`              | A cell edit in progress failed validation.                                                                   |

## Methods

`load`, `newWorkbook`, `save`, `saveBytes`, `download`, `markClean`, `openCloudFile`, `select`,
`getSelection`, `setActiveSheet`, `share`, `undo`, `redo`, `canUndo`, `canRedo`, `focusGrid`,
`commitEdit`, `calculateNow`, `startCollaboration`, `stopCollaboration`, `reconnectCollaboration`,
`getToolbarProps` and `subscribeEditorState`. The bindings' `getZoom()` / `setZoom()` and
`getMode()` / `setMode()` are the `zoom` and `mode` properties here, and `getActiveSheet()` is
`activeSheet`. See the [element API](/api#methods).

## Reactive state

Listen to the events, or call `subscribeEditorState(listener)`, which fires on every state
change (selection, formatting, history, loading) and returns the unsubscribe function; read the
properties (`dirty`, `readOnly`, `mode`, `zoom`, `activeSheet`, `loading`, `fileName`),
`getSelection()`, `canUndo()`, `canRedo()` and `getToolbarProps()` inside it. The framework
packages read exactly these into one snapshot (`createSpreadsheetEditorState` in
`xlsx-vanilla-viewer`).

## Building blocks

Set `surfaceOnly = true` before connecting to mount the grid alone, pass `surfaceActions` for
the dialogs, and build controls from `getToolbarProps()` (its `enabled` and `availability` say
what can run now). See [Building blocks](/building-blocks).

## Cleanup

Removing the element from the page closes its popups and File pages, parks the host fonts and
leaves a shared room; moving it to another parent in the same task keeps the room. Remove your
own event listeners as usual.

## Collaboration

Set `collaboration` (or call `startCollaboration(options)`); `collaboration-change` reports the
state, and a `viewer` role fires `mode-change` with `locked: true`. See [Collaboration](/collaboration).

## Hooks, defaults and the assistant

The `<xlsx-editor>` element has no helpers of its own. Its `collaboration` property, its
`startCollaboration`, `stopCollaboration` and `reconnectCollaboration` methods and its `share()`
method cover sharing. For a host's own Share button or assistant, use the vanilla controllers
`createExcelCollaboration()` and `createExcelAssistant()` from `xlsx-vanilla-viewer`, and point
them at the element with `follow(element)`. Framework packages have their own hooks, described in
[Collaboration, defaults and the assistant](/host-features).

## Theming

The `theme` attribute and the `themeColors` property, plus the inherited `data-office-theme` and
`--office-*` tokens. See [Theming](/theming).
