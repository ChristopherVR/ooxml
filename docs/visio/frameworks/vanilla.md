# Vanilla JavaScript

`visio-vanilla-viewer` gives you the shared `<visio-viewer>` without a framework: a controller
object with the handle, state, events, setters and `destroy()`, and building-block mount functions
that each return a disposer.

## Install

```bash
npm install visio-vanilla-viewer
```

## Usage

```ts
import { createVisioViewer } from 'visio-vanilla-viewer';

const viewer = createVisioViewer(document.getElementById('diagram')!, {
	theme: 'auto',
	onReady: () => console.log('mounted'),
	onDirtyChange: (dirty) => (saveButton.disabled = !dirty),
	onModeChange: (mode) => console.log('now', mode),
	onError: console.error,
});
fileInput.addEventListener('change', () => {
	const file = fileInput.files?.[0];
	if (file) void viewer.load(file);
});
const stop = viewer.subscribe((state) => (pageLabel.textContent = `Page ${state.pageIndex + 1}`));
// Later:
stop();
viewer.destroy(); // idempotent
```

The host element needs a height. You can also use the element directly
(`<visio-viewer>`, registered by `registerVisioViewer()`), or `mountViewer(host, options)`, the
lower-level binding the frameworks share (`update()` and `destroy()` only).

## Options

`createVisioViewer(host, options)` takes every property below, the `events` map and the named
callback slots. `update(patch)` changes any of them later; omitted ones keep their value.

| Option          | Type                                | What it does                                                                                                                                                              |
| --------------- | ----------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `document`      | `VisioDocument \| null`             | A parsed drawing to show, or `null` to clear it. Use `load()` for bytes, a `Blob` or a `File`.                                                                            |
| `pageIndex`     | `number`                            | The zero-based page to show.                                                                                                                                              |
| `zoom`          | `number`                            | The zoom, where `1` is 100% (10% to 800%).                                                                                                                                |
| `showToolbar`   | `boolean`                           | Shows or hides the ribbon.                                                                                                                                                |
| `canEdit`       | `boolean`                           | Editing permission. The viewer is editable unless you pass `false`.                                                                                                       |
| `readOnly`      | `boolean`                           | `true` makes the drawing read-only and wins over `canEdit`; leaving it out lifts only this restriction.                                                                   |
| `locale`        | `string`                            | Interface language, such as `fr` or `zh-CN`. Empty follows File > Options, `lang`, the page and the browser.                                                              |
| `theme`         | `'light' \| 'dark' \| 'auto'`       | Scopes the Office theme to this viewer; `auto` (the default, also when you drop the prop) follows the page. See [theming](/theming#the-theme-and-themecolors-properties). |
| `themeColors`   | `VisioThemeColors \| null`          | `--vv-*` colour overrides, such as `{ accent: '#0f6cbd' }`; dropping the prop removes them.                                                                               |
| `ribbonAddIns`  | `RibbonAddInTab[]`                  | Tabs your app adds after Help, as an Office add-in does.                                                                                                                  |
| `collaboration` | `VisioCollaborationOptions \| null` | Shares the open drawing in a room while set; `null` leaves it.                                                                                                            |
| `storage`       | `DocumentStorage \| null`           | Host-owned Save, Open and AutoRecover instead of downloads and IndexedDB.                                                                                                 |
| `fileProviders` | `CloudFileProvider[]`               | Cloud places for File > Open, such as OneDrive.                                                                                                                           |
| `customization` | `VisioCustomization \| null`        | Capabilities, hidden ribbon tabs, host File tab pages and context menu commands.                                                                                          |
| `fonts`         | `HostFontsOption`                   | Font files your app supplies: drawn, printed and embedded in PDF.                                                                                                         |
| `limits`        | `Partial<VisioPackageLimits>`       | Package limits for drawings opened later; dropping the prop restores the defaults.                                                                                        |
| `events`        | `ViewerCallbacks`                   | The event callback map, keyed by event name. Return `false` from `file-command` to cancel it.                                                                             |

| Callback slot       | Called with                                                      |
| ------------------- | ---------------------------------------------------------------- |
| `onReady`           | The instance, once mounted (before `createVisioViewer` returns). |
| `onLoad`            | The loaded `VisioDocument`.                                      |
| `onError`           | An `Error`.                                                      |
| `onDirtyChange`     | `true` or `false`, once per transition.                          |
| `onModeChange`      | `'edit'` or `'view'`.                                            |
| `onPageChange`      | The page index.                                                  |
| `onZoomChange`      | The zoom.                                                        |
| `onSelectionChange` | The selected shapes.                                             |

## Events

Every event reaches the `events` map, the slot above and any `on(name, listener)` listener, in that
order. Return `false` from `events['file-command']` to cancel a File command.

| Event                  | Payload                                                                                                                           |
| ---------------------- | --------------------------------------------------------------------------------------------------------------------------------- |
| `document-load`        | The loaded `VisioDocument`.                                                                                                       |
| `document-change`      | `{ document, dirty, kind }`, `kind` being `edit`, `undo`, `redo`, `remote` or `save`.                                             |
| `document-error`       | An `Error`, its message in the viewer's language.                                                                                 |
| `dirty-change`         | `true` when unsaved changes appear, `false` once saved (or undone back to the saved point). Once per transition.                  |
| `mode-change`          | `'edit'` or `'view'`: the drawing became editable or read-only (permission, a `viewer` role, a read-only file, a legacy drawing). |
| `page-change`          | The new page index.                                                                                                               |
| `zoom-change`          | The new zoom, once per zoom gesture.                                                                                              |
| `shape-select`         | The primary selected shape, or `null`.                                                                                            |
| `selection-change`     | Every selected shape, in order.                                                                                                   |
| `office-ribbon-add-in` | A command of one of your `ribbonAddIns` tabs was chosen.                                                                          |
| `collaboration-change` | Sharing started, stopped, or its status, sync or people changed.                                                                  |
| `live-status`          | What AutoSave does with a drawing whose storage offers live changes.                                                              |
| `file-command`         | New, Open, Save or Share is about to run; cancelable through `events`.                                                            |

## Controller

The instance has every handle member, which throws (or rejects) once destroyed:

| Member                                         | What it does                                                                                                                                           |
| ---------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `element`                                      | The `<visio-viewer>` element (element-only members such as `googleFonts`, `collaborationState`, `reconnectCollaboration()` and `stopCollaboration()`). |
| `controller`                                   | The state controller: `state`, `subscribe(listener)`, `markClean()`, `commitTextEdit()`.                                                               |
| `load(source, fileName?)`                      | Opens a `File`, `Blob`, `Uint8Array` or `ArrayBuffer`.                                                                                                 |
| `createBlankDrawing(options?)`                 | Starts a blank drawing.                                                                                                                                |
| `openCloudFile(file)`                          | Opens a file from a `CloudFileProvider`, as File > Open does.                                                                                          |
| `applyEdits(edits)`                            | Core-validated edits, one undo step.                                                                                                                   |
| `replacePlainText(pageId, shapeId, text)`      | Replaces a shape's plain text.                                                                                                                         |
| `selectShapes(shapes)`                         | Selects shapes by page-scoped identity.                                                                                                                |
| `selectAll()`                                  | Selects every shape on the page.                                                                                                                       |
| `clearSelection()`                             | Clears the selection.                                                                                                                                  |
| `duplicateSelection()`                         | Duplicates the selection.                                                                                                                              |
| `copySelection()`                              | Copies the selection (needs a user gesture).                                                                                                           |
| `cutSelection()`                               | Cuts the selection (needs a user gesture).                                                                                                             |
| `pasteSelection()`                             | Pastes shapes (needs a user gesture).                                                                                                                  |
| `undo()`                                       | Undoes one step.                                                                                                                                       |
| `redo()`                                       | Redoes one step.                                                                                                                                       |
| `cancelEdit()`                                 | Cancels a running edit.                                                                                                                                |
| `exportVsdx()`                                 | Returns `{ bytes, dirty, diagnostics }`; never changes `dirty`.                                                                                        |
| `saveDrawing()`                                | Like `exportVsdx()`, also writing pending VBA project edits.                                                                                           |
| `fit()`                                        | Fits the page to the window.                                                                                                                           |
| `setLayerVisibility(pageId, layerId, visible)` | Shows or hides a layer in this view only.                                                                                                              |
| `resetLayerVisibility(pageId?)`                | Restores the saved layer visibility.                                                                                                                   |
| `exportSvg(options?)`                          | Static SVG of the current page.                                                                                                                        |
| `createPrintSnapshot(options?)`                | Frozen, print-ready pages.                                                                                                                             |

and these of its own:

| Member                                                               | What it does                                                                      |
| -------------------------------------------------------------------- | --------------------------------------------------------------------------------- |
| `getState()`                                                         | The controller's state, `null` once destroyed.                                    |
| `subscribe(listener)`                                                | Calls `listener` now and on every state change; returns the unsubscribe function. |
| `on(event, listener)`                                                | Listens to one event; returns the unsubscribe function.                           |
| `update(patch)`                                                      | Changes properties and callbacks; omitted ones keep their value.                  |
| `setTheme(theme, colors?)`                                           | Sets `theme` and, when given, `themeColors`.                                      |
| `setLocale(locale)`, `setEditable(canEdit)`, `setReadOnly(readOnly)` | Shorthands for `update`.                                                          |
| `destroyed`                                                          | Whether `destroy()` ran.                                                          |
| `destroy()`                                                          | Unmounts the viewer and drops every listener; safe to call twice.                 |

## Building blocks

`createViewerBuildingBlocks(options)` returns the controller, `toolbarProps`, `state`, `loading`,
`error`, `mode`, `update(options)`, `subscribe(listener)`, `markClean()`, `commitTextEdit()` and
mount functions that each return their disposer: `mountCanvas(host)`, `mountToolbar(host, include?)`,
`mountPageNavigation(select)`, `mountInspector(host)` and `mountShapes(host)`. `destroy()` disposes
whatever is still mounted.

```ts
const blocks = createViewerBuildingBlocks({ content: bytes, canEdit: true, onDirtyChange });
const disposeCanvas = blocks.mountCanvas(canvasHost);
blocks.mountToolbar(toolbarHost, ['history', 'zoom']);
const paste = blocks.toolbarProps.actions.paste; // { available, reason?, needsHostUi }
```

`toolbarProps` carries the page list, zoom, selection, search, the localized `labels`, the
`can...` flags, every action callback and `actions`, each action's availability with a failure
code (`not-ready`, `read-only`, `no-selection` and so on; see
[action availability](/building-blocks#action-availability)). The blocks are read-only until you
pass `canEdit: true`. `onDirtyChange` and `onModeChange` fire once per transition, and
`markClean()` acknowledges a save.

## Cleanup

Call `destroy()` on the viewer and on the building blocks when the host goes away; both are
idempotent. Each mount function's disposer removes only its own piece.

## Collaboration

Set the `collaboration` option (or `update({ collaboration })`) to share the open drawing in a room; `null` leaves it. Sharing state arrives as the
`collaboration-change` event, and the handle's `element` has `collaborationState`,
`reconnectCollaboration()` and `stopCollaboration()`. See [collaboration](/collaboration).

## Theming

`theme` picks light or dark for this viewer alone and `themeColors` overrides its `--vv-*`
colours; neither reloads the drawing nor changes its colours. Without them the viewer follows the
shared `--office-*` tokens of the page (and `data-office-theme` on the document root). See
[theming](/theming).

## Collaboration, defaults and the assistant

`visio-vanilla-viewer` exports `createVisioCollaboration()` and `createVisioAssistant(options?)`. Each returns a controller: `follow(target)` takes a `createVisioViewer` result or a `<visio-viewer>` element, `subscribe` and `getSnapshot` read the state, and `release` stops following. There is no defaults provider here: set `theme`, `themeColors` and `locale` on each viewer. The assistant makes no network request and the package ships no chat panel.

```js
import { createVisioCollaboration, createVisioViewer } from 'visio-vanilla-viewer';

const viewer = createVisioViewer(document.querySelector('#diagram'));
const sharing = createVisioCollaboration();
sharing.follow(viewer);
sharing.subscribe(() => console.log(sharing.getSnapshot().status));
sharing.join({ roomId: 'plan' });
```

Read the rules and the limits in the [collaboration, defaults and the assistant](/host-features).

See also: the [binding contract](/bindings), the [viewer API](/api), the
[building blocks](/building-blocks). [Try the Vanilla JavaScript demo](/demo/){target="_self"}.
