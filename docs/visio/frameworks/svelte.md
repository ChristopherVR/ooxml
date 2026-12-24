# Svelte 5

`visio-svelte-viewer` gives you the shared `<visio-viewer>` as a native Svelte 5 component with
props, exported methods and a state store.

## Install

```bash
npm install visio-svelte-viewer svelte
```

## Usage

```svelte
<script lang="ts">
	import VisioViewer from 'visio-svelte-viewer';
	let viewer = $state<VisioViewer>();
	let dirty = $state(false);
	let page = $state(1);
	// The state store; the effect's return value unsubscribes.
	$effect(() => viewer?.getState().subscribe((state) => (page = (state?.pageIndex ?? 0) + 1)));

	async function open(event: Event) {
		const file = (event.currentTarget as HTMLInputElement).files?.[0];
		if (file) await viewer?.load(file);
	}
</script>

<input type="file" accept=".vsdx,.vsd" onchange={open} />
<span>Page {page}{dirty ? ' (unsaved)' : ''}</span>
<VisioViewer
	bind:this={viewer}
	theme="auto"
	style="height: 600px"
	events={{
		'dirty-change': (value) => (dirty = value),
		'mode-change': (mode) => console.log('now', mode),
		'document-error': console.error,
	}}
/>
```

`class`, `style` and `aria-label` go to the host, which needs a height. Use `$state.raw` for large
immutable documents.

## Props

| Prop            | Type                                | What it does                                                                                                                                                              |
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
| `class`         | `string`                            | Class of the host element.                                                                                                                                                |
| `style`         | `string`                            | Style of the host element; it needs a height.                                                                                                                             |
| `aria-label`    | `string`                            | Accessible name of the host.                                                                                                                                              |

## Events

Events arrive through the `events` prop, keyed by event name. Return `false` from
`file-command` to cancel the command.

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

## Lifecycle callbacks

The standard lifecycle callbacks every OOXML viewer binding offers under the same names (Word,
Excel, PowerPoint and Visio). Each is called once per event, after the matching `events` callback,
and is never forwarded to the element.

| Callback            | Called with                                              |
| ------------------- | -------------------------------------------------------- |
| `onReady`           | The handle, once per mount, as soon as its members work. |
| `onLoad`            | The loaded `VisioDocument` (`document-load`).            |
| `onError`           | An `Error` (`document-error`).                           |
| `onDirtyChange`     | `true` or `false` (`dirty-change`).                      |
| `onModeChange`      | `'edit'` or `'view'` (`mode-change`).                    |
| `onZoomChange`      | The new zoom (`zoom-change`).                            |
| `onSelectionChange` | Every selected shape (`selection-change`).               |

```svelte
<VisioViewer onReady={(handle) => handle.fit()} onDirtyChange={(value) => (dirty = value)} />
```

## Imperative handle

`bind:this` gives the component, which exports every method of the handle below plus
`getHandle()` (the complete `ViewerHandle`, including `element` and `controller`) and
`getState()`. Calls throw (or reject) before mount and after unmount.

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

## Reactive state

With runes, `useVisioViewerState(() => viewer)` from `visio-svelte-viewer/runes` returns an object
whose `current` is the controller's state (page, zoom, selection, search, edit and undo state),
`null` until the viewer mounts and after it unmounts. Call it during component initialisation; it
follows the bound viewer. It is a subpath of its own because only the Svelte compiler can run it
(the `svelte` export condition).

```svelte
<script lang="ts">
	import { VisioViewer } from 'visio-svelte-viewer';
	import { useVisioViewerState } from 'visio-svelte-viewer/runes';
	let viewer = $state<ReturnType<typeof VisioViewer>>();
	const viewerState = useVisioViewerState(() => viewer);
</script>

<VisioViewer bind:this={viewer} />
<p>Page {(viewerState.current?.pageIndex ?? 0) + 1}</p>
```

Do not name the result `state`: Svelte would read `$state` as that store rather than the rune.
`viewer.getState()` still returns the same state as a readable store (`$store` in markup, `get()`
in code); it is `null` before mount and after unmount, and subscribers made before mount still see
updates.

## Building blocks

`createViewerBuildingBlocks(options)` (call it during component initialisation; pass a value or a
readable store) returns the controller, the stores `state`, `toolbarProps`, `loading`, `error`,
`mode` and `shapesProps`, plus `canvasProps`, `inspectorProps`, `markClean()`, `commitTextEdit()`
and `update(options)`. The components are `DiagramCanvas`, `Toolbar`, `PageNavigation`,
`Inspector` and `ShapesPane`.

`toolbarProps` carries the page list, zoom, selection, search, the localized `labels`, the
`can...` flags, every action callback and `actions`, each action's availability with a failure
code (`not-ready`, `read-only`, `no-selection` and so on; see
[action availability](/building-blocks#action-availability)). The blocks are read-only until you
pass `canEdit: true`. `onDirtyChange` and `onModeChange` fire once per transition, and
`markClean()` acknowledges a save.

## Cleanup

Unmounting destroys the viewer and sets the state store to `null`; the building blocks destroy
their controller in `onDestroy`.

## Collaboration

Set the `collaboration` prop to share the open drawing in a room; `null` leaves it. Sharing state arrives as the
`collaboration-change` event, and the handle's `element` has `collaborationState`,
`reconnectCollaboration()` and `stopCollaboration()`. See [collaboration](/collaboration).

## Theming

`theme` picks light or dark for this viewer alone and `themeColors` overrides its `--vv-*`
colours; neither reloads the drawing nor changes its colours. Without them the viewer follows the
shared `--office-*` tokens of the page (and `data-office-theme` on the document root). See
[theming](/theming).

## Collaboration, defaults and the assistant

The main entry exports `setOfficeDefaults(source)` and `getOfficeDefaults()`. The `visio-svelte-viewer/runes` entry exports `useVisioCollaboration(viewer)` and `useVisioAssistant(viewer, options)`. Pass a getter for the bound component, for example `() => viewer`. The hooks return a reactive `state` with the commands. The assistant makes no network request and the package ships no chat panel.

```svelte
<script lang="ts">
	import VisioViewer from 'visio-svelte-viewer';
	import { useVisioCollaboration } from 'visio-svelte-viewer/runes';

	let viewer = $state<VisioViewer>();
	const sharing = useVisioCollaboration(() => viewer);
</script>

<button onclick={() => sharing.join({ roomId: 'plan' })}>Share ({sharing.state.status})</button>
<VisioViewer bind:this={viewer} style="height: 600px" />
```

Read the rules and the limits in the [collaboration, defaults and the assistant](/host-features).

See also: the [binding contract](/bindings), the [viewer API](/api), the
[building blocks](/building-blocks). [Try the Svelte 5 demo](/demo-svelte/){target="_self"}.
