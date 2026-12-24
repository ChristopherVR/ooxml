# React

`visio-react-viewer` gives you the shared `<visio-viewer>` as a native React component with an
imperative handle, hooks and a building-block hook for your own UI.

## Install

```bash
npm install visio-react-viewer react
```

React 18 or later. The package bundles the element, its workers and styles; there is no
stylesheet to import.

## Usage

```tsx
import { useRef, useState } from 'react';
import { VisioViewer, useVisioViewerState, type ViewerHandle } from 'visio-react-viewer';

export function Diagram() {
	const viewer = useRef<ViewerHandle>(null);
	const state = useVisioViewerState(viewer);
	const [dirty, setDirty] = useState(false);
	return (
		<>
			<input
				type="file"
				accept=".vsdx,.vsd"
				onChange={(event) => {
					const file = event.currentTarget.files?.[0];
					if (file) void viewer.current?.load(file);
				}}
			/>
			<span>
				Page {(state?.pageIndex ?? 0) + 1}
				{dirty ? ' (unsaved)' : ''}
			</span>
			<VisioViewer
				ref={viewer}
				theme="auto"
				style={{ height: 600 }}
				events={{
					'dirty-change': setDirty,
					'mode-change': (mode) => console.log('now', mode),
					'document-error': console.error,
				}}
			/>
		</>
	);
}
```

`<VisioViewer>` is a `forwardRef` component. Give it a height through `className` or `style`;
`aria-label` goes to the host too. Omitted props keep the viewer's current state, so an unrelated
re-render never undoes a load or the user's zoom.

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
| `className`     | `string`                            | Class of the host element.                                                                                                                                                |
| `style`         | `CSSProperties`                     | Style of the host element; it needs a height.                                                                                                                             |
| `aria-label`    | `string`                            | Accessible name of the host.                                                                                                                                              |

## Events

Events arrive through the `events` prop, keyed by event name. Return `false` from
`file-command` to cancel the command and handle it yourself.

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

```tsx
<VisioViewer
	ref={viewer}
	onReady={(handle) => handle.fit()}
	onDirtyChange={setDirty}
	onModeChange={setMode}
/>
```

## Imperative handle

The `ref` receives the `ViewerHandle`. Every member throws (or rejects) before the viewer mounts
and after it unmounts.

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

`useVisioViewerState(ref)` returns the controller's state (page, zoom, selection, search, edit and
undo state, `canEdit`, loading and error) through `useSyncExternalStore`. It is `null` until the
viewer mounts, follows a remount and returns `null` on the server.

```tsx
const state = useVisioViewerState(viewer);
const canUndo = state?.edit.canUndo ?? false;
```

## Building blocks

`useViewerBuildingBlocks(options)` returns `canvasProps`, `toolbarProps`, `inspectorProps`,
`shapesProps`, `loading`, `error`, `mode`, `markClean()` and `commitTextEdit()` for the
`DiagramCanvas`, `Toolbar`, `PageNavigation`, `Inspector` and `ShapesPane` components. Pass
`handle` (a ref) to receive the controller.

```tsx
const blocks = useViewerBuildingBlocks({ content, canEdit, onDirtyChange: setDirty });
<DiagramCanvas {...blocks.canvasProps} />;
<Toolbar {...blocks.toolbarProps} include={['history', 'zoom']} />;
```

`toolbarProps` carries the page list, zoom, selection, search, the localized `labels`, the
`can...` flags, every action callback and `actions`, each action's availability with a failure
code (`not-ready`, `read-only`, `no-selection` and so on; see
[action availability](/building-blocks#action-availability)). The blocks are read-only until you
pass `canEdit: true`. `onDirtyChange` and `onModeChange` fire once per transition, and
`markClean()` acknowledges a save.

## Cleanup

Unmounting the component destroys the viewer, its workers and listeners; the handle then throws.
A retained `controller` or `element` is disposed with it. The building-block hook destroys its
controller when the component unmounts (StrictMode's double mount is safe).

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

`visio-react-viewer` exports `useVisioCollaboration(ref)`, `useVisioAssistant(ref, options)`, `OfficeDefaultsProvider`, `useOfficeDefaults()` and `useAssistantBridge(bridge)`. The hooks take the viewer's ref (not `ref.current`) and return its state with the commands. The assistant makes no network request and the package ships no chat panel.

```tsx
import { useRef } from 'react';
import {
	OfficeDefaultsProvider,
	VisioViewer,
	useVisioCollaboration,
	type ViewerHandle,
} from 'visio-react-viewer';

export function Sharing() {
	const ref = useRef<ViewerHandle>(null);
	const sharing = useVisioCollaboration(ref);
	return (
		<OfficeDefaultsProvider locale="de">
			<button onClick={() => void sharing.join({ roomId: 'plan' })}>
				Share ({sharing.status})
			</button>
			<VisioViewer ref={ref} style={{ height: 600 }} />
		</OfficeDefaultsProvider>
	);
}
```

Read the rules and the limits in the [collaboration, defaults and the assistant](/host-features).

See also: the [binding contract](/bindings), the [viewer API](/api), the
[building blocks](/building-blocks). [Try the React demo](/demo-react/){target="_self"}.
