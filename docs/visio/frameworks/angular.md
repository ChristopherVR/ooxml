# Angular

`visio-angular-viewer` gives you the shared `<visio-viewer>` as two standalone Angular components
with the same inputs, outputs, read-only `state` signal and handle members on the instance:

- `VisioViewerComponent` (selector `visio-viewer-host`) uses decorators: `@Input()` fields you may
  also assign in code, `EventEmitter` outputs you can `pipe()` with RxJS, and `ngOnChanges`.
- `VisioViewerSignalsComponent` (selector `visio-viewer-signals`) is written with signals: signal
  `input()`s (read one in code by calling it, `viewer.zoom()`; code cannot assign it) and
  `output()`s (`subscribe`, or `outputToObservable` for RxJS). One `effect()` forwards input changes.

Template bindings (`[zoom]`, `(dirtyChange)`) and `ComponentRef.setInput` work the same on both, so
you can switch by changing the import and the selector.

## Install

```bash
npm install visio-angular-viewer @angular/core
```

## Usage

```ts
import { Component, signal, viewChild } from '@angular/core';
import { VisioViewerComponent, type VisioViewerMode } from 'visio-angular-viewer';

@Component({
	selector: 'app-diagram',
	imports: [VisioViewerComponent],
	template: `
		<input type="file" accept=".vsdx,.vsd" (change)="open($event)" />
		<span>Page {{ (viewer().state()?.pageIndex ?? 0) + 1 }}</span>
		<visio-viewer-host
			theme="auto"
			(dirtyChange)="dirty.set($event)"
			(modeChange)="mode.set($event)"
			(documentError)="onError($event)"
		/>
	`,
	styles: ['visio-viewer-host { display: block; height: 600px }'],
})
export class Diagram {
	readonly viewer = viewChild.required(VisioViewerComponent);
	readonly dirty = signal(false);
	readonly mode = signal<VisioViewerMode>('view');
	async open(event: Event) {
		const file = (event.target as HTMLInputElement).files?.[0];
		if (file) await this.viewer().load(file);
	}
	onError(error: Error) {
		console.error(error);
	}
}
```

The selector is `visio-viewer-host` (`visio-viewer-signals` for the signals component); give it
`display: block` and a height. With signals, `viewChild.required(VisioViewerSignalsComponent)` and
the same template work unchanged.

## Inputs

| Input           | Type                                | What it does                                                                                                                                                              |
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

## Outputs

Each output fires after the matching `events` callback. `fileCommand` only reports a File command:
to cancel one, return `false` from the `events['file-command']` callback.

| Output                | Payload                                                                                                                           |
| --------------------- | --------------------------------------------------------------------------------------------------------------------------------- |
| `documentLoad`        | The loaded `VisioDocument`.                                                                                                       |
| `documentChange`      | `{ document, dirty, kind }`, `kind` being `edit`, `undo`, `redo`, `remote` or `save`.                                             |
| `documentError`       | An `Error`, its message in the viewer's language.                                                                                 |
| `dirtyChange`         | `true` when unsaved changes appear, `false` once saved (or undone back to the saved point). Once per transition.                  |
| `modeChange`          | `'edit'` or `'view'`: the drawing became editable or read-only (permission, a `viewer` role, a read-only file, a legacy drawing). |
| `pageChange`          | The new page index.                                                                                                               |
| `zoomChange`          | The new zoom, once per zoom gesture.                                                                                              |
| `shapeSelect`         | The primary selected shape, or `null`.                                                                                            |
| `selectionChange`     | Every selected shape, in order.                                                                                                   |
| `ribbonAddIn`         | A command of one of your `ribbonAddIns` tabs was chosen.                                                                          |
| `collaborationChange` | Sharing started, stopped, or its status, sync or people changed.                                                                  |
| `liveStatus`          | What AutoSave does with a drawing whose storage offers live changes.                                                              |
| `fileCommand`         | New, Open, Save or Share is about to run; cancelable through `events`.                                                            |

## Lifecycle callbacks

The outputs above are the standard lifecycle callbacks every OOXML viewer binding offers
(`documentLoad`, `documentError`, `dirtyChange`, `modeChange`, `zoomChange`, `selectionChange`),
each emitted once per event. `(ready)` adds the last one: it emits the handle once the view has
initialised and the members work. The handle is Visio's (and Word's) `onReady` argument; Excel
passes its editor element and Teams the `teams-ready` detail.

```html
<visio-viewer-host (ready)="$event.fit()" (dirtyChange)="dirty.set($event)" />
```

## Imperative handle

The handle members are on the component instance (`viewChild(VisioViewerComponent)`, or the
signals component), and `viewer.handle` is the same handle as one object. They throw (or reject)
before `ngAfterViewInit` and after `ngOnDestroy`.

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

`viewer.state` is a read-only signal of the controller's state (page, zoom, selection, search,
edit and undo state), `null` until the view initialises and again after destroy.

```ts
readonly canUndo = computed(() => this.viewer().state()?.edit.canUndo ?? false);
```

## Building blocks

Provide `ViewerBuildingBlocks` on the editor host and use `DiagramCanvasComponent`,
`ToolbarComponent`, `PageNavigationComponent`, `InspectorComponent` and `ShapesPaneComponent`, or
wrap them in `<visio-building-blocks>` (`ViewerBuildingBlocksComponent`, with `content`, `canEdit`,
`locale` and `onOpen...` inputs and `documentChange`, `dirtyChange`, `modeChange` and
`documentError` outputs). `createViewerBuildingBlocks(() => ({ content: bytes(), canEdit: allowed() }))`
connects signals in an injection context. The service exposes `state`, `toolbarProps`, `loading`,
`error` and `mode` signals.

`toolbarProps` carries the page list, zoom, selection, search, the localized `labels`, the
`can...` flags, every action callback and `actions`, each action's availability with a failure
code (`not-ready`, `read-only`, `no-selection` and so on; see
[action availability](/building-blocks#action-availability)). The blocks are read-only until you
pass `canEdit: true`. `onDirtyChange` and `onModeChange` fire once per transition, and
`markClean()` acknowledges a save.

## Cleanup

`ngOnDestroy` destroys the viewer and resets `state` to `null`. The building-block service is
destroyed with the injector that provides it, so provide it per editor host.

## Collaboration

Set the `collaboration` input to share the open drawing in a room; `null` leaves it. Sharing state arrives as the
`collaboration-change` event, and the handle's `element` has `collaborationState`,
`reconnectCollaboration()` and `stopCollaboration()`. See [collaboration](/collaboration).

## Theming

`theme` picks light or dark for this viewer alone and `themeColors` overrides its `--vv-*`
colours; neither reloads the drawing nor changes its colours. Without them the viewer follows the
shared `--office-*` tokens of the page (and `data-office-theme` on the document root). See
[theming](/theming).

## Collaboration, defaults and the assistant

`visio-angular-viewer` exports `injectVisioCollaboration(viewer)`, `injectVisioAssistant(viewer, options)`, `provideOfficeDefaults(source)` and `injectOfficeDefaults()`. Call the inject functions in an injection context, such as a field initialiser. They take a function that returns the viewer (for example a `viewChild` signal) and return a `state` signal with the commands. The assistant makes no network request and the package ships no chat panel.

```ts
import { Component, viewChild } from '@angular/core';
import { VisioViewerComponent, injectVisioCollaboration } from 'visio-angular-viewer';

@Component({
	selector: 'app-sharing',
	imports: [VisioViewerComponent],
	template: `
		<button (click)="sharing.join({ roomId: 'plan' })">Share ({{ sharing.state().status }})</button>
		<visio-viewer-host style="display: block; height: 600px" />
	`,
})
export class SharingComponent {
	readonly viewer = viewChild.required(VisioViewerComponent);
	readonly sharing = injectVisioCollaboration(this.viewer);
}
```

Read the rules and the limits in the [collaboration, defaults and the assistant](/host-features).

See also: the [binding contract](/bindings), the [viewer API](/api), the
[building blocks](/building-blocks). [Try the Angular demo](/demo-angular/){target="_self"}.
