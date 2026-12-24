# Framework bindings

Six thin native integrations use one browser element and one `mountViewer` implementation. Each is published as its own self-contained package; none parses documents, draws diagrams or owns another renderer.

Each native handle exposes `createBlankDrawing(options?: CreateVsdxOptions)`.
The shared controller creates and accepts the new source through its existing
load lifecycle; state hooks and document events update normally. Pointer movement
and marquee selection run inside the same shared web component for all bindings.

| Framework | Package                | Export                                                                                                                    |
| --------- | ---------------------- | ------------------------------------------------------------------------------------------------------------------------- |
| Vanilla   | `visio-vanilla-viewer` | `createVisioViewer`, `mountViewer`                                                                                        |
| React     | `visio-react-viewer`   | `VisioViewer`                                                                                                             |
| Vue 3     | `visio-vue-viewer`     | `VisioViewer`                                                                                                             |
| Angular   | `visio-angular-viewer` | `VisioViewerComponent` (`visio-viewer-host`, decorators), `VisioViewerSignalsComponent` (`visio-viewer-signals`, signals) |
| Svelte 5  | `visio-svelte-viewer`  | default `VisioViewer`                                                                                                     |
| Solid     | `visio-solid-viewer`   | `VisioViewer`                                                                                                             |

Import a specific framework package to avoid loading unrelated framework runtimes. The source of the adapters is `packages/bindings` in the repository, and its README lists the checks that guard them.

The wiring is shared. The contract (`VIEWER_CONTRACT`, the property and event keys and the handle members) live in `packages/bindings/src/contract.ts`, and the revision-aware patch forwarding of `mountFrameworkViewer` in `packages/bindings/src/common.ts`. The generic binding machinery (the deferred handle, prop picking, and the React and Vue component factories) is the `ooxml-ui/bindings` kit. `VIEWER_CONTRACT` also declares the reactive `state` (the controller's snapshot and its `subscribe`) and the standard lifecycle slots (`onReady`, `onLoad`, `onError`, `onDirtyChange`, `onModeChange`, `onZoomChange`, `onSelectionChange`). React, Vue and Solid are built from the kit's factories (`createReactBinding`, `defineVueBinding`, `createSolidBinding`); Angular and Svelte run on its `createBindingController`, and Angular installs its handle members from `VIEWER_CONTRACT`. `packages/bindings/tests/contract-parity.test.ts` checks every adapter against the contract: the same properties, every event through the callback map and the native output, and every handle member.

## Shared contract

All adapters accept the same properties:

- `document`: a `VisioDocument` or `null` to clear it
- `limits`: `Partial<VisioPackageLimits>` for subsequently opened drawings. For example, `{ maxInputBytes: 64 * 1024 * 1024 }` raises the compressed input limit from 32 MiB to 64 MiB. Omitted fields keep their parser defaults. Editing and rendering still have separate limits. Set `<visio-viewer>.limits` when using the element directly.
- `pageIndex`: zero-based page index
- `zoom`: scale, where `1` means 100%
- `showToolbar`: toolbar visibility
- `canEdit`: editing permission. The full viewer defaults to editable; `false` makes it read-only (selection, search, zoom and export keep working). The building blocks default to read-only instead, see [building blocks](building-blocks.md)
- `readOnly`: a restriction of its own. `true` makes the drawing read-only and wins over `canEdit`; `false` or omitted lifts only that restriction
- `locale`: interface language, such as `fr` or `zh-CN`. When omitted, the viewer uses the language chosen in File > Options, then `lang`, the page's language and the browser's
- `ribbonAddIns`: tabs the host adds after Help (see [Ribbon add-in tabs](api.md#ribbon-add-in-tabs))
- `collaboration`: shares the open drawing in a room while set, `null` leaves it (see [collaboration](collaboration.md))
- `storage` and `customization`: host-owned save and open, and the shared customization object (see [Customization](api.md#customization) and [Host-owned storage](api.md#host-owned-storage-and-file-commands))
- `fileProviders`: cloud places for File > Open, such as OneDrive (see [OneDrive](onedrive.md))
- `fonts`: font files the host supplies, drawn, printed and embedded in PDF; a new array of the same files is not forwarded again (see [Viewer API](api.md#properties-and-events))
- `theme`: `'light'`, `'dark'` or `'auto'` (default). Scopes the shared Office theme to this viewer; removing the prop returns to `auto` (see [theming](theming.md#the-theme-and-themecolors-properties))
- `themeColors`: `--vv-*` colour overrides as an object (`{ accent: '#0f6cbd' }`); removing the prop clears them
- `events`: typed callback map using literal event names

The event map currently contains `document-load`, `document-change`, `document-error`, `dirty-change`, `mode-change`, `page-change`, `zoom-change`, `shape-select`, `selection-change`, `office-ribbon-add-in`, `collaboration-change`, `live-status` and `file-command`. It is derived from the canonical contract. All adapters pass every event; none parse documents or own another renderer.

Property updates are partial. Native framework snapshots are diffed so unrelated rerenders do not undo an imperative load or a user-changed viewport. Omitted or `undefined` properties preserve current viewer state, except that removing the `limits` prop in a framework binding (or setting it to `undefined` in a vanilla update) restores the default package limits. `null` explicitly clears the document. Removing the `events` prop clears callback-map handlers. Supply a new document object for an external replacement; in-place mutation is not a supported reactivity mechanism. Page and zoom interactions may update internal viewer state; the props request changes when their framework updates them.

`document-change` carries `{ document, dirty, kind }` where kind is `edit`, `undo`, `redo`, `remote` (a collaborator's change) or `save` (after `markClean()`). `dirty-change` (a boolean) fires only when the drawing turns dirty or clean again (an edit after a save, `markClean()`, an undo back to the saved point), not on every edit. `mode-change` (`'edit'` or `'view'`) fires when the drawing becomes editable or read-only: `canEdit`, `readOnly`, `customization.capabilities.edit`, a collaboration `viewer` role, a read-only cloud file, or opening a drawing without an editable source (legacy `.vsd`). The imperative `ViewerHandle` exposes `element`, `controller`, `load(bytesOrBlob)` and `fit()`. Editing methods include `applyEdits(edits)`, `replacePlainText(pageId, shapeId, text)`, `duplicateSelection()`, `copySelection()`, `cutSelection()`, `pasteSelection()`, `undo()`, `redo()`, `cancelEdit()` and `exportVsdx()`. After the host has saved the exported bytes it calls `controller.markClean()`. Collaboration is driven through the property; `element.collaborationState`, `element.reconnectCollaboration()` and `element.stopCollaboration()` are on the handle's `element`. Clipboard preparation state is available at `controller.state.clipboard` through each native reactive subscription; clipboard methods require a browser user gesture and support the bounded viewer shape format. They forward to the same source-backed worker-isolated implementation. `ViewerEditState` and `VsdxExportResult` are shared exported types; state is available at `controller.state.edit`. Angular exposes the native `documentChange` output; every adapter supports the `document-change` callback map. Read access and operations through a framework handle fail clearly before mounting or after unmounting. A retained controller or element is also disposed when the owner unmounts. Vanilla returns the full shared binding with `update()` and idempotent `destroy()`.

The editor itself mounts on the client. Separate Node tests verify all six entry points import without browser globals; React, Vue, Svelte and Solid also render empty native hosts on the server. React and Vue have tests hydrating their actual server markup before mounting the shared element. Angular server rendering and Solid/Svelte hydration remain unverified, as does cross-document mounting. These checks use the installed versions and do not imply full SSR-framework integration coverage.

## Native usage

React uses a forwarded ref and ordinary props:

```tsx
const ref = useRef<ViewerHandle>(null);
<VisioViewer ref={ref} document={diagram} events={{ 'document-error': reportError }} />;
```

Vue exposes the same handle on its component ref and also emits the native kebab-case events:

```vue
<VisioViewer ref="viewer" :document="diagram" @document-error="reportError" />
```

Angular exposes native inputs and outputs. Add the standalone component to the application's imports:

```html
<visio-viewer-host [document]="diagram" (documentError)="reportError($event)" />
```

Angular outputs are `documentLoad`, `documentChange`, `documentError`, `dirtyChange`, `modeChange`, `pageChange`, `zoomChange`, `shapeSelect`, `selectionChange`, `ribbonAddIn`, `collaborationChange`, `liveStatus` and `fileCommand`. `fileCommand` only reports the command; to cancel one, an Angular host returns `false` from the `events['file-command']` callback. The complete `events` callback map is also accepted as an input. Vue and Angular invoke the callback-map handler and then emit their native output; use either API unless both notifications are intended.

For large immutable document models, use Vue `shallowRef`/`markRaw` and Svelte `$state.raw` rather than deeply proxying a newly constructed options object on every update. Rewrapping a document in a new reactive proxy changes its identity and requests an external replacement. In-place mutation is not supported.

Svelte uses native callback props through `events`. Its component exports `load`, `fit`, and `getHandle` so the complete typed handle is accessible without exposing private DOM:

```svelte
<VisioViewer bind:this={viewer} document={diagram}
  events={{ 'document-error': reportError }} />
```

Solid supplies a ref callback with the handle on mount and `undefined` on unmount or ref replacement:

```tsx
<VisioViewer
	document={diagram()}
	viewerRef={setViewer}
	events={{ 'document-error': reportError }}
/>
```

Vanilla offers a controller object. `createVisioViewer` returns every handle member plus `getState()`, `subscribe(listener)`, `on(event, listener)` (each returns its unsubscribe function), `update(patch)`, `setTheme`, `setLocale`, `setEditable`, `setReadOnly`, `destroyed` and an idempotent `destroy()`, and takes the named callback slots `onReady`, `onLoad`, `onError`, `onDirtyChange`, `onModeChange`, `onPageChange`, `onZoomChange` and `onSelectionChange` next to the properties:

```ts
const viewer = createVisioViewer(host, {
	document: diagram,
	theme: 'dark',
	onDirtyChange: (dirty) => setSaveEnabled(dirty),
	onError: reportError,
});
const off = viewer.on('page-change', (index) => console.log(index));
viewer.setReadOnly(true);
// Later:
off();
viewer.destroy();
```

`mountViewer` (the lower-level shared binding with `update()` and `destroy()`) is still exported.

## Reactive viewer state

Every binding exposes the controller's state (page, zoom, selection, search, edit and undo state, `canEdit`, loading and error) through its own reactivity, built on the contract's `state` (the controller's `subscribe`) through the `ooxml-ui/bindings` state store each handle carries. It is `null` before the viewer mounts and after it unmounts, and follows a remount.

| Framework | Accessor                                                                                                        |
| --------- | --------------------------------------------------------------------------------------------------------------- |
| React     | `useVisioViewerState(ref)`, through `useSyncExternalStore`                                                      |
| Vue       | `useVisioViewerState(templateRef)`, a read-only `shallowRef`                                                    |
| Angular   | `viewer.state`, a read-only signal on the component (`viewer.state()?.zoom`)                                    |
| Svelte    | `useVisioViewerState(() => viewer)` from `/runes` (runes, `.current`), or `viewer.getState()`, a readable store |
| Solid     | `createVisioViewerState(handle)`, an accessor for a handle accessor (for example a signal set by `viewerRef`)   |
| Vanilla   | `viewer.getState()` and `viewer.subscribe(listener)`                                                            |

## Lifecycle callbacks

Every binding offers the standard lifecycle callbacks under the names the Word, Excel and PowerPoint bindings use. Each is called once per event, after the matching `events` callback, and is never forwarded to the element.

| Slot                | Event              | React, Svelte, Solid, vanilla | Vue                 | Angular             |
| ------------------- | ------------------ | ----------------------------- | ------------------- | ------------------- |
| `onReady`           | mounted (handle)   | `onReady` prop                | `@ready`            | `(ready)`           |
| `onLoad`            | `document-load`    | `onLoad` prop                 | `@document-load`    | `(documentLoad)`    |
| `onError`           | `document-error`   | `onError` prop                | `@document-error`   | `(documentError)`   |
| `onDirtyChange`     | `dirty-change`     | `onDirtyChange` prop          | `@dirty-change`     | `(dirtyChange)`     |
| `onModeChange`      | `mode-change`      | `onModeChange` prop           | `@mode-change`      | `(modeChange)`      |
| `onZoomChange`      | `zoom-change`      | `onZoomChange` prop           | `@zoom-change`      | `(zoomChange)`      |
| `onSelectionChange` | `selection-change` | `onSelectionChange` prop      | `@selection-change` | `(selectionChange)` |

Vue already maps `onDirtyChange` to `@dirty-change` and Angular's outputs are the events, so those two add only `ready`. Angular ships two components with the same template API: `VisioViewerComponent` keeps `@Input()` fields, `EventEmitter` outputs and `ngOnChanges`, and `VisioViewerSignalsComponent` uses signal `input()`s and `output()`s.

`onReady` receives the binding's handle here, once per mount, as in Word. The argument is not the same in every product: Excel's `onReady` passes the editor element, and Teams' passes the `teams-ready` detail, `{ user }`. Code shared across products should not assume one shape.

Style hooks are native to each framework: React `className`/`style`, Vue inherited attributes, Angular host attributes, Svelte `class`/`style`, and Solid `class`/`style`. The application must give the host a usable height. Shared viewer styling and accessibility live in the custom element.

## Collaboration, defaults and the assistant

Every framework package exports the same features beside its viewer. The names differ by framework. The full guide is in the [collaboration, defaults and the assistant](/host-features).

| Framework | Collaboration                                 | Assistant                                          | Defaults                                                  |
| --------- | --------------------------------------------- | -------------------------------------------------- | --------------------------------------------------------- |
| React     | `useVisioCollaboration(ref)`                  | `useVisioAssistant(ref, options)`                  | `OfficeDefaultsProvider`, `useOfficeDefaults()`           |
| Vue       | `useVisioCollaboration(viewer)`               | `useVisioAssistant(viewer, options)`               | `OfficeDefaultsProvider`, `provideOfficeDefaults()`       |
| Solid     | `createVisioCollaboration(handle)`            | `createVisioAssistant(handle, options)`            | `OfficeDefaultsProvider`, `useOfficeDefaults()`           |
| Angular   | `injectVisioCollaboration(viewer)`            | `injectVisioAssistant(viewer, options)`            | `provideOfficeDefaults(source)`, `injectOfficeDefaults()` |
| Svelte    | `useVisioCollaboration(viewer)` from `/runes` | `useVisioAssistant(viewer, options)` from `/runes` | `setOfficeDefaults(source)`, `getOfficeDefaults()`        |
| Vanilla   | `createVisioCollaboration()`                  | `createVisioAssistant(options)`                    | none: set the viewer options on each viewer               |

Every package also exports `createAssistantBridge(options?)`, which shares one assistant across several editors, and the types `EditorCollaborationState`, `CollaborationOwner`, `EditorAssistantOptions`, `AssistantState`, `PendingEdit`, `AssistantBridge` and `OfficeDefaults`.
