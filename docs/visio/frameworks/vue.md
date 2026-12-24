# Vue 3

`visio-vue-viewer` gives you the shared `<visio-viewer>` as a native Vue 3 component with props,
emits, an exposed handle and composables.

## Install

```bash
npm install visio-vue-viewer vue
```

## Usage

```vue
<script setup lang="ts">
import { ref, shallowRef } from 'vue';
import { VisioViewer, useVisioViewerState, type ViewerHandle } from 'visio-vue-viewer';

const viewer = shallowRef<ViewerHandle | null>(null);
const state = useVisioViewerState(viewer);
const dirty = ref(false);
async function open(event: Event) {
	const file = (event.target as HTMLInputElement).files?.[0];
	if (file) await viewer.value?.load(file);
}
</script>

<template>
	<input type="file" accept=".vsdx,.vsd" @change="open" />
	<span>Page {{ (state?.pageIndex ?? 0) + 1 }}{{ dirty ? ' (unsaved)' : '' }}</span>
	<VisioViewer
		ref="viewer"
		theme="auto"
		style="height: 600px"
		@dirty-change="dirty = $event"
		@mode-change="(mode) => console.log('now', mode)"
		@document-error="console.error"
	/>
</template>
```

The template ref is the handle (`expose`). Attributes such as `class` and `style` fall through to
the host, which needs a height. For large immutable documents use `shallowRef` or `markRaw`:
rewrapping a document in a new reactive proxy changes its identity and requests a replacement.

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

## Events

Each event is emitted with its kebab-case name (`@dirty-change`), after the matching `events`
callback runs. To cancel a File command, return `false` from `events['file-command']`; the emitted
`file-command` only reports it.

| Emit                    | Payload                                                                                                                           |
| ----------------------- | --------------------------------------------------------------------------------------------------------------------------------- |
| `@document-load`        | The loaded `VisioDocument`.                                                                                                       |
| `@document-change`      | `{ document, dirty, kind }`, `kind` being `edit`, `undo`, `redo`, `remote` or `save`.                                             |
| `@document-error`       | An `Error`, its message in the viewer's language.                                                                                 |
| `@dirty-change`         | `true` when unsaved changes appear, `false` once saved (or undone back to the saved point). Once per transition.                  |
| `@mode-change`          | `'edit'` or `'view'`: the drawing became editable or read-only (permission, a `viewer` role, a read-only file, a legacy drawing). |
| `@page-change`          | The new page index.                                                                                                               |
| `@zoom-change`          | The new zoom, once per zoom gesture.                                                                                              |
| `@shape-select`         | The primary selected shape, or `null`.                                                                                            |
| `@selection-change`     | Every selected shape, in order.                                                                                                   |
| `@office-ribbon-add-in` | A command of one of your `ribbonAddIns` tabs was chosen.                                                                          |
| `@collaboration-change` | Sharing started, stopped, or its status, sync or people changed.                                                                  |
| `@live-status`          | What AutoSave does with a drawing whose storage offers live changes.                                                              |
| `@file-command`         | New, Open, Save or Share is about to run; cancelable through `events`.                                                            |

## Lifecycle callbacks

The standard lifecycle callbacks every OOXML viewer binding offers are Vue listeners here:
`@document-load`, `@document-error`, `@dirty-change`, `@mode-change`, `@zoom-change` and
`@selection-change` above (Vue already maps `onDirtyChange` to `@dirty-change`, so each fires once),
plus `@ready`, emitted once per mount with the handle:

```vue
<VisioViewer ref="viewer" @ready="(handle) => handle.fit()" @dirty-change="dirty = $event" />
```

## Imperative handle

The component ref exposes the `ViewerHandle`. Every member throws (or rejects) before mount and
after unmount.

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

`useVisioViewerState(templateRef)` returns a read-only `shallowRef` of the controller's state (page,
zoom, selection, search, edit and undo state), `null` until the viewer mounts. It follows the ref
when the component remounts and stops with the calling scope.

```ts
const state = useVisioViewerState(viewer);
const zoom = computed(() => Math.round((state.value?.zoom ?? 1) * 100));
```

## Building blocks

`useViewerBuildingBlocks(options)` takes a value, a ref or a getter and returns the controller and
refs: `state`, `toolbarProps`, `loading`, `error`, `mode`, plus `canvasProps`, `inspectorProps`,
`shapesProps`, `markClean()` and `commitTextEdit()`. The components are `DiagramCanvas`, `Toolbar`,
`PageNavigation`, `Inspector` and `ShapesPane`.

```ts
const blocks = useViewerBuildingBlocks(() => ({
	content: bytes.value,
	canEdit: allowed.value,
	onModeChange,
}));
```

`toolbarProps` carries the page list, zoom, selection, search, the localized `labels`, the
`can...` flags, every action callback and `actions`, each action's availability with a failure
code (`not-ready`, `read-only`, `no-selection` and so on; see
[action availability](/building-blocks#action-availability)). The blocks are read-only until you
pass `canEdit: true`. `onDirtyChange` and `onModeChange` fire once per transition, and
`markClean()` acknowledges a save.

## Cleanup

Unmounting the component destroys the viewer; the composables stop with their effect scope
(`onScopeDispose`), and the building blocks destroy their controller.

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

`visio-vue-viewer` exports `useVisioCollaboration(viewer)`, `useVisioAssistant(viewer, options)`, `OfficeDefaultsProvider`, `provideOfficeDefaults(defaults)`, `useOfficeDefaults()` and `useAssistantBridge(bridge)`. The composables take the template ref and return a readonly `state` ref with the commands. The assistant makes no network request and the package ships no chat panel.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { VisioViewer, useVisioCollaboration, type ViewerHandle } from 'visio-vue-viewer';

const viewer = ref<ViewerHandle | null>(null);
const { state, join } = useVisioCollaboration(viewer);
</script>

<template>
	<button @click="join({ roomId: 'plan' })">Share ({{ state.status }})</button>
	<VisioViewer ref="viewer" style="height: 600px" />
</template>
```

Read the rules and the limits in the [collaboration, defaults and the assistant](/host-features).

See also: the [binding contract](/bindings), the [viewer API](/api), the
[building blocks](/building-blocks). [Try the Vue 3 demo](/demo-vue/){target="_self"}.
