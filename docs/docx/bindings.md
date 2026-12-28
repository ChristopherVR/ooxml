# Framework bindings

All bindings mount `<docx-editor>` through the same `mountEditor` function. A property assignment is an external document replacement, not an edit event. `document-change` carries a `DocumentModel` directly; `document-error` carries an `Error`. Both events bubble across the shadow boundary.

All bindings, including `mountEditorSurface`, accept `limits?: DocxLoadLimits`. For example, pass `limits: { maxInputBytes: 100 * 1024 * 1024 }` to allow DOCX packages up to 100 MiB instead of the default 50 MiB. Omitted fields retain their defaults. Updates apply to subsequent loads, including `load(bytes)` and File > Open. Set `<docx-editor>.limits` when using the element directly.

React:

```tsx
import { WordEditor } from 'docx-react-viewer';
<WordEditor documentModel={model} readOnly={false} onDocumentChange={setModel} />;
```

`ref` exposes the [imperative handle](#the-imperative-handle): `element`, `load(bytes)`, `save()`, `download()`, `markClean()`, `openCloudFile()`, `setLiveEnabled()`, `dirty`, and the page, zoom, history and mode members.

Vue:

```vue
<script setup>
import { WordEditor } from 'docx-vue-viewer';
</script>
<template>
	<WordEditor :document-model="model" @document-change="model = $event" />
</template>
```

Angular:

```ts
import { WordEditorComponent } from 'docx-angular-viewer';
// Add WordEditorComponent to your standalone component imports.
```

```html
<word-editor [documentModel]="model" [readOnly]="false" (documentChange)="model = $event" />
```

Svelte 5:

```svelte
<script>
	import WordEditor from 'docx-svelte-viewer';
	let model = $state(initialDocument);
</script>

<WordEditor documentModel={model} ondocumentchange={(next) => (model = next)} />
```

SolidJS:

```tsx
import { createSignal } from 'solid-js';
import { WordEditor } from 'docx-solid-viewer';

function DocumentEditor() {
	const [model, setModel] = createSignal(initialDocument);
	return <WordEditor documentModel={model()} onDocumentChange={setModel} />;
}
```

Solid uses the same `documentModel`, `readOnly`, `locale`, `onDocumentChange`, and
`onDocumentError` options as the shared adapter. Use `editorRef` to obtain the
mounted editor's [handle](#the-imperative-handle). The Solid owner cleans up
the editor and its listeners when the component unmounts.

Custom element:

```ts
import { registerDocxEditor } from 'docx-vanilla-viewer';
registerDocxEditor();
const element = document.createElement('docx-editor');
element.documentModel = model;
document.body.append(element);
```

The vanilla mount adapter is exported from `docx-vanilla-viewer` and returns update, destroy, load, save, and element operations. It avoids feedback resets when a parent returns the emitted model. Supply a new object for external model changes; mutating a model in place is not a supported reactivity mechanism.

Framework packages use their own native lifecycle and ref APIs. No framework template contains a toolbar, page renderer or document command implementation. SSR imports do not register elements; mounting is a client operation. The current browser contract validates the installed versions, not every historical peer version.

Set the optional `locale` prop on any framework editor to localize the ribbon and search controls (`en`, `fr`, `de`, `es`, `zh-CN`, `ja` or `ko`; for example, `locale="de"`). This affects interface text only; it does not translate document content.

## Window chrome and file commands

The editor draws Word-style chrome inside its shadow root: a title bar (quick-access Save,
Undo and Redo, the file name and save state, a "Tell me what you want to do" command search),
the Editing/Viewing mode switch, **Comments** and **Share** at the right end of the ribbon tab
row (as in Word 365), a **File** tab with a backstage (Info with
compatibility notes, New, Open, Save, Save a copy as DOCX, Print), and a status bar (page,
words, compatibility notes, Web/Print Layout and zoom).

Set `element.fileName` to name the open document. File commands are announced first as a
cancelable `file-command` event whose `detail.command` is `new`, `open`, `save`, `saveAs`,
`export`, `exportText`, `exportPdf`, `print` or `share`. Call `preventDefault()` to handle it in your application (for example to save
to your own storage); otherwise the editor uses its browser-only default: a file picker, a
download, or the print dialog. `share` (the Share button) opens the Share dialog every Office editor uses: start a session (session name, your name and an optional server) or join one from an invitation link or session name, then copy the invitation link, see who is in the session and stop sharing, which sets the
`collaboration` property; cancel it to share your own way. Choosing **Viewing** raises `readonly-change`.

```ts
editor.fileName = 'Quarterly report.docx';
editor.addEventListener('file-command', (event) => {
	const { command } = (event as CustomEvent<{ command: string }>).detail;
	if (command === 'save') {
		event.preventDefault();
		void editor.save().then(uploadToMyStorage);
	}
});
```

## Saving, dirty state and UI options

`save()` resolves to a `Blob` of the serialized document (`saveBytes()` returns the raw
`Uint8Array`), `download(fileName?)` saves and starts a browser download, and `dirty` /
`dirty-change` report unsaved edits. `dirty` becomes true on `document-change` and false after
File > Save, `download()`, loading a document or `markClean()`; `save()` alone does not clear it
because only the host knows whether the Blob was persisted. Every adapter exposes
`save`, `download`, `markClean` and `dirty` on its handle and `onDirtyChange` / `onPageChange`
(or the framework's event equivalent).

| Property (attribute)                 | Default | Effect                                                                                                                                                                                                                                                                                                |
| ------------------------------------ | ------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `showThumbnails` (`show-thumbnails`) | `false` | Left rail of page thumbnails. Thumbnails need Print Layout; in Draft view the rail says so instead of listing pages.                                                                                                                                                                                  |
| `readAloud`                          | `null`  | Read Aloud options. `stopOnEdit` (default `false`) also stops playback when the document is edited; replacing, loading or unmounting always stops it.                                                                                                                                                 |
| `showToolbar` (`show-toolbar`)       | `true`  | `show-toolbar="false"` hides the ribbon; the title bar and status bar remain.                                                                                                                                                                                                                         |
| `hiddenActions`                      | `[]`    | Ribbon controls to hide by stable kebab-case id (`RIBBON_ACTION_IDS`, e.g. `'bold'`, `'insert-table'`, `'track-changes'`, `'paste'`, `'word-count'`); empty groups and tabs hide too. A colour button and its dropdown caret hide together. Unknown ids are ignored. Ids do not change with `locale`. |
| `ribbonAddIns`                       | none    | Tabs the host adds after the built-in ones; see [Ribbon add-in tabs](#ribbon-add-in-tabs).                                                                                                                                                                                                            |

**Deprecated:** before ids existed `hiddenActions` took the English control label (`'Bold'`,
`'Insert table'`). Those `LegacyRibbonLabel` strings are still accepted for one more release: they
are mapped to ids and the element dispatches one `document-warning` per assignment. Reading
`hiddenActions` always returns ids. `ribbon-action` events never carried labels (their detail is
keyed by command type), so they are unchanged.

`page-change` (`{ page, pageCount }`) fires from Print Layout only. Pagination comes from this
editor's own layout engine and is an approximation, not Word's pagination; the status bar and
rail tooltips say so.

## Ribbon add-in tabs

A host can add its own ribbon tabs after Word's own, as an Office add-in does.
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

<WordEditor ribbonAddIns={tabs} onRibbonAddIn={({ tab, command }) => track(tab, command)} />;
```

`size: 'small'` commands fill columns of three and `items` makes a drop-down.
Passing an equal descriptor again, as a framework does on every render, keeps
the panels and only replaces the callbacks; leaving the prop out removes the
tabs. A tab cannot take the id of a built-in tab, and its commands never reach
the editor's own command handling. The same descriptor (`RibbonAddInTab`, from
`ooxml-core/ribbon`, re-exported by every framework package) works in the Word,
Excel, PowerPoint and Visio editors. No add-in tab ships with the editor.

## Binding props and events

Every framework adapter forwards the same element props and re-emits the same events, so the
names below mean one thing in every binding. The event names are the element's (`file-command`);
each framework spells them in its own idiom.

| Element prop    | React / Solid / Vanilla | Vue prop        | Angular input   | Svelte prop     |
| --------------- | ----------------------- | --------------- | --------------- | --------------- |
| `fileName`      | `fileName`              | `fileName`      | `fileName`      | `fileName`      |
| `reviewAuthor`  | `reviewAuthor`          | `reviewAuthor`  | `reviewAuthor`  | `reviewAuthor`  |
| `reviewDisplay` | `reviewDisplay`         | `reviewDisplay` | `reviewDisplay` | `reviewDisplay` |
| `themeColors`   | `themeColors`           | `themeColors`   | `themeColors`   | `themeColors`   |

`fileName`, `reviewAuthor` and `themeColors` are forwarded when the prop is set or changes, so a
rename made by File > Open is kept when a re-render passes the old name. The `reviewDisplay` prop also forwards on change. Use `final` to open the document in No Markup, including in read-only previews.

The other props are forwarded under their own names, the same in every binding: `documentModel`, `readOnly`, `locale`, `theme`, `showThumbnails`, `atomicFields`, `highlightEditableControls`, `contentLockAllowsFormatting`, `fieldShading`, `decorations`, `readAloud`, `showToolbar`, `hiddenActions`, `ribbonAddIns`, `collaboration`, `storage`, `fileProviders`, `onlineVideoHosts`, `onlineVideoSearch`, `buildingBlocksStore`, `fieldFileSource`, `documentSigner`, `fonts`, `limits` and `customization`. Their meaning is in [the element API](/api). The full list is `EDITOR_PROP_KEYS` in the shared contract (`viewers/docx/packages/bindings/src/contract.ts`).

| Element event          | React / Solid / Vanilla option      | Vue event              | Angular output        | Svelte callback         |
| ---------------------- | ----------------------------------- | ---------------------- | --------------------- | ----------------------- |
| `document-change`      | `onDocumentChange(model)`           | `document-change`      | `documentChange`      | `ondocumentchange`      |
| `document-error`       | `onDocumentError(error)`            | `document-error`       | `documentError`       | `ondocumenterror`       |
| `page-change`          | `onPageChange(detail)`              | `page-change`          | `pageChange`          | `onpagechange`          |
| `dirty-change`         | `onDirtyChange(dirty)`              | `dirty-change`         | `dirtyChange`         | `ondirtychange`         |
| `office-ribbon-add-in` | `onRibbonAddIn(detail)`             | `office-ribbon-add-in` | `ribbonAddIn`         | `onribbonaddin`         |
| `collaboration-change` | `onCollaborationChange(state)`      | `collaboration-change` | `collaborationChange` | `oncollaborationchange` |
| `field-select`         | `onFieldSelect(field)`              | `field-select`         | `fieldSelect`         | `onfieldselect`         |
| `selection-change`     | `onSelectionChange(range)`          | `selection-change`     | `selectionChange`     | `onselectionchange`     |
| `file-command`         | `onFileCommand(event)`              | `file-command`         | `fileCommand`         | `onfilecommand`         |
| `document-warning`     | `onDocumentWarning(message, event)` | `document-warning`     | `documentWarning`     | `ondocumentwarning`     |
| `readonly-change`      | `onReadOnlyChange(readOnly)`        | `readonly-change`      | `readOnlyChange`      | `onreadonlychange`      |
| `ribbon-action`        | `onRibbonAction(detail)`            | `ribbon-action`        | `ribbonAction`        | `onribbonaction`        |
| `ribbon-customize`     | `onRibbonCustomize(ids)`            | `ribbon-customize`     | `ribbonCustomize`     | `onribboncustomize`     |
| `document-load`        | `onDocumentLoad(detail)`            | `document-load`        | `documentLoad`        | `ondocumentload`        |
| `live-status`          | `onLiveStatus(detail)`              | `live-status`          | `liveStatus`          | `onlivestatus`          |
| `zoom-change`          | `onZoomChange(percent)`             | `zoom-change`          | `zoomChange`          | `onzoomchange`          |
| `mode-change`          | `onModeChange(detail)`              | `mode-change`          | `modeChange`          | `onmodechange`          |

`file-command` is cancelable, so its handler receives the event itself rather than
its detail. Call `event.preventDefault()` to take a File command over (Save, Open, New and so on);
`event.detail.command` says which one. The Vue, Angular and Svelte handlers receive the same
`CustomEvent` object. `document-warning` passes `(message, event)`: the editor itself shows the [notices of a shared document](/collaboration#notices), and `event.preventDefault()` keeps it from doing so when you show them (in Angular, listen to the DOM event, `(document-warning)="..."`). The other events pass their detail directly.

## The imperative handle

Every adapter exposes one handle with the same members (`EDITOR_HANDLE_KEYS` in the shared
contract): the React `ref`, the Vue template ref, the Angular component instance (`viewChild`),
Solid's `editorRef` callback, the Svelte component's exports (`bind:this`) and the object
`mountEditor` returns. The building blocks return the same handle as `handle`.

| Member                                                   | Type                         | What it does                                                                                     |
| -------------------------------------------------------- | ---------------------------- | ------------------------------------------------------------------------------------------------ |
| `element`                                                | `DocxEditorElement`          | The mounted `<docx-editor>`, for anything the handle does not wrap ([element API](/api)).        |
| `load(bytes)`                                            | `Promise<void>`              | Opens DOCX, legacy DOC or PDF bytes; `document-load` follows.                                    |
| `save()`                                                 | `Promise<Blob>`              | The saved document. Does not clear `dirty`; call `markClean()` once you persisted it.            |
| `download(fileName?)`                                    | `Promise<void>`              | Saves, downloads and marks the document clean.                                                   |
| `markClean()`                                            | `void`                       | Declares the content saved.                                                                      |
| `openCloudFile(file)`                                    | `Promise<void>`              | Opens a file from a `CloudFileProvider`, as File > Open does.                                    |
| `setLiveEnabled(isEnabled)`                              | `void`                       | Turns AutoSave and live changes on or off.                                                       |
| `dirty`                                                  | `boolean`                    | Unsaved changes. A plain getter: use `onDirtyChange` (or the building blocks' `dirty`) to react. |
| `getPage()`, `getPageCount()`                            | `number`                     | Print Layout's page and page count (approximate pagination); `1` without pages.                  |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | `boolean`                    | Moves through Print Layout's pages; `false` when there is nowhere to go.                         |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | `number` / `boolean`         | The zoom in percent, clamped to 25 to 200, in steps of 10.                                       |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | `boolean`                    | The editing history; `false` while read-only, loading or with nothing to undo or redo.           |
| `getSelection()`                                         | `DocxSelectionRange \| null` | The body selection in automation positions (`getSelectionRange()` on the element).               |
| `getMode()`, `setMode(mode)`                             | `'edit' \| 'view'`           | The effective editing mode; `setMode` sets the host's read-only switch (a role lock stays).      |
| `getView()`, `setView(view)`                             | `DocumentView` / `boolean`   | The document view (`print`, `draft`, `web`, `read`, `outline`, `focus`).                         |

Before the editor mounts, and after it unmounts, every method throws `Editor is not mounted`
(the asynchronous ones reject), `markClean()` does nothing and `dirty` reads `false`. Vue and
Angular read `element` as `undefined` until then. Run code that needs a document from
`onDocumentLoad` (Vue `@document-load`, Angular `(documentLoad)`, Svelte `ondocumentload`): by
then the page count, zoom and selection describe the new document.

## Reactive state

Every binding has one accessor for the editor's state, a `WordEditorState` snapshot with
`dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration`, `loading` and `fileName`. It is `null` before mount and after unmount and keeps the same object while nothing
changed, so a host re-renders only on a real change:

| Framework     | Accessor                                                                                 |
| ------------- | ---------------------------------------------------------------------------------------- |
| React         | `useWordEditorState(ref)`                                                                |
| Vue           | `useWordEditorState(templateRef)`, a readonly `shallowRef`                               |
| Solid         | `createWordEditorState(handleAccessor)`, an accessor                                     |
| Angular       | the read-only `state` signal of `WordEditorComponent` and `WordEditorSignalsComponent`   |
| Svelte        | the component's `getState()` store, or `useWordEditorState(() => element)` from `/runes` |
| Vanilla       | `createWordEditorState(element)`: `current`, `subscribe(run)`, `dispose()`               |
| Web component | the events, or `createWordEditorState(element)` from `docx-vanilla-viewer`               |

Each binding also takes the standard lifecycle callbacks every product's bindings share:
`onReady(handle)` once after mount, and `onLoad` and `onError`, the shared names of
`onDocumentLoad` and `onDocumentError` (Angular has no `load` output, since `load` is the
handle method; use `documentLoad`). `onDirtyChange`, `onModeChange`, `onZoomChange` and
`onSelectionChange` are Word's own events under the same names, so nothing fires twice.

Angular also has `WordEditorSignalsComponent` (`<word-editor-signals>`), written with signal
`input()`s, a `model()` for `[(readOnly)]`, `output()`s and a `handle` field; see the
[Angular page](/frameworks/angular#signal-component). `WordEditorComponent` keeps its
`@Input` / `EventEmitter` fields.

The single-value events (`onDirtyChange`, `onPageChange`, `onZoomChange`, `onModeChange`,
`onSelectionChange`, `onCollaborationChange`) still work for a host that needs one value. The
[building blocks](/building-blocks) keep their own state as native reactive values (React
state, Vue computed refs, Angular signals, Svelte stores or runes, Solid accessors), including
an `actions` object whose `availability` says which operations can run now.

## Cleanup

Every adapter destroys the editor with its owner: React on unmount, Vue in `onBeforeUnmount`,
Angular in `ngOnDestroy`, Svelte when the action is destroyed, Solid in `onCleanup` and
`mountEditor` on `destroy()`. Destroying removes every listener, leaves a collaboration room the
binding joined (a session the host started itself stays the host's) and removes the element; the
`collaboration-change` that reports leaving still reaches the host.

## Collaboration, defaults and the assistant

The collaboration hooks, the theme and locale provider and the assistant bridge are the same names in every package: `useWordCollaboration`, `useWordAssistant`, `OfficeDefaultsProvider` (or `provideOfficeDefaults`, `setOfficeDefaults`) and `createAssistantBridge`. Each framework's imports are on its guide page, and the behaviour is on [Collaboration, defaults and the assistant](/host-features).
