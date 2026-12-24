# Vanilla JavaScript

`mountEditor(host, options)` registers `<docx-editor>`, mounts it in `host` and returns the handle plus `update(options)` and `destroy()`.

[Try the demo](/demo-vanilla/) · [Binding contract](/bindings) · [Element API](/api)

## Install

```bash
npm install docx-vanilla-viewer
```

Peer dependency: no framework. The package brings `docx-core`, `ooxml-core` and `ooxml-ui` and re-exports the Word model API (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` and the types), so one install is enough. Use one Word editor package per application: each registers the same `<docx-editor>` element. The editor styles itself in its own shadow root; give its host a height.

## Usage

```ts
import { createDocument, mountEditor } from 'docx-vanilla-viewer';

let model = createDocument();
const editor = mountEditor(document.querySelector('#editor')!, {
	documentModel: model,
	onDocumentChange(next) {
		model = next;
	},
	onDocumentLoad({ fileName }) {
		document.title = fileName;
	},
	onZoomChange(percent) {
		zoomLabel.textContent = `${percent}%`;
	},
});

editor.update({ documentModel: model, readOnly: true }); // replaces all options
```

`update` takes the whole option set each time, as a framework re-render does.

## Props

Every prop is optional.

| Prop                          | Type                                         | Default                 | What it does                                                                                                                                                   |
| ----------------------------- | -------------------------------------------- | ----------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `documentModel`               | `DocumentModel`                              | none (a blank document) | The document to show. A different object replaces the document; the model the editor emitted is never assigned back.                                           |
| `readOnly`                    | `boolean`                                    | `false`                 | The host's read-only switch. A `viewer` role, `capabilities.edit` off, a signed document or a cloud file that cannot be edited also make the editor read-only. |
| `fileName`                    | `string`                                     | `Document1.docx`        | Title bar name, used by Save and Download. Forwarded when set or changed.                                                                                      |
| `reviewAuthor`                | `string`                                     | `Author`                | Author of tracked changes and comments.                                                                                                                        |
| `reviewDisplay`               | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                 | How tracked changes are shown.                                                                                                                                 |
| `locale`                      | `string`                                     | `'en'`                  | Interface language: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` or a tag that maps to one.                                                                     |
| `theme`                       | `'light' \| 'dark' \| 'auto'`                | `'auto'`                | Chrome colour scheme; see [Theming](/theming).                                                                                                                 |
| `themeColors`                 | `Partial<EditorTheme>`                       | none                    | Overrides applied as `--dve-*` custom properties.                                                                                                              |
| `showToolbar`                 | `boolean`                                    | `true`                  | Shows the ribbon.                                                                                                                                              |
| `showThumbnails`              | `boolean`                                    | `false`                 | Page thumbnail rail (Print Layout).                                                                                                                            |
| `hiddenActions`               | `RibbonActionInput[]`                        | `[]`                    | Ribbon controls to hide by id (`RIBBON_ACTION_IDS`).                                                                                                           |
| `ribbonAddIns`                | `RibbonAddInTab[]`                           | none                    | Host ribbon tabs after Word's own.                                                                                                                             |
| `customization`               | `WordCustomization \| null`                  | `null`                  | Capabilities, hidden tabs, backstage pages, context menu commands. Keep the object stable.                                                                     |
| `atomicFields`                | `boolean`                                    | `false`                 | Each body field is one unit.                                                                                                                                   |
| `highlightEditableControls`   | `boolean`                                    | `false`                 | Shades editable content controls in Print Layout.                                                                                                              |
| `contentLockAllowsFormatting` | `boolean`                                    | `false`                 | Character formatting inside content-locked controls.                                                                                                           |
| `fieldShading`                | `'never' \| 'always' \| 'selected'`          | `'never'`               | Word's field shading (display only).                                                                                                                           |
| `decorations`                 | `DocxDecoration[]`                           | `[]`                    | Host boxes over targets in Print Layout (display only).                                                                                                        |
| `readAloud`                   | `ReadAloudOptions \| null`                   | `null`                  | Read Aloud options (`stopOnEdit`).                                                                                                                             |
| `collaboration`               | `DocxCollaborationOptions \| null`           | `null`                  | Shares the document in a room while set; `null` leaves. Keep the object stable.                                                                                |
| `storage`                     | `DocumentStorage \| null`                    | `null`                  | Host storage for File > Save and Open.                                                                                                                         |
| `fileProviders`               | `CloudFileProvider[] \| null`                | `null`                  | Cloud places in File > Open.                                                                                                                                   |
| `onlineVideoHosts`            | `string[] \| null`                           | `null`                  | Sites Insert > Online Video may embed.                                                                                                                         |
| `onlineVideoSearch`           | `OnlineVideoSearchProvider \| null`          | `null`                  | Host video search.                                                                                                                                             |
| `buildingBlocksStore`         | `WordBuildingBlocksStore \| null`            | `null`                  | Building blocks shared by every document.                                                                                                                      |
| `fieldFileSource`             | `WordFieldFileSource \| null`                | `null`                  | Opens the files INCLUDETEXT and INCLUDEPICTURE name, for Update Field.                                                                                         |
| `documentSigner`              | `PackageSigner \| null`                      | `null`                  | Signing key for Sign.                                                                                                                                          |
| `fonts`                       | `HostFontsOption`                            | none                    | Font files registered before layout and embedded in PDF export.                                                                                                |
| `limits`                      | `DocxLoadLimits`                             | core defaults           | Package limits for later loads.                                                                                                                                |

`collaboration`, `customization`, `storage`, `fileProviders` and the other objects are forwarded when the object changes, so keep them stable rather than creating a new literal on every update. A different `documentModel` object replaces the document; never change a model in place.

## Events

| Option                  | Payload                                          | When                                                                  |
| ----------------------- | ------------------------------------------------ | --------------------------------------------------------------------- |
| `onDocumentChange`      | `DocumentModel`                                  | The document was edited.                                              |
| `onDocumentError`       | `Error`                                          | A load, save, print or edit failed.                                   |
| `onDocumentWarning`     | `string`                                         | A non-fatal notice.                                                   |
| `onDocumentLoad`        | `{ model, fileName, source }`                    | A document is shown and ready (`source`: `file`, `cloud` or `model`). |
| `onLiveStatus`          | `{ state, connection, received }`                | Live changes started, or their state changed (AutoSave).              |
| `onDirtyChange`         | `boolean`                                        | Unsaved changes appeared or were cleared.                             |
| `onPageChange`          | `{ page, pageCount }`                            | Print Layout page or page count changed.                              |
| `onZoomChange`          | `number`                                         | The zoom changed, in percent.                                         |
| `onModeChange`          | `{ mode, view }`                                 | The editing mode or the document view changed.                        |
| `onReadOnlyChange`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Editing / Viewing changed; mirror `hostReadOnly`.                     |
| `onSelectionChange`     | `DocxSelectionRange \| null`                     | The body selection moved.                                             |
| `onFieldSelect`         | `FieldSelection`                                 | The selection came onto another body field.                           |
| `onFileCommand`         | `CustomEvent<FileCommandDetail>`                 | Cancelable: `preventDefault()` takes a File command over.             |
| `onRibbonAction`        | `RibbonAction`                                   | A ribbon control was used.                                            |
| `onRibbonCustomize`     | `string[]`                                       | The shown ribbon commands changed; persist the ids.                   |
| `onRibbonAddIn`         | `{ tab, command }`                               | A command of a host tab was chosen.                                   |
| `onCollaborationChange` | `DocxCollaborationState`                         | Sharing started, stopped, reconnected or the people changed.          |
| `onReady`               | `EditorBinding`                                  | Once, right after `mountEditor` mounted the editor.                   |
| `onLoad`                | `{ model, fileName, source }`                    | The shared name of `onDocumentLoad`.                                  |
| `onError`               | `Error`                                          | The shared name of `onDocumentError`.                                 |

The `file-command` handler receives the cancelable event itself; the others receive the detail. When you mirror `readOnly`, store `hostReadOnly`, so a `viewer` role in a shared room never becomes your own setting.

The last rows are the standard lifecycle callbacks every product's bindings share; each fires once per event, alongside its Word name.

## The imperative handle

The object `mountEditor` returns is the handle, with `update(options)` and `destroy()` added.

```ts
editor.setZoom(120);
if (editor.canUndo()) editor.undo();
```

| Member                                                   | Returns                      | What it does                                                     |
| -------------------------------------------------------- | ---------------------------- | ---------------------------------------------------------------- |
| `element`                                                | `DocxEditorElement`          | The `<docx-editor>`, for the [element API](/api).                |
| `load(bytes)`                                            | `Promise<void>`              | Opens `.docx`, `.doc` or PDF bytes.                              |
| `save()`                                                 | `Promise<Blob>`              | The saved `.docx`; `dirty` stays until `markClean()`.            |
| `download(fileName?)`                                    | `Promise<void>`              | Saves, downloads and marks clean.                                |
| `markClean()`                                            | `void`                       | Declares the content saved.                                      |
| `openCloudFile(file)`                                    | `Promise<void>`              | Opens a file from a `CloudFileProvider`.                         |
| `setLiveEnabled(isEnabled)`                              | `void`                       | Turns AutoSave and live changes on or off.                       |
| `dirty`                                                  | `boolean`                    | Unsaved changes (read it again on `dirty-change`).               |
| `getPage()`, `getPageCount()`                            | `number`                     | Print Layout page and page count; `1` without pages.             |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | `boolean`                    | Page navigation; `false` when there is nowhere to go.            |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | `number` / `boolean`         | Zoom in percent (25 to 200, steps of 10).                        |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | `boolean`                    | History; `false` while read-only, loading or with nothing to do. |
| `getSelection()`                                         | `DocxSelectionRange \| null` | The body selection in automation positions.                      |
| `getMode()`, `setMode(mode)`                             | `'edit' \| 'view'`           | Effective editing mode; `setMode` sets the host's switch.        |
| `getView()`, `setView(view)`                             | `DocumentView` / `boolean`   | `print`, `draft`, `web`, `read`, `outline` or `focus`.           |

Before mount and after unmount the methods throw `Editor is not mounted` (the asynchronous ones reject), `markClean()` does nothing and `dirty` reads `false`. Run code that needs a document from the document-load event: the page count, zoom and selection then describe it.

## Reactive state

`createWordEditorState(binding.element)` follows the element: `current` is a `WordEditorState` snapshot (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` and `fileName`), `subscribe(run)` calls `run` with each new snapshot (it is a Svelte store, too), and `dispose()` stops it.

```ts
import { createWordEditorState, mountEditor } from 'docx-vanilla-viewer';

const binding = mountEditor(host, { onReady: (editor) => editor.setZoom(120) });
const state = createWordEditorState(binding.element);
const stop = state.subscribe((value) => (saved.hidden = !value?.dirty));
// later
stop();
state.dispose();
binding.destroy();
```

The building blocks' session (`blocks.subscribe(state => ...)`) also carries `dirty`, `selection`, `collaboration` and `actions`.

## Building blocks

`createViewerBuildingBlocks(options)` returns the shared session (`canvasProps`, `handle`, `state`, `subscribe`, `update`, `destroy`); `mountDocumentCanvas`, `mountToolbar`, `mountPageNavigation` and `mountStatusBar` render into your host elements and return disposers.

```ts
const blocks = createViewerBuildingBlocks({ documentModel, canEdit: true });
const stop = mountDocumentCanvas(page, blocks);
blocks.subscribe(({ actions }) => (undoButton.disabled = !actions.availability.undo));
```

See [Building blocks](/building-blocks) for every field and the `actions` model.

## Cleanup

`destroy()` removes the listeners, leaves a room the binding joined (a session you started yourself stays yours) and removes the element. Calling it twice is harmless.

## Collaboration

Set `collaboration` to share the loaded document in a room and to `null` to leave; `collaboration-change` reports the state (`{ active, roomId, status, synced, people }`) and the building blocks keep it as `collaboration`. A `viewer` role locks editing (`getMode()` reads `view`). See [Collaboration](/collaboration).

## Theming

`theme` is `light`, `dark` or `auto` (follows the nearest `data-office-theme` scope, then the system). The chrome reads the shared `--office-*` tokens, so a `data-office-theme` ancestor themes the editor with the rest of the page; `themeColors` applies Word's `--dve-*` overrides on top. Theming never changes the document. See [Theming](/theming).

## Collaboration, defaults and assistant

Import from `docx-vanilla-viewer`: `createWordCollaboration`, `createWordAssistant` and `createAssistantBridge`. There is no defaults provider: pass `theme` and `locale` in each mount's options. Each helper follows the handle from `mountEditor`, or the `<docx-editor>` element itself.

```js
const sharing = createWordCollaboration();
sharing.follow(editor);
const assistant = createWordAssistant({ mode: 'review' });
assistant.follow(editor);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
```

The rules, the modes and the limits are on [Collaboration, defaults and the assistant](/host-features).
