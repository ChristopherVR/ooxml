# Web component

Every binding mounts the same `<docx-editor>` custom element. Use it directly when your page has no framework, or a framework without an adapter. `docx-vanilla-viewer` registers it (`registerDocxEditor()`); `ooxml-ui/docx` is the same element.

[Try the demo](/demo-vanilla/) · [Binding contract](/bindings) · [Element API](/api)

## Install

```bash
npm install docx-vanilla-viewer
```

Peer dependency: no framework. The package brings `docx-core`, `ooxml-core` and `ooxml-ui` and re-exports the Word model API (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` and the types), so one install is enough. Use one Word editor package per application: each registers the same `<docx-editor>` element. The editor styles itself in its own shadow root; give its host a height.

## Usage

```html
<docx-editor id="editor" file-name="Report.docx" locale="de" theme="dark"></docx-editor>
<script type="module">
	import { registerDocxEditor } from 'docx-vanilla-viewer';
	registerDocxEditor();
	const editor = document.querySelector('#editor');
	editor.addEventListener('document-load', (event) => console.log(event.detail.fileName));
	editor.addEventListener('zoom-change', (event) => console.log(`${event.detail}%`));
	const bytes = await (await fetch('/report.docx')).arrayBuffer();
	await editor.load(bytes);
</script>
```

Attributes: `locale`, `read-only`, `file-name`, `review-author`, `review-display`, `theme`, `show-thumbnails` and `show-toolbar` (`DOCX_EDITOR_ATTRIBUTES`). Everything else is a property.

## Props

Every prop is optional.

| Property                      | Type                                         | Default                 | What it does                                                                                                                                                   |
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

| DOM event              | Payload                                          | When                                                                  |
| ---------------------- | ------------------------------------------------ | --------------------------------------------------------------------- |
| `document-change`      | `DocumentModel`                                  | The document was edited.                                              |
| `document-error`       | `Error`                                          | A load, save, print or edit failed.                                   |
| `document-warning`     | `string`                                         | A non-fatal notice.                                                   |
| `document-load`        | `{ model, fileName, source }`                    | A document is shown and ready (`source`: `file`, `cloud` or `model`). |
| `live-status`          | `{ state, connection, received }`                | Live changes started, or their state changed (AutoSave).              |
| `dirty-change`         | `boolean`                                        | Unsaved changes appeared or were cleared.                             |
| `page-change`          | `{ page, pageCount }`                            | Print Layout page or page count changed.                              |
| `zoom-change`          | `number`                                         | The zoom changed, in percent.                                         |
| `mode-change`          | `{ mode, view }`                                 | The editing mode or the document view changed.                        |
| `readonly-change`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Editing / Viewing changed; mirror `hostReadOnly`.                     |
| `selection-change`     | `DocxSelectionRange \| null`                     | The body selection moved.                                             |
| `field-select`         | `FieldSelection`                                 | The selection came onto another body field.                           |
| `file-command`         | `CustomEvent<FileCommandDetail>`                 | Cancelable: `preventDefault()` takes a File command over.             |
| `ribbon-action`        | `RibbonAction`                                   | A ribbon control was used.                                            |
| `ribbon-customize`     | `string[]`                                       | The shown ribbon commands changed; persist the ids.                   |
| `office-ribbon-add-in` | `{ tab, command }`                               | A command of a host tab was chosen.                                   |
| `collaboration-change` | `DocxCollaborationState`                         | Sharing started, stopped, reconnected or the people changed.          |

`readonly-change` carries `{ readOnly, locked, hostReadOnly }`; `file-command` is the cancelable event itself. When you mirror `readOnly`, store `hostReadOnly`, so a `viewer` role in a shared room never becomes your own setting.

## The imperative handle

The element is its own handle. Its methods are the handle's (except `getSelection`, which is `getSelectionRange()` on the element) plus the rest of the [element API](/api): `saveBytes()`, `exportPdf()`, `reveal()`, `applyDocumentModel()`, `focusText()` and the collaboration methods.

```ts
editor.goToPage(2);
editor.setMode('view');
console.log(editor.getZoom(), editor.getView(), editor.dirty);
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

Listen to the events; each one says which getter to read again. The element's event map (`DocxEditorEventMap`) types `addEventListener` for TypeScript. For one snapshot that follows all of them, `createWordEditorState(element)` from `docx-vanilla-viewer` works on an element you created yourself: `current`, `subscribe(run)` and `dispose()`.

## Building blocks

`mountEditorSurface(host, options)` (from any package) mounts the document surface only, without the ribbon; the vanilla [building blocks](/building-blocks#vanilla) build on it.

See [Building blocks](/building-blocks) for every field and the `actions` model.

## Cleanup

Removing the element from the page releases its views, popups and host fonts; a room it joined is left once it stays away past the current task (a move between parents keeps the room). Call `stopCollaboration()` yourself to leave at once.

## Collaboration

Set `collaboration` to share the loaded document in a room and to `null` to leave; `collaboration-change` reports the state (`{ active, roomId, status, synced, people }`) and the building blocks keep it as `collaboration`. A `viewer` role locks editing (`getMode()` reads `view`). See [Collaboration](/collaboration).

## Theming

`theme` is `light`, `dark` or `auto` (follows the nearest `data-office-theme` scope, then the system). The chrome reads the shared `--office-*` tokens, so a `data-office-theme` ancestor themes the editor with the rest of the page; `themeColors` applies Word's `--dve-*` overrides on top. Theming never changes the document. See [Theming](/theming).

## Collaboration, defaults and assistant

The `<docx-editor>` element has no framework hook. For the room and the assistant, use the helpers of `docx-vanilla-viewer` and follow the element: `createWordCollaboration()` and `createWordAssistant(options?)`, each with `follow(element)`. The element's `collaboration` property shares the document as described on [Collaboration](/collaboration).

```js
import { createWordAssistant } from 'docx-vanilla-viewer';
const assistant = createWordAssistant({ mode: 'review' });
assistant.follow(element); // the <docx-editor> element
```

The rules, the modes and the limits are on [Collaboration, defaults and the assistant](/host-features).
