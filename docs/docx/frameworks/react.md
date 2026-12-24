# React

`WordEditor` is a `forwardRef` component that mounts `<docx-editor>` in an effect and forwards every render's props to it.

[Try the demo](/demo/) · [Binding contract](/bindings) · [Element API](/api)

## Install

```bash
npm install docx-react-viewer
```

Peer dependency: `react` and `react-dom` 18 or newer. The package brings `docx-core`, `ooxml-core` and `ooxml-ui` and re-exports the Word model API (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` and the types), so one install is enough. Use one Word editor package per application: each registers the same `<docx-editor>` element. The editor styles itself in its own shadow root; give its host a height.

## Usage

```tsx
import { useRef, useState } from 'react';
import { createDocument, WordEditor, type EditorHandle } from 'docx-react-viewer';

export function Editor() {
	const editor = useRef<EditorHandle>(null);
	const [model, setModel] = useState(createDocument);
	const [dirty, setDirty] = useState(false);
	return (
		<>
			<button disabled={!dirty} onClick={() => editor.current?.download()}>
				Save
			</button>
			<WordEditor
				ref={editor}
				className="editor"
				documentModel={model}
				onDocumentChange={setModel}
				onDirtyChange={setDirty}
				onDocumentLoad={() => editor.current?.setZoom(100)}
			/>
		</>
	);
}
```

Give the host a height through `className`. `WordEditor` also takes `className`.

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

| Callback prop           | Payload                                          | When                                                                  |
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
| `onReady`               | `EditorHandle`                                   | Once, right after the editor is mounted (before a document loads).    |
| `onLoad`                | `{ model, fileName, source }`                    | The shared name of `onDocumentLoad`.                                  |
| `onError`               | `Error`                                          | The shared name of `onDocumentError`.                                 |

The `file-command` handler receives the cancelable event itself; the others receive the detail. When you mirror `readOnly`, store `hostReadOnly`, so a `viewer` role in a shared room never becomes your own setting.

The last rows are the standard lifecycle callbacks every product's bindings share; each fires once per event, alongside its Word name.

## The imperative handle

The `ref` is the handle (`EditorHandle`). It is stable for the component's life; each member reads the mounted editor when called.

```tsx
const editor = useRef<EditorHandle>(null);
editor.current?.goToPage(3);
const canUndo = editor.current?.canUndo() ?? false;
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

`useWordEditorState(ref)` follows the editor through the same ref the handle uses. It returns a `WordEditorState` snapshot (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` and `fileName`), `null` before mount and after unmount, and keeps the same object while nothing changed, so the component re-renders only on a real change. It is safe in StrictMode.

```tsx
import { WordEditor, useWordEditorState, type EditorHandle } from 'docx-react-viewer';

const editor = useRef<EditorHandle>(null);
const state = useWordEditorState(editor);
<WordEditor ref={editor} onReady={(handle) => handle.setZoom(120)} />;
<span>
	{state?.dirty ? 'Unsaved' : 'Saved'}, page {state?.page} of {state?.pageCount}
</span>;
```

The callbacks (`onDirtyChange`, `onZoomChange`, `onModeChange`...) still work when you only need one value.

## Building blocks

`useViewerBuildingBlocks(options)` returns `canvasProps` (for `DocumentCanvas`), `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` and `actions` as React state; pass `handle: ref` in the options to receive the handle. `Toolbar`, `PageNavigation` and `StatusBar` are optional components over the same props.

```tsx
const { canvasProps, actions, dirty } = useViewerBuildingBlocks({ documentModel, canEdit: true });
<button disabled={!actions.availability.undo} onClick={actions.undo}>Undo</button>
<DocumentCanvas {...canvasProps} className="page" />
```

See [Building blocks](/building-blocks) for every field and the `actions` model.

## Cleanup

Unmounting the component destroys the editor: listeners are removed, a room the binding joined is left and the element is removed. React StrictMode mounts, unmounts and mounts again; the ref follows the live editor.

## Collaboration

Set `collaboration` to share the loaded document in a room and to `null` to leave; `collaboration-change` reports the state (`{ active, roomId, status, synced, people }`) and the building blocks keep it as `collaboration`. A `viewer` role locks editing (`getMode()` reads `view`). See [Collaboration](/collaboration).

## Theming

`theme` is `light`, `dark` or `auto` (follows the nearest `data-office-theme` scope, then the system). The chrome reads the shared `--office-*` tokens, so a `data-office-theme` ancestor themes the editor with the rest of the page; `themeColors` applies Word's `--dve-*` overrides on top. Theming never changes the document. See [Theming](/theming).

## Collaboration, defaults and assistant

Import from `docx-react-viewer`: `useWordCollaboration`, `useWordAssistant`, `useAssistantBridge`, `OfficeDefaultsProvider` and `useOfficeDefaults`. The hooks take the same `ref` as `WordEditor`.

```tsx
const editor = useRef<EditorHandle>(null);
const { status, owner, join, leave } = useWordCollaboration(editor);
const { pending, approve, reject } = useWordAssistant(editor, { mode: 'review' });
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor ref={editor} />
</OfficeDefaultsProvider>;
```

The rules, the modes and the limits are on [Collaboration, defaults and the assistant](/host-features).
