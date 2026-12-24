# Vue

`WordEditor` is a Vue 3 component generated from the shared contract: one prop per editor prop, a kebab-case emit per event, `v-model:readOnly` and the handle on the template ref.

[Try the demo](/demo-vue/) · [Binding contract](/bindings) · [Element API](/api)

## Install

```bash
npm install docx-vue-viewer
```

Peer dependency: `vue` 3. The package brings `docx-core`, `ooxml-core` and `ooxml-ui` and re-exports the Word model API (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` and the types), so one install is enough. Use one Word editor package per application: each registers the same `<docx-editor>` element. The editor styles itself in its own shadow root; give its host a height.

## Usage

```vue
<script setup lang="ts">
import { ref, shallowRef } from 'vue';
import { createDocument, WordEditor, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const model = shallowRef(createDocument());
const readOnly = ref(false);
const zoom = ref(100);
</script>

<template>
	<button @click="editor?.zoomIn()">Zoom in ({{ zoom }}%)</button>
	<WordEditor
		ref="editor"
		class="editor"
		:document-model="model"
		v-model:readOnly="readOnly"
		@document-change="model = $event"
		@zoom-change="zoom = $event"
	/>
</template>
```

Keep the model in a `shallowRef`: a deep `ref` would wrap it in a proxy, and the editor compares models by identity.

## Props

Every prop is optional.

| Vue prop                         | Type                                         | Default                 | What it does                                                                                                                                                   |
| -------------------------------- | -------------------------------------------- | ----------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `document-model`                 | `DocumentModel`                              | none (a blank document) | The document to show. A different object replaces the document; the model the editor emitted is never assigned back.                                           |
| `read-only`                      | `boolean`                                    | `false`                 | The host's read-only switch. A `viewer` role, `capabilities.edit` off, a signed document or a cloud file that cannot be edited also make the editor read-only. |
| `file-name`                      | `string`                                     | `Document1.docx`        | Title bar name, used by Save and Download. Forwarded when set or changed.                                                                                      |
| `review-author`                  | `string`                                     | `Author`                | Author of tracked changes and comments.                                                                                                                        |
| `review-display`                 | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                 | How tracked changes are shown.                                                                                                                                 |
| `locale`                         | `string`                                     | `'en'`                  | Interface language: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` or a tag that maps to one.                                                                     |
| `theme`                          | `'light' \| 'dark' \| 'auto'`                | `'auto'`                | Chrome colour scheme; see [Theming](/theming).                                                                                                                 |
| `theme-colors`                   | `Partial<EditorTheme>`                       | none                    | Overrides applied as `--dve-*` custom properties.                                                                                                              |
| `show-toolbar`                   | `boolean`                                    | `true`                  | Shows the ribbon.                                                                                                                                              |
| `show-thumbnails`                | `boolean`                                    | `false`                 | Page thumbnail rail (Print Layout).                                                                                                                            |
| `hidden-actions`                 | `RibbonActionInput[]`                        | `[]`                    | Ribbon controls to hide by id (`RIBBON_ACTION_IDS`).                                                                                                           |
| `ribbon-add-ins`                 | `RibbonAddInTab[]`                           | none                    | Host ribbon tabs after Word's own.                                                                                                                             |
| `customization`                  | `WordCustomization \| null`                  | `null`                  | Capabilities, hidden tabs, backstage pages, context menu commands. Keep the object stable.                                                                     |
| `atomic-fields`                  | `boolean`                                    | `false`                 | Each body field is one unit.                                                                                                                                   |
| `highlight-editable-controls`    | `boolean`                                    | `false`                 | Shades editable content controls in Print Layout.                                                                                                              |
| `content-lock-allows-formatting` | `boolean`                                    | `false`                 | Character formatting inside content-locked controls.                                                                                                           |
| `field-shading`                  | `'never' \| 'always' \| 'selected'`          | `'never'`               | Word's field shading (display only).                                                                                                                           |
| `decorations`                    | `DocxDecoration[]`                           | `[]`                    | Host boxes over targets in Print Layout (display only).                                                                                                        |
| `read-aloud`                     | `ReadAloudOptions \| null`                   | `null`                  | Read Aloud options (`stopOnEdit`).                                                                                                                             |
| `collaboration`                  | `DocxCollaborationOptions \| null`           | `null`                  | Shares the document in a room while set; `null` leaves. Keep the object stable.                                                                                |
| `storage`                        | `DocumentStorage \| null`                    | `null`                  | Host storage for File > Save and Open.                                                                                                                         |
| `file-providers`                 | `CloudFileProvider[] \| null`                | `null`                  | Cloud places in File > Open.                                                                                                                                   |
| `online-video-hosts`             | `string[] \| null`                           | `null`                  | Sites Insert > Online Video may embed.                                                                                                                         |
| `online-video-search`            | `OnlineVideoSearchProvider \| null`          | `null`                  | Host video search.                                                                                                                                             |
| `building-blocks-store`          | `WordBuildingBlocksStore \| null`            | `null`                  | Building blocks shared by every document.                                                                                                                      |
| `field-file-source`              | `WordFieldFileSource \| null`                | `null`                  | Opens the files INCLUDETEXT and INCLUDEPICTURE name, for Update Field.                                                                                         |
| `document-signer`                | `PackageSigner \| null`                      | `null`                  | Signing key for Sign.                                                                                                                                          |
| `fonts`                          | `HostFontsOption`                            | none                    | Font files registered before layout and embedded in PDF export.                                                                                                |
| `limits`                         | `DocxLoadLimits`                             | core defaults           | Package limits for later loads.                                                                                                                                |

`collaboration`, `customization`, `storage`, `fileProviders` and the other objects are forwarded when the object changes, so keep them stable rather than creating a new literal on every update. A different `documentModel` object replaces the document; never change a model in place.

## Events

| Vue event               | Payload                                          | When                                                                  |
| ----------------------- | ------------------------------------------------ | --------------------------------------------------------------------- |
| `@document-change`      | `DocumentModel`                                  | The document was edited.                                              |
| `@document-error`       | `Error`                                          | A load, save, print or edit failed.                                   |
| `@document-warning`     | `string`                                         | A non-fatal notice.                                                   |
| `@document-load`        | `{ model, fileName, source }`                    | A document is shown and ready (`source`: `file`, `cloud` or `model`). |
| `@live-status`          | `{ state, connection, received }`                | Live changes started, or their state changed (AutoSave).              |
| `@dirty-change`         | `boolean`                                        | Unsaved changes appeared or were cleared.                             |
| `@page-change`          | `{ page, pageCount }`                            | Print Layout page or page count changed.                              |
| `@zoom-change`          | `number`                                         | The zoom changed, in percent.                                         |
| `@mode-change`          | `{ mode, view }`                                 | The editing mode or the document view changed.                        |
| `@readonly-change`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Editing / Viewing changed; mirror `hostReadOnly`.                     |
| `@selection-change`     | `DocxSelectionRange \| null`                     | The body selection moved.                                             |
| `@field-select`         | `FieldSelection`                                 | The selection came onto another body field.                           |
| `@file-command`         | `CustomEvent<FileCommandDetail>`                 | Cancelable: `preventDefault()` takes a File command over.             |
| `@ribbon-action`        | `RibbonAction`                                   | A ribbon control was used.                                            |
| `@ribbon-customize`     | `string[]`                                       | The shown ribbon commands changed; persist the ids.                   |
| `@office-ribbon-add-in` | `{ tab, command }`                               | A command of a host tab was chosen.                                   |
| `@collaboration-change` | `DocxCollaborationState`                         | Sharing started, stopped, reconnected or the people changed.          |
| `@ready`                | `EditorHandle`                                   | Once, right after the editor is mounted (before a document loads).    |
| `@load`                 | `{ model, fileName, source }`                    | The shared name of `@document-load`.                                  |
| `@error`                | `Error`                                          | The shared name of `@document-error`.                                 |

The `file-command` handler receives the cancelable event itself; the others receive the detail. When you mirror `readOnly`, store `hostReadOnly`, so a `viewer` role in a shared room never becomes your own setting.

The last rows are the standard lifecycle callbacks every product's bindings share; each fires once per event, alongside its Word name.

## The imperative handle

The template ref is the handle (`EditorHandle`), exposed with `defineExpose`. Before mount `element` reads `undefined` and methods throw.

```ts
const editor = ref<EditorHandle>();
onMounted(() => editor.value?.setView('print'));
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

`useWordEditorState(templateRef)` is a composable over the same template ref the handle uses. It returns a readonly `shallowRef` holding a `WordEditorState` snapshot (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` and `fileName`); it is `null` before mount and after unmount and follows the ref when the component is replaced.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { WordEditor, useWordEditorState, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const state = useWordEditorState(editor);
</script>
<template>
	<WordEditor ref="editor" @ready="(handle) => handle.setZoom(120)" />
	<span
		>{{ state?.dirty ? 'Unsaved' : 'Saved' }}, page {{ state?.page }} of
		{{ state?.pageCount }}</span
	>
</template>
```

The events (`@dirty-change`, `@zoom-change`, `@mode-change`...) still work when you only need one value.

## Building blocks

`useViewerBuildingBlocks(options)` takes a ref, computed ref or getter and returns `canvasProps`, `handle` and readonly computed refs `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` and `actions`. It disposes the engine with its effect scope.

```vue
<script setup lang="ts">
const { canvasProps, actions } = useViewerBuildingBlocks(() => ({
	documentModel: model.value,
	canEdit: true,
}));
</script>
<template>
	<button :disabled="!actions.availability.undo" @click="actions.undo()">Undo</button>
	<DocumentCanvas v-bind="canvasProps" class="page" />
</template>
```

See [Building blocks](/building-blocks) for every field and the `actions` model.

## Cleanup

The editor is destroyed in `onBeforeUnmount`: listeners are removed, a room the binding joined is left and the element is removed.

## Collaboration

Set `collaboration` to share the loaded document in a room and to `null` to leave; `collaboration-change` reports the state (`{ active, roomId, status, synced, people }`) and the building blocks keep it as `collaboration`. A `viewer` role locks editing (`getMode()` reads `view`). See [Collaboration](/collaboration).

## Theming

`theme` is `light`, `dark` or `auto` (follows the nearest `data-office-theme` scope, then the system). The chrome reads the shared `--office-*` tokens, so a `data-office-theme` ancestor themes the editor with the rest of the page; `themeColors` applies Word's `--dve-*` overrides on top. Theming never changes the document. See [Theming](/theming).

## Collaboration, defaults and assistant

Import from `docx-vue-viewer`: `useWordCollaboration`, `useWordAssistant`, `useAssistantBridge`, `provideOfficeDefaults`, `OfficeDefaultsProvider` and `useOfficeDefaults`. The composables take the template ref of `WordEditor`; `state` is a readonly ref.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import {
	useWordCollaboration,
	useWordAssistant,
	WordEditor,
	type EditorHandle,
} from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const { state, join } = useWordCollaboration(editor);
const assistant = useWordAssistant(editor, { mode: 'review' });
</script>
<template>
	<WordEditor ref="editor" />
	<button @click="join({ roomId: 'report-1' })">Share</button>
</template>
```

The rules, the modes and the limits are on [Collaboration, defaults and the assistant](/host-features).
