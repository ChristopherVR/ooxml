# Angular

`WordEditorComponent` (`<word-editor>`) is a standalone component: one `@Input` per editor prop, one `@Output` per event, and the handle members on the component instance.

[Try the demo](/demo-angular/) · [Binding contract](/bindings) · [Element API](/api)

## Install

```bash
npm install docx-angular-viewer
```

Peer dependency: `@angular/core` 19 or newer. The package brings `docx-core`, `ooxml-core` and `ooxml-ui` and re-exports the Word model API (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` and the types), so one install is enough. Use one Word editor package per application: each registers the same `<docx-editor>` element. The editor styles itself in its own shadow root; give its host a height.

## Usage

```ts
import { Component, viewChild } from '@angular/core';
import { createDocument, WordEditorComponent } from 'docx-angular-viewer';

@Component({
	standalone: true,
	imports: [WordEditorComponent],
	template: `
		<button (click)="editor().zoomIn()">Zoom in ({{ zoom }}%)</button>
		<word-editor
			class="editor"
			[documentModel]="model"
			[(readOnly)]="readOnly"
			(documentChange)="model = $event"
			(zoomChange)="zoom = $event"
			(documentLoad)="onLoad()"
		/>
	`,
})
export class EditorComponent {
	readonly editor = viewChild.required(WordEditorComponent);
	model = createDocument();
	readOnly = false;
	zoom = 100;
	onLoad() {
		console.log(this.editor().getPageCount());
	}
}
```

## Props

Every prop is optional.

| Input                           | Type                                         | Default                 | What it does                                                                                                                                                   |
| ------------------------------- | -------------------------------------------- | ----------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `[documentModel]`               | `DocumentModel`                              | none (a blank document) | The document to show. A different object replaces the document; the model the editor emitted is never assigned back.                                           |
| `[readOnly]`                    | `boolean`                                    | `false`                 | The host's read-only switch. A `viewer` role, `capabilities.edit` off, a signed document or a cloud file that cannot be edited also make the editor read-only. |
| `[fileName]`                    | `string`                                     | `Document1.docx`        | Title bar name, used by Save and Download. Forwarded when set or changed.                                                                                      |
| `[reviewAuthor]`                | `string`                                     | `Author`                | Author of tracked changes and comments.                                                                                                                        |
| `[reviewDisplay]`               | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                 | How tracked changes are shown.                                                                                                                                 |
| `[locale]`                      | `string`                                     | `'en'`                  | Interface language: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` or a tag that maps to one.                                                                     |
| `[theme]`                       | `'light' \| 'dark' \| 'auto'`                | `'auto'`                | Chrome colour scheme; see [Theming](/theming).                                                                                                                 |
| `[themeColors]`                 | `Partial<EditorTheme>`                       | none                    | Overrides applied as `--dve-*` custom properties.                                                                                                              |
| `[showToolbar]`                 | `boolean`                                    | `true`                  | Shows the ribbon.                                                                                                                                              |
| `[showThumbnails]`              | `boolean`                                    | `false`                 | Page thumbnail rail (Print Layout).                                                                                                                            |
| `[hiddenActions]`               | `RibbonActionInput[]`                        | `[]`                    | Ribbon controls to hide by id (`RIBBON_ACTION_IDS`).                                                                                                           |
| `[ribbonAddIns]`                | `RibbonAddInTab[]`                           | none                    | Host ribbon tabs after Word's own.                                                                                                                             |
| `[customization]`               | `WordCustomization \| null`                  | `null`                  | Capabilities, hidden tabs, backstage pages, context menu commands. Keep the object stable.                                                                     |
| `[atomicFields]`                | `boolean`                                    | `false`                 | Each body field is one unit.                                                                                                                                   |
| `[highlightEditableControls]`   | `boolean`                                    | `false`                 | Shades editable content controls in Print Layout.                                                                                                              |
| `[contentLockAllowsFormatting]` | `boolean`                                    | `false`                 | Character formatting inside content-locked controls.                                                                                                           |
| `[fieldShading]`                | `'never' \| 'always' \| 'selected'`          | `'never'`               | Word's field shading (display only).                                                                                                                           |
| `[decorations]`                 | `DocxDecoration[]`                           | `[]`                    | Host boxes over targets in Print Layout (display only).                                                                                                        |
| `[readAloud]`                   | `ReadAloudOptions \| null`                   | `null`                  | Read Aloud options (`stopOnEdit`).                                                                                                                             |
| `[collaboration]`               | `DocxCollaborationOptions \| null`           | `null`                  | Shares the document in a room while set; `null` leaves. Keep the object stable.                                                                                |
| `[storage]`                     | `DocumentStorage \| null`                    | `null`                  | Host storage for File > Save and Open.                                                                                                                         |
| `[fileProviders]`               | `CloudFileProvider[] \| null`                | `null`                  | Cloud places in File > Open.                                                                                                                                   |
| `[onlineVideoHosts]`            | `string[] \| null`                           | `null`                  | Sites Insert > Online Video may embed.                                                                                                                         |
| `[onlineVideoSearch]`           | `OnlineVideoSearchProvider \| null`          | `null`                  | Host video search.                                                                                                                                             |
| `[buildingBlocksStore]`         | `WordBuildingBlocksStore \| null`            | `null`                  | Building blocks shared by every document.                                                                                                                      |
| `[fieldFileSource]`             | `WordFieldFileSource \| null`                | `null`                  | Opens the files INCLUDETEXT and INCLUDEPICTURE name, for Update Field.                                                                                         |
| `[documentSigner]`              | `PackageSigner \| null`                      | `null`                  | Signing key for Sign.                                                                                                                                          |
| `[fonts]`                       | `HostFontsOption`                            | none                    | Font files registered before layout and embedded in PDF export.                                                                                                |
| `[limits]`                      | `DocxLoadLimits`                             | core defaults           | Package limits for later loads.                                                                                                                                |

`collaboration`, `customization`, `storage`, `fileProviders` and the other objects are forwarded when the object changes, so keep them stable rather than creating a new literal on every update. A different `documentModel` object replaces the document; never change a model in place.

## Events

| Output                  | Payload                                          | When                                                                  |
| ----------------------- | ------------------------------------------------ | --------------------------------------------------------------------- |
| `(documentChange)`      | `DocumentModel`                                  | The document was edited.                                              |
| `(documentError)`       | `Error`                                          | A load, save, print or edit failed.                                   |
| `(documentWarning)`     | `string`                                         | A non-fatal notice.                                                   |
| `(documentLoad)`        | `{ model, fileName, source }`                    | A document is shown and ready (`source`: `file`, `cloud` or `model`). |
| `(liveStatus)`          | `{ state, connection, received }`                | Live changes started, or their state changed (AutoSave).              |
| `(dirtyChange)`         | `boolean`                                        | Unsaved changes appeared or were cleared.                             |
| `(pageChange)`          | `{ page, pageCount }`                            | Print Layout page or page count changed.                              |
| `(zoomChange)`          | `number`                                         | The zoom changed, in percent.                                         |
| `(modeChange)`          | `{ mode, view }`                                 | The editing mode or the document view changed.                        |
| `(readOnlyChange)`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Editing / Viewing changed; mirror `hostReadOnly`.                     |
| `(selectionChange)`     | `DocxSelectionRange \| null`                     | The body selection moved.                                             |
| `(fieldSelect)`         | `FieldSelection`                                 | The selection came onto another body field.                           |
| `(fileCommand)`         | `CustomEvent<FileCommandDetail>`                 | Cancelable: `preventDefault()` takes a File command over.             |
| `(ribbonAction)`        | `RibbonAction`                                   | A ribbon control was used.                                            |
| `(ribbonCustomize)`     | `string[]`                                       | The shown ribbon commands changed; persist the ids.                   |
| `(ribbonAddIn)`         | `{ tab, command }`                               | A command of a host tab was chosen.                                   |
| `(collaborationChange)` | `DocxCollaborationState`                         | Sharing started, stopped, reconnected or the people changed.          |
| `(ready)`               | `EditorHandle`                                   | Once, right after the editor is mounted (before a document loads).    |
| `(error)`               | `Error`                                          | The shared name of `(documentError)`.                                 |

The `file-command` handler receives the cancelable event itself; the others receive the detail. When you mirror `readOnly`, store `hostReadOnly`, so a `viewer` role in a shared room never becomes your own setting.

The last rows are the standard lifecycle callbacks every product's bindings share; each fires once per event, alongside its Word name. There is no `(load)` output: `load` is the handle method that opens bytes, so listen to `(documentLoad)`.

## The imperative handle

The component instance is the handle: reach it with `viewChild(WordEditorComponent)` (or `@ViewChild`). `element` is `undefined` until the view is initialised; methods throw before then.

```ts
this.editor().setMode('view');
const page = this.editor().getPage();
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

The component's `state` is a signal holding a `WordEditorState` snapshot (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` and `fileName`); it is `null` before the view is initialised and after destroy, and keeps its identity while nothing changed. `handle` is the handle as one object.

```ts
readonly editor = viewChild.required(WordEditorComponent);
readonly saved = computed(() => !this.editor().state()?.dirty);
```

`state` is read-only (`Signal`, not `WritableSignal`): the editor writes it, the host reads it.

`WordEditorComponent`'s inputs and outputs are `@Input` / `EventEmitter` fields, so a host may assign an input from code (`editor.readOnly = true`) and pipe an output with RxJS. Template bindings, `setInput` and `[(readOnly)]` work as with any component, and `toSignal(editor.zoomChange)` turns an output into a signal.

### Signal component

`WordEditorSignalsComponent` (`<word-editor-signals>`) is the same editor written with signals: every input is an `input()`, `readOnly` is a `model()` (so `[(readOnly)]` works), every output is an `output()`, the state is the same read-only `state` signal and the handle is its `handle` field rather than methods on the class. Its inputs and outputs have the same names as `WordEditorComponent`'s, `documentLoad` included. Bind its inputs in a template or with `setInput` (an input signal cannot be assigned from code), and subscribe to an output with `subscribe`, which returns an `OutputRefSubscription` rather than an RxJS one (`outputToObservable` converts it). `WordEditorComponent` is unchanged, so existing hosts keep working; choose either.

```ts
@Component({
	standalone: true,
	imports: [WordEditorSignalsComponent],
	template: `
		<word-editor-signals
			#editor
			[documentModel]="model()"
			[(readOnly)]="locked"
			(documentLoad)="opened($event)"
		/>
		<button (click)="editor.handle.undo()" [disabled]="!editor.state()?.canUndo">Undo</button>
	`,
})
export class DocumentComponent {
	readonly model = input<DocumentModel>();
	readonly locked = signal(false);
	opened(detail: DocxDocumentLoadDetail) {
		console.log(detail);
	}
}
```

The package is compiled without the Angular compiler, so each signal field also carries the decorator metadata the compiler would add (a signal `@Input` and an `@Output`, applied through aliases that an ahead-of-time compile ignores); it works in AOT and JIT applications alike.

## Building blocks

Provide `ViewerBuildingBlocks` per host component and call `createViewerBuildingBlocks(() => options)` in an injection context. It exposes readonly signals `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` and `actions`, the `canvasProps` for `<word-document-canvas>`, the `handle` and `documentChange`, `documentError`, `dirtyChange` and `pageChange` emitters.

```html
<button [disabled]="!blocks.actions().availability.undo" (click)="blocks.actions().undo()">
	Undo
</button>
<word-document-canvas [canvasProps]="blocks.canvasProps" />
```

See [Building blocks](/building-blocks) for every field and the `actions` model.

## Cleanup

`ngOnDestroy` destroys the editor: listeners are removed, a room the binding joined is left and the element is removed. The building-block service is released through `DestroyRef`.

## Collaboration

Set `collaboration` to share the loaded document in a room and to `null` to leave; `collaboration-change` reports the state (`{ active, roomId, status, synced, people }`) and the building blocks keep it as `collaboration`. A `viewer` role locks editing (`getMode()` reads `view`). See [Collaboration](/collaboration).

## Theming

`theme` is `light`, `dark` or `auto` (follows the nearest `data-office-theme` scope, then the system). The chrome reads the shared `--office-*` tokens, so a `data-office-theme` ancestor themes the editor with the rest of the page; `themeColors` applies Word's `--dve-*` overrides on top. Theming never changes the document. See [Theming](/theming).

## Collaboration, defaults and assistant

Import from `docx-angular-viewer`: `injectWordCollaboration`, `injectWordAssistant`, `provideOfficeDefaults` and `injectOfficeDefaults`. Call the injectors in an injection context, such as a field initialiser, and pass the `viewChild` signal of the editor. Both `WordEditorComponent` and `WordEditorSignalsComponent` take the defaults.

```ts
providers: [provideOfficeDefaults(() => ({ theme: 'dark', locale: 'de' }))];

export class HostComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly sharing = injectWordCollaboration(this.editor);
	protected readonly assistant = injectWordAssistant(this.editor, () => ({ mode: 'review' }));
}
```

`state` is a signal on both. The `locale` and `theme` inputs read `undefined` until set; the editor still starts with `en` and `auto`. The rules, the modes and the limits are on [Collaboration, defaults and the assistant](/host-features).
