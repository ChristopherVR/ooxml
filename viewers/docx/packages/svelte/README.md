# docx-svelte-viewer

**Embed the Word editor in Svelte 5.** Open and save `.docx` files in the browser. Review tracked changes and comments in Print Layout, or open a legacy `.doc` or PDF.

[![npm version](https://img.shields.io/npm/v/docx-svelte-viewer.svg)](https://www.npmjs.com/package/docx-svelte-viewer)
[![license](https://img.shields.io/npm/l/docx-svelte-viewer.svg)](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/LICENSE)
[![types](https://img.shields.io/npm/types/docx-svelte-viewer.svg)](https://www.npmjs.com/package/docx-svelte-viewer)

[Live demo](https://christophervr.github.io/ooxml/docx/demo-svelte/) · [Documentation](https://christophervr.github.io/ooxml/docx/) · [Svelte guide](https://christophervr.github.io/ooxml/docx/frameworks/svelte) · [Changelog](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/packages/svelte/CHANGELOG.md) · [Report a bug](https://github.com/ChristopherVR/ooxml/issues)

[![The Word editor in use: typing a heading and a paragraph, then making the heading bold and larger and highlighting two words from the ribbon](https://raw.githubusercontent.com/ChristopherVR/ooxml/main/docs/docx/public/hero-editor.gif)](https://christophervr.github.io/ooxml/apps/word/)

<!-- product-overview -->

[Open a technical report](https://christophervr.github.io/ooxml/apps/word/?sample=technical-report) and try changing a heading or a table. The editor lays out pages as you type. You can review insertions and deletions in context, then save a Word document with its styles and revisions.

**Optional AI.** Connect your own model to the editor's document tools and review proposed changes. For files on disk, the [Word MCP server](https://www.npmjs.com/package/docx-viewer-mcp) can draft structured reports and suggest changes to individual text runs.

<!-- /product-overview -->

## Install

```bash
npm install docx-svelte-viewer
```

`svelte` ^5.0.0 is a peer dependency. The package brings `docx-core`, `ooxml-core` and `ooxml-ui` with it and re-exports the Word model API (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` and the types), so one install is all an application needs. Use one Word editor package per application: each registers the same `<docx-editor>` element.

## Quick start

```svelte
<script lang="ts">
	import WordEditor from 'docx-svelte-viewer';
	import { createDocument } from 'docx-svelte-viewer/runtime';

	let editor: ReturnType<typeof WordEditor> | undefined = $state();
	let model = $state.raw(createDocument());

	async function open(event: Event) {
		const file = (event.target as HTMLInputElement).files?.[0];
		if (file) await editor?.load(await file.arrayBuffer()); // .docx, .doc or .pdf
	}

	async function save() {
		if (!editor) return;
		const blob = await editor.save(); // always a .docx Blob
		// ...store the blob, then:
		editor.markClean();
	}
</script>

<input type="file" accept=".docx,.doc,.pdf" onchange={open} />
<button onclick={save}>Save</button>
<div class="editor">
	<WordEditor
		bind:this={editor}
		documentModel={model}
		ondocumentchange={(next) => (model = next)}
	/>
</div>

<style>
	.editor {
		height: 100vh;
	}
	.editor > :global(div) {
		height: 100%;
	}
</style>
```

The package root is the component; the JavaScript helpers (`createDocument`, `loadDocument`, `mountEditor`, the types and the building blocks) are under `docx-svelte-viewer/runtime`. The editor fills the `<div>` the component renders, so give that a height. There is no stylesheet to import: the editor styles itself inside its own shadow root. Keep the model in `$state.raw`: `$state` wraps it in a deep proxy, and the editor would take every echoed change for a new document. The editor is created by an action when the component mounts in the browser.

`load` detects the format from the bytes, never the file name: `.docx`, legacy Word 97-2003 `.doc` and PDF files open, and a `.doc` or PDF is converted to a Word document on open. `save()` always writes `.docx` and leaves the document dirty until you call `markClean()`, because only your application knows when the bytes are stored; `download(fileName?)` saves, downloads and marks it clean. A password-protected `.docx` opens through `loadDocument(bytes, { password })`; pass the result to the element's `setLoadedDocument`.

## Props

Every prop is optional.

| Prop             | What it does                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| ---------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `documentModel`  | The document to show. A different model object replaces the document.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| `readOnly`       | Viewing mode. Default `false`.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| `fileName`       | Name in the title bar, used by Save and Download. Default `Document1.docx`.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| `reviewAuthor`   | Author recorded on tracked changes and comments. Default `Author`.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| `locale`         | Interface language (see [Localisation](#localisation)). Default `en`.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| `theme`          | `light`, `dark` or `auto` (default).                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| `themeColors`    | Colour and radius overrides, applied as `--dve-*` custom properties.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| `showToolbar`    | Show the ribbon. Default `true`.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| `hiddenActions`  | Ribbon controls to hide, by stable id (`RIBBON_ACTION_IDS`).                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| `ribbonAddIns`   | Your own ribbon tabs, after Word's.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| `customization`  | `capabilities`, `ribbon.hiddenTabs` (the File tab included), extra backstage pages, context menu commands, who may resolve or delete comments (`comments`) Word's header and footer cues in Print Layout (`headerFooterCues`), who may accept or reject tracked changes (`revisions`), Track Changes kept on (`forceTrackChanges`), who is editing, whose Restrict Editing exceptions open besides those for everyone (`protectionUser`: `{ names, groups }`), and whether pictures the document links to on the web are loaded (`allowExternalContent`, off by default).                                   |
| `showThumbnails` | Page thumbnail rail (Print Layout). Default `false`.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| `readAloud`      | Read Aloud options, such as `stopOnEdit`.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| `storage`        | Your storage for File > Save and Open, instead of downloads and file pickers.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| `fileProviders`  | Cloud places in File > Open, such as OneDrive with sign-in your application supplies.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| `fonts`          | Font files you supply (`{ family, data, bold?, italic? }`, a `FontFace` or `{ family, src }`), registered before the document is laid out, used to measure and draw it, and embedded in its PDF export only when they are TrueType-outline files (`.ttf`, `.ttc`, or WOFF 1.0 wrapping one) given as `data` or as a local `data:` or `blob:` `src`. A CFF-based `.otf` (also inside WOFF), WOFF2 bytes, a damaged WOFF or one unpacking past 64 MiB, a `FontFace` and a remote `src` are drawn on screen only; the PDF uses a standard font instead and lists it in the export report's `substitutedFonts`. |
| `collaboration`  | Share the document in a room while set; `null` leaves.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |

`bind:this` gives the component's exports: `load(bytes)`, `save()`, `download(fileName?)`, `markClean()`, `openCloudFile(file)`, `setLiveEnabled(isEnabled)`, the live `element` (the `<docx-editor>`) and `dirty`, and the lifecycle members `getPage()`, `getPageCount()`, `goToPage(page)`, `nextPage()`, `previousPage()`, `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()`, `undo()`, `redo()`, `canUndo()`, `canRedo()`, `getSelection()`, `getMode()`, `setMode('edit' | 'view')`, `getView()` and `setView(view)` (see [the handle](https://christophervr.github.io/ooxml/docx/bindings#the-imperative-handle)).

`collaboration`, `customization`, `storage` and `fileProviders` are forwarded when the object changes (and `fonts` when its entries change), so keep them in `$state.raw` or a constant. Passing back the model from `ondocumentchange` does not reset the editor; a different model object replaces the document, so never change a model in place.

The [bindings guide](https://christophervr.github.io/ooxml/docx/bindings) has every prop, its default and how it is forwarded.

## Events

Events are lower-case callback props:

| Event                   | When it fires                                                                                                                                                                                                             |
| ----------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `ondocumentchange`      | The document was edited; receives the new `DocumentModel`.                                                                                                                                                                |
| `ondirtychange`         | Unsaved changes appeared or were cleared.                                                                                                                                                                                 |
| `ondocumenterror`       | A load or save failed (an `Error`).                                                                                                                                                                                       |
| `ondocumentwarning`     | A non-fatal notice, such as content that could not be laid out faithfully. The editor shows what was left out of a co-author's content in a bar; call `event.preventDefault()` (the second argument) to show it yourself. |
| `onfilecommand`         | A File command (new, open, save, saveAs, export, exportText, print, share) is about to run. Cancelable: call `event.preventDefault()` to handle it yourself.                                                              |
| `onreadonlychange`      | Editing or Viewing changed (`readOnly`, `detail`).                                                                                                                                                                        |
| `onpagechange`          | The current page or page count changed.                                                                                                                                                                                   |
| `onribbonaction`        | A ribbon control was used.                                                                                                                                                                                                |
| `onribboncustomize`     | The user changed the shown commands (File > Customize Ribbon); persist the ids.                                                                                                                                           |
| `onribbonaddin`         | A command on one of your `ribbonAddIns` tabs was chosen.                                                                                                                                                                  |
| `oncollaborationchange` | Sharing started, stopped or reconnected, or the people in the room changed.                                                                                                                                               |
| `ondocumentload`        | A document is shown and ready (`{ model, fileName, source }`): loaded, opened from a cloud place or assigned. Read the page count, zoom or selection here.                                                                |
| `onlivestatus`          | Live changes started, or their state changed (AutoSave).                                                                                                                                                                  |
| `onzoomchange`          | The zoom changed, in percent.                                                                                                                                                                                             |
| `onmodechange`          | The editing mode (`edit` or `view`) or the document view (Print Layout, Draft...) changed (`{ mode, view }`).                                                                                                             |
| `onready`               | Once, right after the editor is mounted, with the handle.                                                                                                                                                                 |
| `onload`                | The shared name of `ondocumentload`.                                                                                                                                                                                      |
| `onerror`               | The shared name of `ondocumenterror`.                                                                                                                                                                                     |

If you mirror `readOnly` from `onreadonlychange`, store `detail.hostReadOnly`, so a viewer role in a shared room never becomes your own setting.

## Reactive state

The component exports `getState()`, a store of the editor's state (`dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration`, `loading` and `fileName`). With runes, `docx-svelte-viewer/runes` has `useWordEditorState(() => element)` (its `current` is reactive) and `useViewerBuildingBlocks(() => options)`.

```svelte
<script lang="ts">
	import WordEditor from 'docx-svelte-viewer';
	import { useWordEditorState } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor> | undefined = $state();
	const state = useWordEditorState(() => editor?.element);
</script>

<WordEditor bind:this={editor} />
<span>{state.current?.dirty ? 'Unsaved' : 'Saved'}</span>
```

## Your own editor UI

To draw only the controls you need, in your own design system, use the building blocks instead of the whole editor. `createViewerBuildingBlocks(options)` from `docx-svelte-viewer/runtime` returns canvas props for the `documentCanvas` action and flat toolbar, navigation and status props for the optional components `docx-svelte-viewer/DocumentCanvas`, `/Toolbar`, `/PageNavigation` and `/StatusBar`. The state also carries `dirty`, `selection`, `collaboration` and `actions` (with `actions.availability` for your buttons' disabled state). The surface is read-only until you pass `canEdit: true`; a read-only surface still allows selection, keyboard navigation and copy. See [Building blocks](https://christophervr.github.io/ooxml/docx/building-blocks).

## Theming

`theme` sets `light`, `dark` or `auto` (the default, which follows the nearest `data-office-theme` scope and then the operating system). The chrome uses the shared `--office-*` tokens (`--office-accent`, `--office-background`, `--office-surface`, `--office-foreground`, `--office-border` and others), so setting `data-office-theme` and those tokens on an ancestor themes the editor together with the rest of your page. `themeColors` still applies Word's own `--dve-*` overrides, which win over the shared tokens. The page stays white, as in Word, unless you set `--office-paper` or `--dve-page-color`. Theming never changes the document's own formatting. See [Theming](https://christophervr.github.io/ooxml/docx/theming).

## Localisation

The interface is in English (`en`), French (`fr`), German (`de`), Spanish (`es`), Simplified Chinese (`zh-CN`), Japanese (`ja`) and Korean (`ko`). Set `locale` to one of them, or to a tag such as `de-DE` that maps to one; anything else falls back to English. Document content is never translated.

## Collaboration, defaults and assistant

The main entry exports `setOfficeDefaults` (call it while a component initialises). The hooks are in `docx-svelte-viewer/runes`: `useWordCollaboration` and `useWordAssistant` take a getter for the element.

```svelte
<script lang="ts">
	import WordEditor, { setOfficeDefaults } from 'docx-svelte-viewer';
	import { useWordCollaboration, useWordAssistant } from 'docx-svelte-viewer/runes';
	setOfficeDefaults({ theme: 'dark', locale: 'de' });
	let editor: ReturnType<typeof WordEditor> | undefined = $state();
	const sharing = useWordCollaboration(() => editor?.element);
	const assistant = useWordAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

<WordEditor bind:this={editor} />
```

The rules, the modes and the limits are in the [features guide](https://christophervr.github.io/ooxml/docx/host-features).

## Status and limits

Word is **Stable** under the [stability policy](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/stability.md): a semver-stable API, the [preservation guarantee](https://christophervr.github.io/ooxml/docx/preservation) (an unchanged document saves as its original bytes, supported edits keep the parts the model does not cover, and an edit that cannot be saved safely is refused) and saved files checked in desktop Word. Stable is not a claim of Word parity or of a lossless round trip. Unsupported content is reported in File > Info and kept on save where the editor can keep it.

- Pagination, line breaking and table AutoFit are the editor's own and approximate Word's, so pages can break differently; there is no kerning or complex-script shaping.
- Right-to-left runs are not reordered by the bidirectional algorithm, and the interface has no right-to-left locale.
- A legacy `.doc` is converted to `.docx` on open, without revision marks, form-field data, macros, document protection and some drawings.
- Collaboration covers the body and comments; headers, footers and notes are incomplete, and table commands are off while sharing.
- The Draw and Equation tabs are missing, and SmartArt that is inserted or edited is drawn with an approximate layout until Word lays it out again.

The full list is in the [support roadmap](https://christophervr.github.io/ooxml/docx/parity-roadmap) and the [parity checklist](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-checklist.md).

## Privacy and network use

By default the editor opens, renders, edits and saves documents on the device and sends nothing to a third party: linked pictures are not fetched unless you set `customization.allowExternalContent: true` (their servers then see that the document was opened), linked data is not refreshed, and fonts come from the device and the file. Nothing collects analytics or telemetry. The `googleFonts`, `mailMergeDataSource`, `emailProvider` and `wordDesignPreferences` settings below are properties of the `<docx-editor>` element, which the component's `element` export gives you.

- **Fonts.** Files you pass in `fonts` are registered in the page only; nothing is fetched except a `src` URL you name. Missing fonts are requested from Google Fonts (`fonts.googleapis.com`, `fonts.gstatic.com`), or a mirror you choose, only when you set the element's `googleFonts` property (for example `{ baseUrl: 'https://fonts.googleapis.com/css2' }`) or the reader turns on "Download fonts that are not installed or embedded (Google Fonts)" in File > Options > Trust Center, which is off by default. A value you set locks that toggle, and `false` sends nothing. Only the names of public catalogue fonts the document uses and the device lacks are sent, never the file, its text or other font names.
- **Proofing services (only those you pass).** A service in `customization.proofing` gets text when the reader starts Spelling, Thesaurus or Translate. With `asYouType: true` its `spelling` and `grammar` also get the words and paragraphs of the open document while the reader types; they can turn that off in File > Options > Proofing, and nothing is sent from a read-only or protected document. It is off by default.
- **Mail merge.** `mailMergeDataSource.read()` is called only after the user chooses **Use host recipients**. An `emailProvider.send()` you supply receives each recipient, subject, body and any attachment only after the user confirms **Send messages**; without one, the user can open plain-text drafts in their own mail app. Set `emailProvider` to `false` to turn off both. See [mail merge](https://github.com/ChristopherVR/ooxml/blob/main/docs/docx/dev/mail-merge.md).
- **Collaboration.** While `collaboration` is set, the document, its bibliography sources and inserted files (pictures, 3D models, objects) go to the room's peers over the transport your application provides. Set it to `null` to keep edits local.
- **Same-origin code.** The Design tab, Mailings, equations, Arrange commands and the theme codec load bundled code from your app's own origin when used; those requests carry only the asset URL.
- **On the device.** The Trust Center font choice (`ooxml.docx.allowFontDownloads`) and the Wrap Text default (`ooxml-word-drawing-wrap.picture`, `.shape`) stay in localStorage. A `wordDesignPreferences` store, if you assign one to the element, keeps the default design and named colour and font schemes; clear the property to stop.
- Hyperlinks open only when the reader follows them, and Screenshot uses the browser's own picker and embeds the capture locally.

See [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md#word-excel-and-visio) for every request.

## Browser support

The last two major versions of Chrome, Edge, Firefox and Safari, with Safari 16.4 at least (see [browser support](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/browser-support.md)). Svelte 5. Node.js 22.3 or newer for builds and tests; the editor itself runs in the browser.

## Documentation and demos

- [Documentation](https://christophervr.github.io/ooxml/docx/), the [Svelte guide](https://christophervr.github.io/ooxml/docx/frameworks/svelte) and the [live demo](https://christophervr.github.io/ooxml/docx/demo-svelte/). Sample files to try: https://christophervr.github.io/ooxml/samples/
- The same editor for other frameworks: [`docx-react-viewer`](https://www.npmjs.com/package/docx-react-viewer) (React), [`docx-vue-viewer`](https://www.npmjs.com/package/docx-vue-viewer) (Vue), [`docx-angular-viewer`](https://www.npmjs.com/package/docx-angular-viewer) (Angular), [`docx-solid-viewer`](https://www.npmjs.com/package/docx-solid-viewer) (Solid), [`docx-vanilla-viewer`](https://www.npmjs.com/package/docx-vanilla-viewer) (Vanilla JS).
- [`docx-core`](https://www.npmjs.com/package/docx-core) (the Word model on its own, for Node and headless use) and [`docx-viewer-mcp`](https://www.npmjs.com/package/docx-viewer-mcp) (Word tools for AI assistants over MCP).
- Part of the [ooxml repository](https://github.com/ChristopherVR/ooxml#readme), which also has Excel, PowerPoint, Visio and OpenTeams editors.

## License

[Apache-2.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/LICENSE). See [NOTICE](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/NOTICE) for attributions.
