# visio-angular-viewer

**Embed the Visio viewer and editor in Angular.** Explore `.vsdx` drawings, edit shape labels and save the drawing in the browser.

[![npm version](https://img.shields.io/npm/v/visio-angular-viewer.svg)](https://www.npmjs.com/package/visio-angular-viewer)
[![license](https://img.shields.io/npm/l/visio-angular-viewer.svg)](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/LICENSE)
[![types](https://img.shields.io/npm/types/visio-angular-viewer.svg)](https://www.npmjs.com/package/visio-angular-viewer)

[Live demo](https://christophervr.github.io/ooxml/visio/demo-angular/) · [Documentation](https://christophervr.github.io/ooxml/visio/) · [Angular guide](https://christophervr.github.io/ooxml/visio/frameworks/angular) · [Changelog](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/packages/angular/CHANGELOG.md) · [Report a bug](https://github.com/ChristopherVR/ooxml/issues)

[![The Visio editor in use: selecting a shape in a cross-functional flowchart, zooming in, scrolling and opening another page](https://raw.githubusercontent.com/ChristopherVR/ooxml/main/docs/visio/public/hero-viewer.gif)](https://christophervr.github.io/ooxml/apps/visio/?sample=order-to-delivery-flowchart)

<!-- product-overview -->

[Open an order flowchart](https://christophervr.github.io/ooxml/apps/visio/?sample=order-to-delivery-flowchart) and follow a connector between steps. Inspect a shape's data, switch pages and edit supported labels in place. Use read-only mode when people just need to explore the drawing.

**Optional AI.** Give your model access to page and shape identifiers so a proposed change names the right step. For files on disk, the [Visio MCP server](https://www.npmjs.com/package/visio-viewer-mcp) can draft a linear process with connected shapes and apply supported text and geometry changes.

<!-- /product-overview -->

## Install

```bash
npm install visio-angular-viewer
```

Peer dependency: `@angular/core` `^21.0.0 || ^22.0.0`. The package bundles the shared `<visio-viewer>` element, the Angular adapter and both browser workers, re-exports the [`visio-core`](https://www.npmjs.com/package/visio-core) document API, and installs `ooxml-core`, `ooxml-ui`, `visio-core` and `emf-converter` for you. There is no stylesheet to import: the element carries its own styles.

## Quick start

```ts
import { Component } from '@angular/core';
import { VisioViewerComponent } from 'visio-angular-viewer';

@Component({
	selector: 'app-diagram',
	standalone: true,
	imports: [VisioViewerComponent],
	template: `
		<input type="file" accept=".vsdx" (change)="open($event, viewer)" />
		<button (click)="save(viewer)">Save</button>
		<visio-viewer-host #viewer [showToolbar]="true" style="display: block; height: 600px" />
	`,
})
export class DiagramComponent {
	async open(event: Event, viewer: VisioViewerComponent) {
		const file = (event.target as HTMLInputElement).files?.[0];
		if (file) await viewer.load(file);
	}

	save(viewer: VisioViewerComponent) {
		const { bytes } = viewer.exportVsdx();
		const url = URL.createObjectURL(new Blob([bytes.slice()]));
		Object.assign(document.createElement('a'), { href: url, download: 'drawing.vsdx' }).click();
		URL.revokeObjectURL(url);
		viewer.controller.markClean();
	}
}
```

Give the host `display: block` and a height. `load()` takes a `File`, `Blob`, `Uint8Array` or `ArrayBuffer`; the `document` input takes an already parsed `VisioDocument`, not a URL. Importing the package on the server is safe; the viewer mounts in the browser after the view initialises and parses in a worker with a time limit.

## Props

`VisioViewerComponent` (selector `visio-viewer-host`) takes each viewer property as an `@Input()` field (assignable in code) and emits `EventEmitter` outputs (RxJS-pipeable); `ngOnChanges` forwards changes. `VisioViewerSignalsComponent` (selector `visio-viewer-signals`) is the same viewer written with signals: signal `input()`s, read in code by calling them, and `output()`s. Template bindings and `ComponentRef.setInput` work the same on both. Omitted inputs keep the viewer's current state, so a change detection pass never undoes a load or the user's zoom.

| Input           | What it does                                                                                       |
| --------------- | -------------------------------------------------------------------------------------------------- |
| `document`      | A parsed `VisioDocument` to show, or `null` to clear.                                              |
| `pageIndex`     | The zero-based page to show.                                                                       |
| `zoom`          | The zoom, where `1` is 100%.                                                                       |
| `showToolbar`   | Shows or hides the ribbon.                                                                         |
| `canEdit`       | Editing permission; the viewer is editable unless you pass `false`.                                |
| `readOnly`      | `true` makes the drawing read-only and wins over `canEdit`.                                        |
| `locale`        | Interface language, such as `fr` or `zh-CN`. Empty follows File > Options, `lang` and the browser. |
| `customization` | Capabilities, hidden ribbon tabs, host File tab pages and context menu commands.                   |
| `storage`       | Host-owned Save, Open and AutoRecover instead of downloads and IndexedDB.                          |
| `fileProviders` | Cloud places for File > Open, such as OneDrive.                                                    |
| `collaboration` | Shares the open drawing in a room while set; `null` leaves it.                                     |
| `ribbonAddIns`  | Tabs your app adds after Help, as an Office add-in does.                                           |
| `fonts`         | Font files your app supplies: drawn, printed and embedded in PDF (see Privacy below).              |
| `theme`         | `'light'`, `'dark'` or `'auto'` (default): this viewer's own Office theme.                         |
| `themeColors`   | `--vv-*` colour overrides, such as `{ accent: '#0f6cbd' }`.                                        |
| `events`        | The event callback map; the same events are also outputs (see [Events](#events)).                  |

The component instance is the handle; get it with a template variable or `@ViewChild(VisioViewerComponent)`:

- `load(source)`, `createBlankDrawing(options?)`, `openCloudFile(file)`: open bytes, start a blank drawing, open a cloud file.
- `setLiveEnabled(isEnabled)`: turn AutoSave on or off for a drawing whose storage offers live changes.
- `exportVsdx()`: returns `{ bytes, dirty, diagnostics }`; after saving the bytes, call `controller.markClean()`.
- `exportSvg(options?)`, `createPrintSnapshot(options?)`: static SVG of the current page and frozen print-ready pages.
- `applyEdits(edits)`, `replacePlainText(pageId, shapeId, text)`, `undo()`, `redo()`, `cancelEdit()`: core-validated edits, one undo step each.
- `selectShapes(shapes)`, `selectAll()`, `clearSelection()`, `copySelection()`, `cutSelection()`, `pasteSelection()`, `duplicateSelection()`: selection and the shape clipboard (clipboard calls need a user gesture).
- `fit()`, `setLayerVisibility(pageId, layerId, visible)`, `resetLayerVisibility(pageId?)`: view.
- `controller`, `element`: the state controller and the `<visio-viewer>` element (element-only members such as `googleFonts` live there; host font files are the `fonts` input above, and the element's `pdfFonts` is a deprecated PDF-only alias of it).

Handle calls reject before the view initialises and after the component is destroyed. Full reference: [viewer API](https://christophervr.github.io/ooxml/visio/api) and [bindings](https://christophervr.github.io/ooxml/visio/bindings).

## Events

Each event is an `@Output()` in camel case, and the `events` input takes the whole callback map too. Outputs only report: to cancel a File command, return `false` from `events['file-command']`.

```html
<visio-viewer-host
	[document]="diagram"
	(documentChange)="dirty = $event.dirty"
	(documentError)="report($event)"
/>
```

| Output                  | Payload                                                                              |
| ----------------------- | ------------------------------------------------------------------------------------ |
| `(documentChange)`      | `{ document, dirty, kind }`, with `kind` `edit`, `undo`, `redo`, `remote` or `save`. |
| `(documentLoad)`        | The loaded `VisioDocument`.                                                          |
| `(dirtyChange)`         | `true` when unsaved changes appear, `false` once saved.                              |
| `(modeChange)`          | `'edit'` or `'view'`: the drawing became editable or read-only.                      |
| `(documentError)`       | An `Error`, with its message in the viewer's language.                               |
| `(selectionChange)`     | Every selected shape, in order; `(shapeSelect)` gives the primary one, or `null`.    |
| `(pageChange)`          | The new page index.                                                                  |
| `(zoomChange)`          | The new zoom, once per zoom gesture.                                                 |
| `(fileCommand)`         | New, Open, Save or Share is about to run (cancel through `events`).                  |
| `(collaborationChange)` | Sharing started, stopped, or its status, sync or people changed.                     |
| `(liveStatus)`          | What AutoSave does with a drawing whose storage offers live changes.                 |
| `(ribbonAddIn)`         | A command of one of your `ribbonAddIns` tabs was chosen.                             |

Outputs are `EventEmitter`s on `VisioViewerComponent` and `output()`s on `VisioViewerSignalsComponent`. `(ready)` emits the handle once the view has initialised; with `documentLoad`, `documentError`, `dirtyChange`, `modeChange`, `zoomChange` and `selectionChange` these are the standard lifecycle callbacks every OOXML viewer binding offers.

On both components `viewer.handle` is the handle as one object, and `viewer.state()` reads a read-only signal of the live viewer state (page, zoom, selection, search, edit and undo state), `null` until the view initialises.

## Your own UI

To lay out your own window instead of mounting the whole viewer, provide the `ViewerBuildingBlocks` service in your component's `providers` (or wrap the parts in `visio-building-blocks`); it, or `createViewerBuildingBlocks()` inside an injection context, exposes signals for the flat `toolbarProps`, `mode`, `loading`, `error` and `markClean()`, used with the standalone `visio-diagram-canvas`, `visio-diagram-toolbar`, `visio-page-navigation`, `visio-diagram-inspector` and `visio-shapes-pane` components. `toolbarProps.actions` says, for every action, whether it can run now and a failure code when not (`not-ready`, `read-only`, `no-selection` and so on), and `onDirtyChange` and `onModeChange` report transitions. They are read-only until you pass `canEdit: true`. See [building blocks](https://christophervr.github.io/ooxml/visio/building-blocks).

## Collaboration, defaults and assistant

`visio-angular-viewer` exports `injectVisioCollaboration(viewer)`, which returns a `state` signal with `join`, `leave` and `reconnect`; `injectVisioAssistant(viewer, options)`, which gives your own assistant `describe`, `call`, `approve` and `reject`; and `provideOfficeDefaults(source)` with `injectOfficeDefaults()`, which set one theme, colour set and locale for the page's Office components. Call the inject functions in an injection context, such as a field initialiser. The assistant makes no network request and the package ships no chat panel.

```ts
import { Component, viewChild } from '@angular/core';
import { VisioViewerComponent, injectVisioCollaboration } from 'visio-angular-viewer';

@Component({
	selector: 'app-sharing',
	imports: [VisioViewerComponent],
	template: `<button (click)="sharing.join({ roomId: 'plan' })">
			Share ({{ sharing.state().status }})
		</button>
		<visio-viewer-host style="display: block; height: 600px" />`,
})
export class SharingComponent {
	readonly viewer = viewChild.required(VisioViewerComponent);
	readonly sharing = injectVisioCollaboration(this.viewer);
}
```

See [collaboration, defaults and the assistant](https://christophervr.github.io/ooxml/visio/host-features) for the rules, the modes and the limits.

## Theming

The viewer follows the shared `--office-*` tokens (`--office-accent`, `--office-background`, `--office-foreground` and the rest) set on `:root`, a container or the element. It is light by default and dark when the system prefers it; `data-office-theme="light"` or `"dark"` on the document root forces one. `--vv-*` tokens restyle this viewer alone. To theme one viewer from code, pass `theme` (`'light'`, `'dark'` or `'auto'`, a scoped `data-office-theme`) and `themeColors` (inline `--vv-*` overrides); neither touches the drawing. See [theming](https://christophervr.github.io/ooxml/visio/theming).

## Localisation

The interface ships in English, German, Spanish, French, Simplified Chinese, Japanese and Korean. Set `locale` (for example `de` or `zh-CN`); left empty, the viewer uses the language chosen in File > Options, then the `lang` attribute, the page's language and the browser's. Diagram content is never translated.

## Status and limits

Visio is **Stable** under the [stability policy](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/stability.md): a frozen public API under semver, a [preservation guarantee](https://christophervr.github.io/ooxml/visio/preservation) and native Microsoft Visio 16 save and reopen checks. It does not match Microsoft Visio feature for feature.

- Untouched package parts are kept byte for byte and edited parts semantically; unsupported edits are refused with a diagnostic rather than dropped.
- There is no general ShapeSheet recalculation: only the bounded dependencies of admitted edits are recomputed, and other edits are refused.
- Most EMF records, EMF+, WMF and OLE objects, VDX editing and legacy binary stencils are not supported; legacy `.vsd` opens as a read-only preview.
- Visio's connector routing and Re-Layout are partial, and native visual equivalence is not established.

See the [capability ledger](https://christophervr.github.io/ooxml/visio/parity) and the [parity checklist](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-checklist.md).

## Privacy and network use

Drawings open, render, edit and save on the device; nothing is uploaded and nothing collects analytics or telemetry. Linked pictures are not fetched, and data record sets and linked chart data are never refreshed.

- **Fonts:** off by default. Set the element's `googleFonts` to `{ baseUrl: 'https://fonts.googleapis.com/css2' }` (or your own mirror) to download missing public catalogue fonts, or to `false` to keep them off; left unset, the reader's File > Options > Trust Center toggle "Download fonts that are not installed or embedded" decides. Only family names and font files are requested, never the file or its text.
- **Host fonts:** the `fonts` input registers font files your app supplies (`{ family, data }` bytes, `{ family, src }` URLs you serve, or `FontFace`s) in the page while the viewer is mounted; it fetches nothing except a URL you name and stores nothing. File > Export > PDF embeds the byte entries.
- **Bundled code:** the TIFF decoder, equation renderer, embedded chart and metafile readers and stencil tools load from your own origin when a drawing or command needs them, carrying only the asset URL.
- **Sharing:** nothing leaves the browser unless the host sets `collaboration` with a server, provider or session, or the reader types a server URL in File > Share; without one, File > Share connects windows of the same browser only.
- **Storage:** OneDrive and other cloud places are used only when your app passes `fileProviders` or `storage`. On the device the viewer keeps preferences in localStorage (`ooxml-visio-options`, saved shapes) and, once the reader turns AutoRecover on, recovery copies in IndexedDB (`ooxml-visio-recovery`) unless `storage` provides its own.
- **Links:** hyperlinks open only when the reader follows them.

See [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md#word-excel-and-visio).

## Browser support

The last two major versions of Chrome, Edge, Firefox and Safari, and Safari 16.4 at least ([browser support](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/browser-support.md)). Angular 21 or 22. Node.js 22.3 or newer for builds, tests and server rendering.

## Documentation and demos

- [Documentation](https://christophervr.github.io/ooxml/visio/), the [Angular guide](https://christophervr.github.io/ooxml/visio/frameworks/angular) and the [Angular demo](https://christophervr.github.io/ooxml/visio/demo-angular/).
- The same viewer for other frameworks: [React](https://www.npmjs.com/package/visio-react-viewer), [Vue](https://www.npmjs.com/package/visio-vue-viewer), [Svelte](https://www.npmjs.com/package/visio-svelte-viewer), [Solid](https://www.npmjs.com/package/visio-solid-viewer) and [vanilla JavaScript](https://www.npmjs.com/package/visio-vanilla-viewer).
- Headless and agent packages: [`visio-core`](https://www.npmjs.com/package/visio-core) (the DOM-free document API) and [`visio-viewer-mcp`](https://www.npmjs.com/package/visio-viewer-mcp) (MCP tools).
- Source: the [ooxml repository](https://github.com/ChristopherVR/ooxml/tree/main/viewers/visio#readme).

## License

[Apache-2.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/LICENSE). See [NOTICE](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/NOTICE) for attributions.
