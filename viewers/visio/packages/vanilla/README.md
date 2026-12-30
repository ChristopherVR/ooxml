# visio-vanilla-viewer

**Embed the Visio viewer and editor in plain JavaScript.** Explore `.vsdx` drawings, edit shape labels and save the drawing in the browser.

[![npm version](https://img.shields.io/npm/v/visio-vanilla-viewer.svg)](https://www.npmjs.com/package/visio-vanilla-viewer)
[![license](https://img.shields.io/npm/l/visio-vanilla-viewer.svg)](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/LICENSE)
[![types](https://img.shields.io/npm/types/visio-vanilla-viewer.svg)](https://www.npmjs.com/package/visio-vanilla-viewer)

[Live demo](https://christophervr.github.io/ooxml/visio/demo/) · [Documentation](https://christophervr.github.io/ooxml/visio/) · [Vanilla guide](https://christophervr.github.io/ooxml/visio/frameworks/vanilla) · [Changelog](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/packages/vanilla/CHANGELOG.md) · [Report a bug](https://github.com/ChristopherVR/ooxml/issues)

[![The Visio editor in use: selecting a shape in a cross-functional flowchart, zooming in, scrolling and opening another page](https://raw.githubusercontent.com/ChristopherVR/ooxml/main/docs/visio/public/hero-viewer.gif)](https://christophervr.github.io/ooxml/apps/visio/?sample=order-to-delivery-flowchart)

<!-- product-overview -->

[Open an order flowchart](https://christophervr.github.io/ooxml/apps/visio/?sample=order-to-delivery-flowchart) and follow a connector between steps. Inspect a shape's data, switch pages and edit supported labels in place. Use read-only mode when people just need to explore the drawing.

**Optional AI.** Give your model access to page and shape identifiers so a proposed change names the right step. For files on disk, the [Visio MCP server](https://www.npmjs.com/package/visio-viewer-mcp) can draft a linear process with connected shapes and apply supported text and geometry changes.

<!-- /product-overview -->

## Install

```bash
npm install visio-vanilla-viewer
```

No peer dependencies. The package bundles the shared `<visio-viewer>` element and both browser workers, re-exports the [`visio-core`](https://www.npmjs.com/package/visio-core) document API, and installs `ooxml-core`, `ooxml-ui`, `visio-core` and `emf-converter` for you. It is an ES module for a bundler such as Vite. There is no stylesheet to import: the element carries its own styles.

## Quick start

```js
import { createVisioViewer } from 'visio-vanilla-viewer';

const host = document.querySelector('#diagram'); // give it a height, e.g. 600px
const viewer = createVisioViewer(host, {
	showToolbar: true,
	onDirtyChange: (dirty) => (document.querySelector('#save').disabled = !dirty),
	onError: (error) => console.error(error),
});

document.querySelector('#open').addEventListener('change', async (event) => {
	const file = event.target.files?.[0];
	if (file) await viewer.load(file);
});

document.querySelector('#save').addEventListener('click', () => {
	const { bytes } = viewer.exportVsdx();
	const url = URL.createObjectURL(new Blob([bytes]));
	Object.assign(document.createElement('a'), { href: url, download: 'drawing.vsdx' }).click();
	URL.revokeObjectURL(url);
	viewer.controller.markClean();
});

// Call viewer.destroy() when the host is removed.
```

Give the host a height. `load()` takes a `File`, `Blob`, `Uint8Array` or `ArrayBuffer`; the `document` option takes an already parsed `VisioDocument`, not a URL. Importing the package on the server is safe; the viewer mounts in the browser and parses in a worker with a time limit.

## Options

`createVisioViewer(host, options)` creates a `<visio-viewer>` inside `host` and returns a controller object. `viewer.update(options)` applies a partial change later; omitted options keep the viewer's current state. Besides the properties below it takes the `events` map and the callback slots `onReady`, `onLoad`, `onError`, `onDirtyChange`, `onModeChange`, `onPageChange`, `onZoomChange` and `onSelectionChange`. `mountViewer(host, options)`, the lower-level binding the framework packages share, is still exported.

| Option          | What it does                                                                                       |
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
| `events`        | The event callback map (see [Events](#events)).                                                    |

`mountViewer` returns the handle, plus `update(options)`, `destroy()` (idempotent) and `createFromTemplate(template)`:

- `load(source)`, `createBlankDrawing(options?)`, `openCloudFile(file)`: open bytes, start a blank drawing, open a cloud file.
- `setLiveEnabled(isEnabled)`: turn AutoSave on or off for a drawing whose storage offers live changes.
- `exportVsdx()`: returns `{ bytes, dirty, diagnostics }`; after saving the bytes, call `controller.markClean()`.
- `exportSvg(options?)`, `createPrintSnapshot(options?)`: static SVG of the current page and frozen print-ready pages.
- `applyEdits(edits)`, `replacePlainText(pageId, shapeId, text)`, `undo()`, `redo()`, `cancelEdit()`: core-validated edits, one undo step each.
- `selectShapes(shapes)`, `selectAll()`, `clearSelection()`, `copySelection()`, `cutSelection()`, `pasteSelection()`, `duplicateSelection()`: selection and the shape clipboard (clipboard calls need a user gesture).
- `fit()`, `setLayerVisibility(pageId, layerId, visible)`, `resetLayerVisibility(pageId?)`: view.
- `controller`, `element`: the state controller and the `<visio-viewer>` element (element-only members such as `googleFonts` live there; host font files are the `fonts` option above, and the element's `pdfFonts` is a deprecated PDF-only alias of it).

Calls reject once the viewer is destroyed. To use the element directly instead, call `registerVisioViewer()` once and create `<visio-viewer>` yourself; importing the package does not register it. Full reference: [viewer API](https://christophervr.github.io/ooxml/visio/api) and [bindings](https://christophervr.github.io/ooxml/visio/bindings).

## Events

Events arrive through the `events` option, in `mountViewer` or a later `update()`, keyed by event name. Return `false` from `file-command` to cancel the command and handle it yourself.

```js
viewer.update({
	events: {
		'document-change': ({ dirty }) => setDirty(dirty),
		'document-error': (error) => report(error),
		'file-command': ({ command }) => command !== 'new',
	},
});
```

| Event                  | Payload                                                                              |
| ---------------------- | ------------------------------------------------------------------------------------ |
| `document-change`      | `{ document, dirty, kind }`, with `kind` `edit`, `undo`, `redo`, `remote` or `save`. |
| `document-load`        | The loaded `VisioDocument`.                                                          |
| `dirty-change`         | `true` when unsaved changes appear, `false` once saved.                              |
| `mode-change`          | `'edit'` or `'view'`: the drawing became editable or read-only.                      |
| `document-error`       | An `Error`, with its message in the viewer's language.                               |
| `selection-change`     | Every selected shape, in order; `shape-select` gives the primary one, or `null`.     |
| `page-change`          | The new page index.                                                                  |
| `zoom-change`          | The new zoom, once per zoom gesture.                                                 |
| `file-command`         | New, Open, Save or Share is about to run; cancelable.                                |
| `collaboration-change` | Sharing started, stopped, or its status, sync or people changed.                     |
| `live-status`          | What AutoSave does with a drawing whose storage offers live changes.                 |
| `office-ribbon-add-in` | A command of one of your `ribbonAddIns` tabs was chosen.                             |

`viewer.getState()` returns the live viewer state (page, zoom, selection, search, edit and undo state), `null` once destroyed, and `viewer.subscribe(listener)` reports every change and returns its unsubscribe function. `viewer.on(event, listener)` listens to one event the same way. `setTheme(theme, colors?)`, `setLocale(locale)`, `setEditable(canEdit)` and `setReadOnly(readOnly)` are shorthands for `update()`, and `destroy()` is idempotent (`viewer.destroyed` tells you it ran); every handle member throws once destroyed.

## Your own UI

To lay out your own window instead of mounting the whole viewer, `createViewerBuildingBlocks` returns the flat `toolbarProps`, `mode`, `loading`, `error` and `markClean()`, with `mountCanvas`, `mountToolbar`, `mountPageNavigation`, `mountInspector` and `mountShapes` to place each part in your own markup. `toolbarProps.actions` says, for every action, whether it can run now and a failure code when not (`not-ready`, `read-only`, `no-selection` and so on), and `onDirtyChange` and `onModeChange` report transitions. They are read-only until you pass `canEdit: true`. See [building blocks](https://christophervr.github.io/ooxml/visio/building-blocks).

## Collaboration, defaults and assistant

`visio-vanilla-viewer` exports `createVisioCollaboration()` and `createVisioAssistant(options?)`. Each returns a controller with `follow(target)`, `subscribe`, `getSnapshot` and `release`, plus the commands. `follow` takes a `createVisioViewer` result or a `<visio-viewer>` element. There is no defaults provider: set `theme`, `themeColors` and `locale` on each viewer. The assistant makes no network request and the package ships no chat panel.

```js
import { createVisioCollaboration, createVisioViewer } from 'visio-vanilla-viewer';

const viewer = createVisioViewer(document.querySelector('#diagram'));
const sharing = createVisioCollaboration();
sharing.follow(viewer);
sharing.subscribe(() => console.log(sharing.getSnapshot().status));
sharing.join({ roomId: 'plan' });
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
- **Host fonts:** the `fonts` option registers font files your app supplies (`{ family, data }` bytes, `{ family, src }` URLs you serve, or `FontFace`s) in the page while the viewer is mounted; it fetches nothing except a URL you name and stores nothing. File > Export > PDF embeds the byte entries.
- **Bundled code:** the TIFF decoder, equation renderer, embedded chart and metafile readers and stencil tools load from your own origin when a drawing or command needs them, carrying only the asset URL.
- **Sharing:** nothing leaves the browser unless the host sets `collaboration` with a server, provider or session, or the reader types a server URL in File > Share; without one, File > Share connects windows of the same browser only.
- **Storage:** OneDrive and other cloud places are used only when your app passes `fileProviders` or `storage`. On the device the viewer keeps preferences in localStorage (`ooxml-visio-options`, saved shapes) and, once the reader turns AutoRecover on, recovery copies in IndexedDB (`ooxml-visio-recovery`) unless `storage` provides its own.
- **Links:** hyperlinks open only when the reader follows them.

See [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md#word-excel-and-visio).

## Browser support

The last two major versions of Chrome, Edge, Firefox and Safari, and Safari 16.4 at least ([browser support](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/browser-support.md)). No framework required. Node.js 22.3 or newer for builds and tests.

## Documentation and demos

- [Documentation](https://christophervr.github.io/ooxml/visio/), the [Vanilla guide](https://christophervr.github.io/ooxml/visio/frameworks/vanilla) and the [Vanilla demo](https://christophervr.github.io/ooxml/visio/demo/).
- The same viewer for other frameworks: [React](https://www.npmjs.com/package/visio-react-viewer), [Vue](https://www.npmjs.com/package/visio-vue-viewer), [Angular](https://www.npmjs.com/package/visio-angular-viewer), [Svelte](https://www.npmjs.com/package/visio-svelte-viewer) and [Solid](https://www.npmjs.com/package/visio-solid-viewer).
- Headless and agent packages: [`visio-core`](https://www.npmjs.com/package/visio-core) (the DOM-free document API) and [`visio-viewer-mcp`](https://www.npmjs.com/package/visio-viewer-mcp) (MCP tools).
- Source: the [ooxml repository](https://github.com/ChristopherVR/ooxml/tree/main/viewers/visio#readme).

## License

[Apache-2.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/LICENSE). See [NOTICE](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/NOTICE) for attributions.
