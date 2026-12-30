<div align="center">

# Visio viewer and editor

**Explore Visio drawings in the browser. Follow connectors, inspect shape data and edit diagram text.**

[![CI](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml/badge.svg)](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml)
[![visio-react-viewer on npm](https://img.shields.io/npm/v/visio-react-viewer?label=visio-react-viewer)](https://www.npmjs.com/package/visio-react-viewer)
[![license](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](LICENSE)

[**Open Visio**](https://christophervr.github.io/ooxml/apps/visio/) · [**Try a sample**](#samples) · [**Packages**](#packages) · [**Quick start**](#quick-start) · [**Live demo**](https://christophervr.github.io/ooxml/visio/demo/) · [**Docs**](https://christophervr.github.io/ooxml/visio/) · [**Changelog**](CHANGELOG.md)

<a href="https://christophervr.github.io/ooxml/apps/visio/?sample=order-to-delivery-flowchart">
  <picture>
    <source media="(prefers-reduced-motion: reduce)" srcset="../../docs/visio/public/hero-viewer.webp">
    <img src="../../docs/visio/public/hero-viewer.gif" width="900" alt="Selecting a flowchart shape, zooming in and changing pages in Visio">
  </picture>
</a>

[OOXML Office](../../.github/README.md) · [Word](../docx/README.md) · [Excel](../xlsx/README.md) · [PowerPoint](../pptx/README.md) · **Visio** · [OpenTeams](../teams/README.md)

</div>

<!-- product-overview -->

[Open an order flowchart](https://christophervr.github.io/ooxml/apps/visio/?sample=order-to-delivery-flowchart) and follow a connector between steps. Inspect a shape's data, switch pages and edit supported labels in place. Use read-only mode when people just need to explore the drawing.

**Optional AI.** Give your model access to page and shape identifiers so a proposed change names the right step. For files on disk, the [Visio MCP server](https://www.npmjs.com/package/visio-viewer-mcp) can draft a linear process with connected shapes and apply supported text and geometry changes.

<!-- /product-overview -->

## Packages

**Install one package for your framework.** Each package includes the viewer, its browser workers and the drawing API. Set `readOnly` to let people explore a drawing without changing it.

| Framework guide                                | Install                            | Component or function  | Registry                                                  |
| ---------------------------------------------- | ---------------------------------- | ---------------------- | --------------------------------------------------------- |
| [React 18+](packages/react/README.md)          | `npm install visio-react-viewer`   | `VisioViewer`          | [npm](https://www.npmjs.com/package/visio-react-viewer)   |
| [Vue 3.5+](packages/vue/README.md)             | `npm install visio-vue-viewer`     | `VisioViewer`          | [npm](https://www.npmjs.com/package/visio-vue-viewer)     |
| [Angular 21 or 22](packages/angular/README.md) | `npm install visio-angular-viewer` | `VisioViewerComponent` | [npm](https://www.npmjs.com/package/visio-angular-viewer) |
| [Svelte 5](packages/svelte/README.md)          | `npm install visio-svelte-viewer`  | `VisioViewer`          | [npm](https://www.npmjs.com/package/visio-svelte-viewer)  |
| [Solid 1.9](packages/solid/README.md)          | `npm install visio-solid-viewer`   | `VisioViewer`          | [npm](https://www.npmjs.com/package/visio-solid-viewer)   |
| [Plain JavaScript](packages/vanilla/README.md) | `npm install visio-vanilla-viewer` | `mountViewer`          | [npm](https://www.npmjs.com/package/visio-vanilla-viewer) |

### Visio without the editor

- [`visio-core`](https://www.npmjs.com/package/visio-core) lets you read and write drawings in a script or worker. See the [core examples](packages/core/README.md).
- [`visio-viewer-mcp`](https://www.npmjs.com/package/visio-viewer-mcp) gives an MCP client access to Visio tools. See [server setup](mcp/README.md).

## Quick start

In a React 18 or newer project, let the reader choose a local `.vsdx` file. The viewer opens it in the browser.

```bash
npm install visio-react-viewer
```

```tsx
import { useRef } from 'react';
import { VisioViewer, type ViewerHandle } from 'visio-react-viewer';

export function Diagram() {
	const viewer = useRef<ViewerHandle>(null);
	return (
		<>
			<input
				type="file"
				accept=".vsdx"
				onChange={async (event) => {
					const file = event.currentTarget.files?.[0];
					if (file) await viewer.current?.load(file);
				}}
			/>
			<VisioViewer ref={viewer} readOnly showToolbar style={{ height: 600 }} />
		</>
	);
}
```

For editing, remove `readOnly` and call `exportVsdx()` on the viewer ref. It returns `{ bytes, dirty, diagnostics }`. Call `controller.markClean()` after storing the bytes, or pass `storage` to handle File > Save. See the [React save example](packages/react/README.md#quick-start) and the [bindings guide](../../docs/visio/bindings.md).

## Samples

Choose a sample to open it in Visio, or [download the files](https://christophervr.github.io/ooxml/samples/) to try in your own app.

<table>
<tr>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/visio/?sample=order-to-delivery-flowchart"><img alt="Order to delivery flowchart in Visio" src="../../samples/thumbnails/order-to-delivery-flowchart.webp"><br><strong>Order to delivery flowchart</strong></a></td>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/visio/?sample=platform-architecture"><img alt="Platform architecture in Visio" src="../../samples/thumbnails/platform-architecture.webp"><br><strong>Platform architecture</strong></a></td>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/visio/?sample=institute-org-chart"><img alt="Institute organisation chart in Visio" src="../../samples/thumbnails/institute-org-chart.webp"><br><strong>Institute organisation chart</strong></a></td>
</tr>
</table>

## Features

- **A Visio-style window:** ribbon with File backstage, Tell me and KeyTips, Shapes window, page tabs, rulers, Pan & Zoom, Find, layers, shape data, comments and Presentation Mode. Unavailable commands say why.
- **Editing:** text and shape formatting, multi-selection, align and distribute, ordering, duplicate, create, move, resize, rotate and delete, connectors with glue, containers, pages and page setup. The core validates each atomic edit; undo and redo cover them all.
- **Files:** `.vsdx`, `.vsdm`, `.vstx` and `.vstm` open as drawings; `.vssx` and `.vssm` stencils open in the Shapes window; legacy `.vsd`, `.vst` and `.vdx` files open as read-only previews. Saving writes a new copy, and a VBA project is kept, never run.
- **Objects:** master inheritance, groups, background pages, paths, arcs, splines and bounded NURBS, themes and variants, rich text, pictures, a subset of EMF, and embedded charts (including ChartEx) with Edit Data.
- **Export and print:** SVG, PNG and PDF export (vector pages with extractable standard-font text), print preview and frozen print artifacts.
- **Collaboration:** the `collaboration` property shares the open drawing in a room, merged per page and shape ([collaboration](../../docs/visio/collaboration.md)).
- **Host integration:** `--office-*` theming, `customization` capabilities and hidden tabs, host-owned `storage` and `fileProviders` (such as OneDrive), ribbon add-in tabs, and [building blocks](../../docs/visio/building-blocks.md) for your own layout.
- **Bounded and local:** drawings parse in a worker with a time limit and a memory budget; pages of up to about 10,000 shapes open (about 28,000 in Chromium on a desktop), and a drawing too large to edit opens read-only with the reason.

## Status and limits

**Beta** ([stability labels](../../docs/project/stability.md#current-labels)). The API changes only with a changelog note.

- There is no written preservation guarantee yet: saving is not guaranteed to keep everything a file contains.
- Plain-text editing and the shape clipboard are experimental ([viewer API](../../docs/visio/api.md)).
- There is no general ShapeSheet recalculation; each edit has its own admission rules and other edits are refused.
- Most EMF records, EMF+, WMF and OLE objects, VDX files and legacy binary stencils are not supported.
- Visio's connector routing and Re-Layout are partial, and native visual equivalence is not established.

The [capability ledger](../../docs/visio/parity.md) separates implemented code, tested evidence and missing functionality; the [verification record](../../docs/visio/verification.md) holds the native Visio checks, and open gaps are tracked in the [parity checklist](../../docs/project/parity-checklist.md).

## Privacy and network use

Drawings open, render, edit and save on the device; nothing is uploaded, linked pictures and data are never fetched, and nothing collects telemetry. Font downloads (the `googleFonts` element property or the reader's Trust Center toggle) are off by default, the `fonts` option registers only font files the host supplies (fetching nothing but a URL the host names), bundled decoders and stencil tools load only from the app's own origin, and sharing reaches a server only when the host or reader configures one. [PRIVACY.md](../../PRIVACY.md#word-excel-and-visio) lists every request and what is kept on the device.

## Documentation

Try the viewer in [React](https://christophervr.github.io/ooxml/visio/demo-react/), [Vue](https://christophervr.github.io/ooxml/visio/demo-vue/), [Angular](https://christophervr.github.io/ooxml/visio/demo-angular/), [Svelte](https://christophervr.github.io/ooxml/visio/demo-svelte/), [Solid](https://christophervr.github.io/ooxml/visio/demo-solid/) or [plain JavaScript](https://christophervr.github.io/ooxml/visio/demo/).

[Guide](https://christophervr.github.io/ooxml/visio/) · [Getting started](../../docs/visio/getting-started.md) · [Viewer API](../../docs/visio/api.md) · [Bindings](../../docs/visio/bindings.md) · [Framework guides](../../docs/visio/frameworks/) · [Building blocks](../../docs/visio/building-blocks.md) · [Theming](../../docs/visio/theming.md) · [Collaboration](../../docs/visio/collaboration.md) · [OneDrive](../../docs/visio/onedrive.md) · [Architecture](../../docs/visio/architecture.md) · [Capability ledger](../../docs/visio/parity.md) · [Verification record](../../docs/visio/verification.md) · [Corpus setup](../../docs/visio/corpus.md) · [Releasing](../../docs/visio/releasing.md)

## Development

The viewer is part of the `ooxml` Bun workspace. Install once at the repository root, then work from `viewers/visio` (Node.js 22.12 or newer and Bun); `ooxml-core` and `ooxml-ui` resolve to the same checkout. Read [`AGENTS.md`](AGENTS.md) before changing code.

```bash
bun install                      # once, at the repository root
cd viewers/visio
bun run dev                      # docs landing page and the /demo/ workspace
bun run typecheck                # viewer and demo TypeScript
bun run test                     # viewer unit and DOM tests
bun run check:bindings           # native adapter types, lifecycle and SSR
bun run check:core               # core TypeScript and focused Visio tests
bun run test:docs                # VitePress docs build, ledger and theme tests
bun run build                    # ESM, declarations and the playground in site-dist/
bun run build:packages           # the seven framework and core distributions
bun run test:packages:workspace  # packed distributions with this checkout's core and ui (what CI runs)
bun run test:browser             # Playwright workflows, then the packed-package browser check
bun run check                    # every non-browser check and the production build
```

The demos are in `demos/visio/` and the browser tests in `e2e/visio/`, at the repository root. `CHROMIUM_PATH` selects a Chromium for the browser tests. `bun run test:corpus -- LIBVISIO_CHECKOUT POI_CHECKOUT` runs the optional hash-pinned corpus ([corpus setup](../../docs/visio/corpus.md)). Releases are automated from Conventional Commits ([release policy](../../docs/visio/releasing.md)); never run `npm publish` or push release tags by hand.

## License

[Apache License 2.0](LICENSE). See [`NOTICE`](NOTICE) for attributions.
