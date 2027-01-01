<div align="center">

# PowerPoint viewer and editor

**Open a slide deck, edit it on the canvas and present it from the same browser tab.**

[![CI](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml/badge.svg)](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml)
[![pptx-react-viewer on npm](https://img.shields.io/npm/v/pptx-react-viewer?label=pptx-react-viewer)](https://www.npmjs.com/package/pptx-react-viewer)
[![license](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](LICENSE)

[**Open PowerPoint**](https://christophervr.github.io/ooxml/apps/powerpoint/) · [**Try a sample**](#samples) · [**Packages**](#packages) · [**Quick start**](#quick-start) · [**Live demo**](https://christophervr.github.io/ooxml/pptx/demo/) · [**Docs**](https://christophervr.github.io/ooxml/pptx/) · [**Changelog**](CHANGELOG.md)

<a href="https://christophervr.github.io/ooxml/apps/powerpoint/?sample=product-launch-keynote">
  <picture>
    <source media="(prefers-reduced-motion: reduce)" srcset="../../samples/thumbnails/product-launch-keynote.webp">
    <img src="../../.github/assets/pptx/editor.gif" width="900" alt="Moving a slide title along alignment guides and switching slides in PowerPoint">
  </picture>
</a>

[OOXML Office](../../.github/README.md) · [Word](../docx/README.md) · [Excel](../xlsx/README.md) · **PowerPoint** · [Visio](../visio/README.md) · [OpenTeams](../teams/README.md)

</div>

<!-- product-overview -->

[Open the product launch deck](https://christophervr.github.io/ooxml/apps/powerpoint/?sample=product-launch-keynote) and move a title, edit a chart or switch to presentation mode. Slide masters, layouts and themes guide the rendering. Text, tables and charts remain selectable objects you can edit.

**Optional AI.** Configure the assistant to stage changes for approval. For files on disk, the [PowerPoint MCP server](https://www.npmjs.com/package/pptx-viewer-mcp) can build a deck from an outline, check chart values and flag text that may overflow. Inspect the rendered slides to confirm the fit.

<!-- /product-overview -->

## Packages

**Install one package for your framework.** Each package includes the slide engine and UI. Follow the framework links for peer dependencies, styles and translations. The [plain JavaScript package](packages/vanilla/README.md) has no required peers.

| Framework guide                                | Install                           | Component or function       | Registry                                                 |
| ---------------------------------------------- | --------------------------------- | --------------------------- | -------------------------------------------------------- |
| [React 18.2 or 19](packages/react/README.md)   | `npm install pptx-react-viewer`   | `PowerPointViewer`          | [npm](https://www.npmjs.com/package/pptx-react-viewer)   |
| [Vue 3.5.39+](packages/vue/README.md)          | `npm install pptx-vue-viewer`     | `PowerPointViewer`          | [npm](https://www.npmjs.com/package/pptx-vue-viewer)     |
| [Angular 19 to 22](packages/angular/README.md) | `npm install pptx-angular-viewer` | `PowerPointViewerComponent` | [npm](https://www.npmjs.com/package/pptx-angular-viewer) |
| [Svelte 5.7+](packages/svelte/README.md)       | `npm install pptx-svelte-viewer`  | `PowerPointViewer`          | [npm](https://www.npmjs.com/package/pptx-svelte-viewer)  |
| [Plain JavaScript](packages/vanilla/README.md) | `npm install pptx-vanilla-viewer` | `createPptxViewer`          | [npm](https://www.npmjs.com/package/pptx-vanilla-viewer) |

### PowerPoint without the editor

- [`pptx-viewer-core`](https://www.npmjs.com/package/pptx-viewer-core) lets you read and write presentations in a script or worker. See the [core examples](packages/core/README.md).
- [`pptx-viewer-mcp`](https://www.npmjs.com/package/pptx-viewer-mcp) gives an MCP client access to PowerPoint tools. See [server setup](packages/tools/README.md).

### Interactive installer

Run `npx @christophervr/pptx-viewer@latest` and choose your framework in the [interactive installer](packages/cli/README.md).

## Quick start

In a React 18.2 or 19 project, install the viewer and check its [required peers](packages/react/README.md#install). Import the stylesheet once and choose a local deck to edit.

```bash
npm install pptx-react-viewer
```

```tsx
import { PowerPointViewer } from 'pptx-react-viewer';
import { useState } from 'react';

import 'pptx-react-viewer/styles.css';

export function Presentation() {
	const [content, setContent] = useState<Uint8Array | null>(null);
	return (
		<div style={{ height: '80vh' }}>
			{content ? (
				<PowerPointViewer content={content} canEdit />
			) : (
				<input
					type='file'
					accept='.pptx,.ppt'
					onChange={async (event) => {
						const file = event.currentTarget.files?.[0];
						if (file) setContent(new Uint8Array(await file.arrayBuffer()));
					}}
				/>
			)}
		</div>
	);
}
```

The viewer fills its parent. Replace `canEdit` with `readOnly` for viewing only. To save edits, get the updated bytes from `getContent()` on the viewer ref or handle `onContentChange`. See the [React example](packages/react/README.md#quick-start).

## Samples

Choose a sample to open it in PowerPoint, or [download the files](https://christophervr.github.io/ooxml/samples/) to try in your own app.

<table>
<tr>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/powerpoint/?sample=product-launch-keynote"><img alt="Product launch keynote in PowerPoint" src="../../samples/thumbnails/product-launch-keynote.webp"><br><strong>Product launch keynote</strong></a></td>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/powerpoint/?sample=data-story-ridership"><img alt="How Port Averly moved in PowerPoint" src="../../samples/thumbnails/data-story-ridership.webp"><br><strong>How Port Averly moved</strong></a></td>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/powerpoint/?sample=studio-portfolio"><img alt="Studio portfolio in PowerPoint" src="../../samples/thumbnails/studio-portfolio.webp"><br><strong>Studio portfolio</strong></a></td>
</tr>
</table>

## Features

- **Rendering** as HTML, CSS and SVG (selectable text, screen readers): the 187 preset shapes, custom geometry, effects, tables, charts, SmartArt, EMF/WMF pictures, embedded fonts, ink, audio, video and 3D models.
- **Editing** with a PowerPoint-style ribbon, inspector and on-canvas handles: text, tables, chart data, SmartArt, masters and layouts, animations, undo and redo.
- **Presenting** with transitions (including Morph), animations and motion paths, presenter view, rehearse timings, pen and laser.
- **Files**: `.pptx`, `.pptm`, `.ppsx`, `.potx`, Strict OOXML and legacy `.ppt` in and out; password-protected decks; signature inspection; export to PDF, PNG, GIF, video and JSON, and to SVG and Markdown from the engine.
- **OpenDocument import**: open a simple `.odp` text-frame presentation and save a separate `.pptx` copy. Keep the original for formatting, notes, effects and Basic modules. Slides with pictures, grouped shapes or other unsupported drawings cannot be imported.
- **Collaboration** over Yjs, through your server or peer to peer, with presence and threaded comments.
- **Host control**: hide or lock any ribbon command, panel or option, bring your own storage, fonts and load limits, and an optional AI assistant with a write policy.
- **Seven UI languages**: English, French, Spanish, German, Simplified Chinese, Japanese and Korean.

## Status and limits

PowerPoint carries no stability label yet: it has not been assessed against the [stability policy](../../docs/project/stability.md). It does not claim PowerPoint parity or a lossless round trip: untouched parts are carried through a save, but an edited slide can still lose minor markup, some effects are approximated, and the editor covers a subset of PowerPoint. A deck that hits a known gap reports it on load (`data.warnings`). The [limitations page](https://christophervr.github.io/ooxml/pptx/guide/limitations), the [OpenXML conformance inventory](../../docs/pptx/architecture/openxml-conformance.md) and the PowerPoint section of the [Office parity checklist](../../docs/project/parity-checklist.md#powerpoint) list what is open.

## Privacy and network use

With local AutoRecover on, PowerPoint keeps early edits to a remembered deck alongside the original in this tab's IndexedDB record, including text still being typed. Setting `autosave: false` or supplying `storage` disables these extra writes.

Decks are opened and saved on the device and never uploaded, and nothing collects telemetry. By default the PowerPoint viewers download fonts that are neither installed nor embedded from Google Fonts (`googleFonts: false` or a mirror turns it off); linked media wait for Enable Content (`allowExternalContent`), and collaboration and the AI assistant contact only what you configure once started. A proofing service the host passes gets text only on a command, or the text box being edited when the host sets `asYouType`. Details are in the [PowerPoint section of PRIVACY.md](../../PRIVACY.md#powerpoint-ooxml-uipptx-and-the-pptx--viewer-packages).

## Documentation

- [Docs site](https://christophervr.github.io/ooxml/pptx/): the [getting-started guide](https://christophervr.github.io/ooxml/pptx/guide/quick-start), one guide per framework, the [core guide](https://christophervr.github.io/ooxml/pptx/core/), the [architecture](https://christophervr.github.io/ooxml/pptx/guide/architecture) and the [user guide](https://christophervr.github.io/ooxml/pptx/user/). Its source is [`docs/`](../../docs/pptx/).
- [Browser support](../../docs/project/browser-support.md): the last two major versions of Chrome, Edge, Firefox and Safari, Safari 16.4 at least; Node.js 22.3 or newer.
- [AGENTS.md](AGENTS.md) and [CONTRIBUTING.md](CONTRIBUTING.md) for contributors: the parity rule (a UI change lands in all five bindings), where code goes, and how the demos resolve packages. Report vulnerabilities through [SECURITY.md](../../SECURITY.md).

## Development

The [shared UI](packages/shared/README.md) and [locales](packages/locales/README.md) are private workspace packages.

The viewer lives in `viewers/pptx` of this repository; its demos are in `demos/pptx` and its browser tests in `e2e/pptx` at the root. Install and build the engine and the shared UI at the root first, then work here:

```bash
bun install                                  # at the repository root: one workspace
bun run build && bun run --cwd src/ui build  # the core and ooxml-ui that the bindings read
cd viewers/pptx
bun run build:packages   # core, shared, locales, tools, cli, then the five bindings
bun run typecheck        # needs the built packages
bun run test             # every package's Vitest suite
bun run lint
bun run check:viewer-props
bun run demo             # React demo on :4173 (also demo:vue, demo:angular, demo:vanilla, demo:svelte)
bun run e2e              # Playwright across the five demos (--project=react to narrow)
bun run e2e:fast         # cached production demos, React tests and cross-binding comparisons
bun run e2e:local-only   # the specs CI skips; run before pushing changes they cover
bun run docs:dev         # the VitePress docs site
```

See [fast browser testing](../../docs/project/browser-performance.md) for selected specs, warm servers and worker budgets.

## License

[Apache License 2.0](LICENSE). Keep the [LICENSE](LICENSE) and [NOTICE](NOTICE) files with redistributions; some bundled components carry their own licences (for example `mtx-decompressor` is MPL-2.0), listed in the NOTICE files.
