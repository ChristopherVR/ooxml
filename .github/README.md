<div align="center">

# OOXML Office

**Open, edit and save Office files in your browser. Embed the same editors in your own app.**

[![CI](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml/badge.svg)](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml)
[![npm](https://img.shields.io/npm/v/ooxml-core?label=ooxml-core)](https://www.npmjs.com/package/ooxml-core)
[![license](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](../LICENSE)

[**Open the workspace**](https://christophervr.github.io/ooxml/) · [**Try a sample**](#samples) · [**Quick start**](#quick-start) · [**Packages**](#packages) · [**Docs**](https://christophervr.github.io/ooxml/docs/) · [**Release notes**](https://christophervr.github.io/ooxml/releases/)

<a href="https://christophervr.github.io/ooxml/">
  <picture>
    <source media="(prefers-reduced-motion: reduce)" srcset="assets/suite-chooser.webp">
    <img src="assets/suite-chooser.gif" width="900" alt="The OOXML Office start page previews a Word document, Excel workbook, PowerPoint slide, Visio flowchart and Teams conversation.">
  </picture>
</a>

</div>

OOXML Office is an open-source office suite built in TypeScript. Use the [web app](https://christophervr.github.io/ooxml/) to work with local files without installing Office or running a conversion server.

**Each product is available separately on npm.** Choose the product and framework you use, then install its viewer package in your project. It brings in the shared engine and UI. You can embed a single editor or combine several without installing the Office workspace.

## The products

Select an app name to see its README and examples. The commands below assume an existing React project. [Browse all packages](#packages) for Vue, Angular, Svelte, Solid and plain JavaScript.

| App                                         | What you can do                                    | Install for React                              | In the browser                                                                                                                                                                   |
| ------------------------------------------- | -------------------------------------------------- | ---------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| [**Word**](../viewers/docx/README.md)       | Review changes and format tables in `.docx` files. | `npm install docx-react-viewer`                | [Open](https://christophervr.github.io/ooxml/apps/word/) · [Demo](https://christophervr.github.io/ooxml/docx/demo/) · [Guide](https://christophervr.github.io/ooxml/docx/)       |
| [**Excel**](../viewers/xlsx/README.md)      | Calculate formulas and chart `.xlsx` data.         | `npm install @christophervr/xlsx-react-viewer` | [Open](https://christophervr.github.io/ooxml/apps/excel/) · [Demo](https://christophervr.github.io/ooxml/xlsx/demo/) · [Guide](https://christophervr.github.io/ooxml/xlsx/)      |
| [**PowerPoint**](../viewers/pptx/README.md) | Edit and present `.pptx` slide decks.              | `npm install pptx-react-viewer`                | [Open](https://christophervr.github.io/ooxml/apps/powerpoint/) · [Demo](https://christophervr.github.io/ooxml/pptx/demo/) · [Guide](https://christophervr.github.io/ooxml/pptx/) |
| [**Visio**](../viewers/visio/README.md)     | Inspect shapes and edit text in `.vsdx` drawings.  | `npm install visio-react-viewer`               | [Open](https://christophervr.github.io/ooxml/apps/visio/) · [Demo](https://christophervr.github.io/ooxml/visio/demo/) · [Guide](https://christophervr.github.io/ooxml/visio/)    |
| [**OpenTeams**](../viewers/teams/README.md) | Chat in two panes or connect your own server.      | `npm install openteams-react-viewer`           | [Open](https://christophervr.github.io/ooxml/apps/teams/) · [Demo](https://christophervr.github.io/ooxml/teams/demo/) · [Guide](https://christophervr.github.io/ooxml/teams/)    |

**Microsoft Office compatibility** is a goal we track feature by feature. Word and Excel are stable, Visio and OpenTeams are in beta, and PowerPoint is awaiting assessment under the [stability policy](../docs/project/stability.md). Check [known gaps](../docs/project/parity-checklist.md) before relying on a particular feature.

## Samples

Open a sample directly in its editor or [browse and download all twelve files](https://christophervr.github.io/ooxml/samples/).

<table>
<tr>
<td align="center" width="25%"><a href="https://christophervr.github.io/ooxml/apps/word/?sample=technical-report"><img alt="Technical report in Word" src="../samples/thumbnails/technical-report.webp"><br><strong>Technical report</strong></a><br><sub>Word</sub></td>
<td align="center" width="25%"><a href="https://christophervr.github.io/ooxml/apps/excel/?sample=financial-model"><img alt="Five-year model in Excel" src="../samples/thumbnails/financial-model.webp"><br><strong>Five-year model</strong></a><br><sub>Excel</sub></td>
<td align="center" width="25%"><a href="https://christophervr.github.io/ooxml/apps/powerpoint/?sample=product-launch-keynote"><img alt="Product launch in PowerPoint" src="../samples/thumbnails/product-launch-keynote.webp"><br><strong>Product launch</strong></a><br><sub>PowerPoint</sub></td>
<td align="center" width="25%"><a href="https://christophervr.github.io/ooxml/apps/visio/?sample=order-to-delivery-flowchart"><img alt="Order flowchart in Visio" src="../samples/thumbnails/order-to-delivery-flowchart.webp"><br><strong>Order flowchart</strong></a><br><sub>Visio</sub></td>
</tr>
</table>

## Quick start

### Embed a Word editor in React

In a React 18 or newer project, install the [Word package](../viewers/docx/README.md). It exports both the editor and the function that creates a blank document.

```bash
npm install docx-react-viewer
```

```tsx
import { useState } from 'react';
import { createDocument, WordEditor } from 'docx-react-viewer';

export function Editor() {
	const [model, setModel] = useState(() => createDocument());
	return <WordEditor className="word" documentModel={model} onDocumentChange={setModel} />;
}
```

Give the editor room to display the page with `.word { height: 80vh; }` in your stylesheet. See the [React example](../viewers/docx/packages/react/README.md#quick-start) to open and save files.

### Read a Word document in Node.js

For scripts and backend services, install `ooxml-core` once and import the formats you need. It runs without a browser or a viewer package.

```bash
npm install ooxml-core
```

Save the [technical report](../samples/docx/technical-report.docx) as `technical-report.docx` beside a file named `inspect.mjs`. Put the following code in `inspect.mjs` and run `node inspect.mjs`. It counts top-level blocks and writes a separate copy.

```js
import { readFile, writeFile } from 'node:fs/promises';
import { loadDocx } from 'ooxml-core/docx';

const bytes = await readFile('technical-report.docx');
const document = await loadDocx(bytes);
console.log(document.model.blocks.length, 'blocks');
await writeFile('copy.docx', await document.save());
```

The [core guide](../src/core#readme) also covers workbooks, presentations, diagrams, signatures and file comparison.

### Connect an MCP client

Install [`ooxml-mcp`](../mcp#readme) and the format servers you need. This example enables all four formats. Replace the example path with the document folder you want the client to use.

```bash
npm install ooxml-mcp docx-viewer-mcp xlsx-viewer-mcp visio-viewer-mcp pptx-viewer-mcp
npx ooxml-tools --root /path/to/documents
```

## Packages

Each framework link opens a separate npm package. All five products support React, Vue, Angular, Svelte and plain JavaScript. Word, Excel, Visio and OpenTeams also support Solid. For example, use `npm install xlsx-vue-viewer` for an Excel grid in Vue or `npm install visio-vanilla-viewer` for a diagram in plain JavaScript. Follow the product link for code examples and required peer dependencies, including [PowerPoint’s React dependencies](../viewers/pptx/packages/react/README.md#install).

The **Core or server** and **MCP** columns list separate tools for processing files without an editor, hosting OpenTeams or connecting an AI client. You can skip them when embedding an editor.

| Product                                 | Editor packages                                                                                                                                                                                                                                                                                                                                                                                        | Core or server                                                                       | MCP                                                                  |
| --------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------ | -------------------------------------------------------------------- |
| [Word](../viewers/docx/README.md)       | [React](https://www.npmjs.com/package/docx-react-viewer) · [Vue](https://www.npmjs.com/package/docx-vue-viewer) · [Angular](https://www.npmjs.com/package/docx-angular-viewer) · [Svelte](https://www.npmjs.com/package/docx-svelte-viewer) · [Solid](https://www.npmjs.com/package/docx-solid-viewer) · [Vanilla JS](https://www.npmjs.com/package/docx-vanilla-viewer)                               | [`docx-core`](https://www.npmjs.com/package/docx-core)                               | [`docx-viewer-mcp`](https://www.npmjs.com/package/docx-viewer-mcp)   |
| [Excel](../viewers/xlsx/README.md)      | [React](https://www.npmjs.com/package/@christophervr/xlsx-react-viewer) · [Vue](https://www.npmjs.com/package/xlsx-vue-viewer) · [Angular](https://www.npmjs.com/package/xlsx-angular-viewer) · [Svelte](https://www.npmjs.com/package/xlsx-svelte-viewer) · [Solid](https://www.npmjs.com/package/xlsx-solid-viewer) · [Vanilla JS](https://www.npmjs.com/package/xlsx-vanilla-viewer)                | [`@christophervr/xlsx-core`](https://www.npmjs.com/package/@christophervr/xlsx-core) | [`xlsx-viewer-mcp`](https://www.npmjs.com/package/xlsx-viewer-mcp)   |
| [PowerPoint](../viewers/pptx/README.md) | [React](https://www.npmjs.com/package/pptx-react-viewer) · [Vue](https://www.npmjs.com/package/pptx-vue-viewer) · [Angular](https://www.npmjs.com/package/pptx-angular-viewer) · [Svelte](https://www.npmjs.com/package/pptx-svelte-viewer) · [Vanilla JS](https://www.npmjs.com/package/pptx-vanilla-viewer)                                                                                          | [`pptx-viewer-core`](https://www.npmjs.com/package/pptx-viewer-core)                 | [`pptx-viewer-mcp`](https://www.npmjs.com/package/pptx-viewer-mcp)   |
| [Visio](../viewers/visio/README.md)     | [React](https://www.npmjs.com/package/visio-react-viewer) · [Vue](https://www.npmjs.com/package/visio-vue-viewer) · [Angular](https://www.npmjs.com/package/visio-angular-viewer) · [Svelte](https://www.npmjs.com/package/visio-svelte-viewer) · [Solid](https://www.npmjs.com/package/visio-solid-viewer) · [Vanilla JS](https://www.npmjs.com/package/visio-vanilla-viewer)                         | [`visio-core`](https://www.npmjs.com/package/visio-core)                             | [`visio-viewer-mcp`](https://www.npmjs.com/package/visio-viewer-mcp) |
| [OpenTeams](../viewers/teams/README.md) | [React](https://www.npmjs.com/package/openteams-react-viewer) · [Vue](https://www.npmjs.com/package/openteams-vue-viewer) · [Angular](https://www.npmjs.com/package/openteams-angular-viewer) · [Svelte](https://www.npmjs.com/package/openteams-svelte-viewer) · [Solid](https://www.npmjs.com/package/openteams-solid-viewer) · [Vanilla JS](https://www.npmjs.com/package/openteams-vanilla-viewer) | [`openteams-server`](https://www.npmjs.com/package/openteams-server)                 | N/A                                                                  |

- [`ooxml-core`](https://www.npmjs.com/package/ooxml-core) reads, edits, validates and writes Office files without a DOM.
- [`ooxml-ui`](https://www.npmjs.com/package/ooxml-ui) provides the editors and shared web components. The framework packages include it.
- [`ooxml-mcp`](https://www.npmjs.com/package/ooxml-mcp) exposes the format servers through one client connection.
- [`@christophervr/pptx-viewer`](https://www.npmjs.com/package/@christophervr/pptx-viewer) offers an interactive PowerPoint package installer.

## OOXML Office: the whole suite in one app

The [workspace](../viewers/office-suite#readme) keeps documents in a local library. Switch between tabs without losing edits, download a copy, or share a document in an OpenTeams channel. You can install the suite or individual apps as PWAs, or use the [desktop build](../desktop/README.md).

Start with an editable template. Keep a brief, budget, presentation and drawing together in a project, search their saved text and open a result at the matching paragraph, cell, slide or shape. [Try the workspace walkthrough](../docs/suite/workspace.md).

<details>
<summary>Watch the workspace switch between a workbook and a slide deck</summary>

[![Opening files from the library and switching between editor tabs](assets/suite-workspace.gif)](https://christophervr.github.io/ooxml/)

</details>

- **Local storage.** The browser keeps files in IndexedDB. Download a copy before clearing site data. Profiles organise local workspaces and do not sign you in.
- **Optional services.** Hosts can configure [OneDrive](../docs/suite/onedrive-integration.md) and an [assistant](../docs/suite/ai-config.md) whose proposed edits you can review and undo. See [privacy and network use](../PRIVACY.md).
- **Collaboration.** The editors support [Yjs integration](../docs/shared/collab.md). The suite does not yet connect local files to live co-authoring sessions. See [suite integration](../docs/suite/integration.md).

## Fidelity

The project implements Office formats from public specifications and observable file behaviour. The editors share code for packaging, text, charts, drawing and layout. Legacy `.doc`, `.xls` and `.ppt` readers use [ole2](https://github.com/ChristopherVR/ole2).

Some features render differently from Microsoft Office, and saving can change unsupported content. Keep the original when testing complex files. Check load notices, disabled commands and Excel’s Feature Status list alongside the [parity checklist](../docs/project/parity-checklist.md) and [roadmap](../docs/project/roadmap.md).

The [browser support policy](../docs/project/browser-support.md) covers Chrome, Edge, Firefox and Safari. The browser tests check keyboard navigation, focus, contrast and screen reader semantics.

## How it fits together

[Framework bindings](../viewers) connect component state and events to [`ooxml-ui`](../src/ui#readme). The editors and [MCP tools](../docs/shared/mcp.md) use the same [`ooxml-core`](../src/core#readme) models and editing commands. The core runs in a browser, a worker, Node.js or Bun.

## Repository layout

| Folder                                                                         | Contents                                                             |
| ------------------------------------------------------------------------------ | -------------------------------------------------------------------- |
| [`src/core`](../src/core#readme)                                               | File formats, editing commands, validation, layout and collaboration |
| [`src/ui`](../src/ui#readme)                                                   | Shared controls and product editors                                  |
| [`viewers`](../viewers)                                                        | Framework bindings, format packages and the OpenTeams server         |
| [`mcp`](../mcp#readme)                                                         | Combined MCP server                                                  |
| [`viewers/office-suite`](../viewers/office-suite#readme) and [`site`](../site) | Workspace and GitHub Pages shell                                     |
| [`demos`](../demos) and [`e2e`](../e2e)                                        | Framework demos and browser tests                                    |
| [`docs`](../docs#readme) and [`samples`](../samples#readme)                    | Product guides, engineering notes and sample generators              |

## Development

Use [Bun](https://bun.sh/) and Node.js 24 to match [CI](actions/setup/action.yml). From the repository root, build and serve the suite locally.

```bash
bun install --frozen-lockfile
bun run build:suite
bun run preview:suite
```

Open [localhost:8123](http://localhost:8123/). For a viewer, run its checks from the viewer directory after the suite build, for example `bun run --cwd viewers/docx typecheck`.

```bash
bun run typecheck
bun run test
bun run test:package
bun run verify
```

Read the [working agreements](../AGENTS.md), [contribution guide](../CONTRIBUTING.md) and [release process](../docs/project/releasing.md). [PROVENANCE.md](../PROVENANCE.md) records the origins of extracted modules.

## Documentation

- [Documentation hub](https://christophervr.github.io/ooxml/docs/) · [Embedding editors](../docs/shared/embedding.md) · [Storage integrations](../docs/suite/storage-integrations.md) · [Font loading](../docs/shared/font-loading.md)
- [Release notes](https://christophervr.github.io/ooxml/releases/) · [GitHub releases](https://github.com/ChristopherVR/ooxml/releases) · [Discussions](https://github.com/ChristopherVR/ooxml/discussions)
- Related projects include [ole2](https://github.com/ChristopherVR/ole2) for legacy files, [emf-converter](https://github.com/ChristopherVR/emf-converter) for vector graphics and [mtx-decompressor](https://github.com/ChristopherVR/mtx-decompressor) for embedded fonts.

## Community and support

Ask a [question](https://github.com/ChristopherVR/ooxml/discussions/categories/q-a), suggest an [idea](https://github.com/ChristopherVR/ooxml/discussions/categories/ideas), [share a project](https://github.com/ChristopherVR/ooxml/discussions/categories/show-and-tell) or join [Discord](https://discord.gg/haE8xpMET9).

[Report bugs and compatibility gaps](https://github.com/ChristopherVR/ooxml/issues/new/choose) with a small, shareable example. Follow [SECURITY.md](../SECURITY.md) to report security issues privately. The [Code of Conduct](../CODE_OF_CONDUCT.md) applies to everyone.

[![OpenSSF Scorecard](https://api.scorecard.dev/projects/github.com/ChristopherVR/ooxml/badge)](https://scorecard.dev/viewer/?uri=github.com/ChristopherVR/ooxml)
[![OpenSSF Baseline](https://www.bestpractices.dev/projects/15347/baseline)](https://www.bestpractices.dev/projects/15347)
[![Contributor Covenant](https://img.shields.io/badge/Contributor%20Covenant-2.1-4baaaa.svg)](../CODE_OF_CONDUCT.md)

## License

[Apache-2.0](../LICENSE). See [NOTICE](../NOTICE) and [third-party licences](../src/core/THIRD-PARTY-LICENSES).
