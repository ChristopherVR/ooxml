<div align="center">

# OOXML Office

**An open-source Microsoft Office alternative built in TypeScript.**

Edit Word, Excel, PowerPoint and Visio files in your browser. Preview AI drafts and choose which changes to apply.

[![CI](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml/badge.svg)](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml)
[![npm](https://img.shields.io/npm/v/ooxml-core?label=ooxml-core)](https://www.npmjs.com/package/ooxml-core)
[![license](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](../LICENSE)
[![OpenSSF Scorecard](https://api.scorecard.dev/projects/github.com/ChristopherVR/ooxml/badge)](https://scorecard.dev/viewer/?uri=github.com/ChristopherVR/ooxml)
[![OpenSSF Baseline](https://www.bestpractices.dev/projects/15347/baseline)](https://www.bestpractices.dev/projects/15347)
[![Contributor Covenant](https://img.shields.io/badge/Contributor%20Covenant-2.1-4baaaa.svg)](../CODE_OF_CONDUCT.md)

[**Open the workspace**](https://christophervr.github.io/ooxml/) · [**Native AI**](#native-ai) · [**Quick start**](#quick-start) · [**Packages**](#packages) · [**Docs**](https://christophervr.github.io/ooxml/docs/) · [**Release notes**](https://christophervr.github.io/ooxml/releases/)

<a href="https://christophervr.github.io/ooxml/">
  <picture>
    <source media="(prefers-reduced-motion: reduce)" srcset="assets/suite-chooser.webp">
    <img src="assets/suite-chooser.gif" width="900" alt="The OOXML Office start page previews a Word document, Excel workbook, PowerPoint slide, Visio flowchart and Teams conversation.">
  </picture>
</a>

</div>

Open, edit and save Office files on your device. OOXML Office runs in the browser without a Microsoft Office installation or a conversion server.

- **Visual fidelity.** The editors read page layouts, fonts, themes, number formats and drawing geometry from the file.
- **Native editing.** Review tracked changes, recalculate formulas, adjust a chart or rename a diagram shape. Save an editable Office file and keep working in another app.
- **AI in the document engine.** Give an assistant access to paragraphs, cells, slide elements and shapes. [Review its proposals](#native-ai) in the workspace or connect your own agent over MCP.

**Building an app?** [Install one editor](#packages) for your framework, combine several in a workspace or use the [TypeScript engine](../src/core#readme) on its own.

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

## Native AI

OOXML Office gives AI the same document models the editors use. An assistant can follow a number from a workbook cell to a PowerPoint chart, keep the formula in Excel and put the source in the speaker notes. You can still select the chart, change its data and present the deck.

| Format     | What the assistant can work with                                                             | What you can check                                                                   |
| ---------- | -------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------ |
| Word       | Draft a report with headings, lists and tables. Suggest tracked edits to specific text runs. | Compare the wording in context and accept or reject revisions.                       |
| Excel      | Read formulas and formatted values. Propose changes to inputs.                               | Review the changed cells and the totals that recalculate before saving.              |
| PowerPoint | Build editable charts and tables, write speaker notes and inspect slide layouts.             | Compare chart values with their source and inspect the rendered slides for overflow. |
| Visio      | Draft a linear process with connected shapes or edit labels and geometry by ID.              | Reopen the affected page and check the labels and connections.                       |

**In the [workspace](https://christophervr.github.io/ooxml/)**, choose which files to share, preview drafts and approve individual edits. You can undo applied changes. [Connect your own model](../docs/suite/ai-config.md) or try the local, rule-based preview. A configured provider can receive your prompt and selected context. See [privacy and network use](../PRIVACY.md).

**In your own app**, use [editor bindings](../docs/shared/embedding.md) to control what an assistant can do. For files on disk, the [MCP servers](../mcp#readme) expose the broader set of tools above, including tracked suggestions, layout checks and a read-only mode. The [document skill](../mcp/skills/ooxml-documents/SKILL.md) walks an agent through inspection, editing and verification.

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

Save this as `inspect.mjs` and run `node inspect.mjs report.docx`. It counts top-level blocks and writes a separate copy.

```js
import { readFile, writeFile } from 'node:fs/promises';
import { loadDocx } from 'ooxml-core/docx';

const bytes = await readFile(process.argv[2]);
const document = await loadDocx(bytes);
console.log(document.model.blocks.length, 'blocks');
await writeFile('copy.docx', await document.save(), { flag: 'wx' });
```

The [core guide](../src/core#readme) also covers workbooks, presentations, diagrams, signatures and file comparison.

### Connect an MCP client

Install [`ooxml-mcp`](../mcp#readme) and the format servers you need. Start with read-only access to a folder of workbooks and presentations.

```bash
npm install ooxml-mcp xlsx-viewer-mcp pptx-viewer-mcp
npx ooxml-tools --root /path/to/documents --formats xlsx,pptx --read-only
```

Choose a [review workflow](../mcp#workflows) in your MCP client. Remove `--read-only` to allow tools that write files.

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

## Development

Use Node.js 24 and [Bun](https://bun.sh/). Run `bun install --frozen-lockfile`, `bun run build:suite` and `bun run preview:suite` from the repository root. Open [localhost:8123](http://localhost:8123/).

[Contributing](../CONTRIBUTING.md) · [Working agreements](../AGENTS.md) · [Embedding guide](../docs/shared/embedding.md) · [Release process](../docs/project/releasing.md) · [Provenance](../PROVENANCE.md)

## Community and support

[Discussions](https://github.com/ChristopherVR/ooxml/discussions) · [Discord](https://discord.gg/haE8xpMET9) · [Report a bug](https://github.com/ChristopherVR/ooxml/issues/new/choose) · [Report a security issue privately](../SECURITY.md) · [Code of conduct](../CODE_OF_CONDUCT.md)

## License

[Apache-2.0](../LICENSE). See [NOTICE](../NOTICE) and [third-party licences](../src/core/THIRD-PARTY-LICENSES).
