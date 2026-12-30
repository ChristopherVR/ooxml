<div align="center">

# Word viewer and editor

**Open, edit and save Word documents in the browser. Review tracked changes and reply to comments in place.**

[![CI](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml/badge.svg)](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml)
[![docx-react-viewer on npm](https://img.shields.io/npm/v/docx-react-viewer?label=docx-react-viewer)](https://www.npmjs.com/package/docx-react-viewer)
[![license](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](LICENSE)

[**Open Word**](https://christophervr.github.io/ooxml/apps/word/) · [**Try a sample**](#samples) · [**Packages**](#packages) · [**Quick start**](#quick-start) · [**Live demo**](https://christophervr.github.io/ooxml/docx/demo/) · [**Docs**](https://christophervr.github.io/ooxml/docx/) · [**Changelog**](CHANGELOG.md)

<a href="https://christophervr.github.io/ooxml/apps/word/?sample=technical-report">
  <picture>
    <source media="(prefers-reduced-motion: reduce)" srcset="../../docs/docx/public/hero-editor.webp">
    <img src="../../docs/docx/public/hero-editor.gif" width="900" alt="Formatting a heading and highlighting text in the Word editor">
  </picture>
</a>

[OOXML Office](../../.github/README.md) · **Word** · [Excel](../xlsx/README.md) · [PowerPoint](../pptx/README.md) · [Visio](../visio/README.md) · [OpenTeams](../teams/README.md)

</div>

<!-- product-overview -->

[Open a technical report](https://christophervr.github.io/ooxml/apps/word/?sample=technical-report) and try changing a heading or a table. The editor lays out pages as you type. You can review insertions and deletions in context, then save a Word document with its styles and revisions.

**Optional AI.** Connect your own model to the editor's document tools and review proposed changes. For files on disk, the [Word MCP server](https://www.npmjs.com/package/docx-viewer-mcp) can draft structured reports and suggest changes to individual text runs.

<!-- /product-overview -->

## Packages

**Install one package for your framework.** Each package includes the Word editor and the document API. Import `WordEditor` and `createDocument` from the same React package, or use `mountEditor` in plain JavaScript.

| Framework guide                                | Install                           | Component or function | Registry                                                 |
| ---------------------------------------------- | --------------------------------- | --------------------- | -------------------------------------------------------- |
| [React 18+](packages/react/README.md)          | `npm install docx-react-viewer`   | `WordEditor`          | [npm](https://www.npmjs.com/package/docx-react-viewer)   |
| [Vue 3.5+](packages/vue/README.md)             | `npm install docx-vue-viewer`     | `WordEditor`          | [npm](https://www.npmjs.com/package/docx-vue-viewer)     |
| [Angular 19+](packages/angular/README.md)      | `npm install docx-angular-viewer` | `WordEditorComponent` | [npm](https://www.npmjs.com/package/docx-angular-viewer) |
| [Svelte 5](packages/svelte/README.md)          | `npm install docx-svelte-viewer`  | `WordEditor`          | [npm](https://www.npmjs.com/package/docx-svelte-viewer)  |
| [Solid 1.9](packages/solid/README.md)          | `npm install docx-solid-viewer`   | `WordEditor`          | [npm](https://www.npmjs.com/package/docx-solid-viewer)   |
| [Plain JavaScript](packages/vanilla/README.md) | `npm install docx-vanilla-viewer` | `mountEditor`         | [npm](https://www.npmjs.com/package/docx-vanilla-viewer) |

### Word without the editor

- [`docx-core`](https://www.npmjs.com/package/docx-core) lets you read and write documents in a script or worker. See the [core examples](packages/core/README.md).
- [`docx-viewer-mcp`](https://www.npmjs.com/package/docx-viewer-mcp) gives an MCP client access to Word tools. See [server setup](mcp/README.md).

## Quick start

Start with a blank document in React 18 or newer. Give the editor a height in your stylesheet with `.editor { height: 80vh; }`.

```bash
npm install docx-react-viewer
```

```tsx
import { useState } from 'react';
import { createDocument, WordEditor } from 'docx-react-viewer';

export function Editor() {
	const [model, setModel] = useState(() => createDocument());
	return <WordEditor className="editor" documentModel={model} onDocumentChange={setModel} />;
}
```

Use a ref to call `load(bytes)` for an existing file, `save()` for a `.docx` Blob or `download('report.docx')` for a local copy. The [React example](packages/react/README.md#quick-start) shows file input and saving. See the [bindings guide](../../docs/docx/bindings.md) for events and storage options.

## Samples

Choose a sample to open it in Word, or [download the files](https://christophervr.github.io/ooxml/samples/) to try in your own app.

<table>
<tr>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/word/?sample=technical-report"><img alt="Technical report in Word" src="../../samples/thumbnails/technical-report.webp"><br><strong>Technical report</strong></a></td>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/word/?sample=community-newsletter"><img alt="Community newsletter in Word" src="../../samples/thumbnails/community-newsletter.webp"><br><strong>Community newsletter</strong></a></td>
<td align="center" width="33%"><a href="https://christophervr.github.io/ooxml/apps/word/?sample=services-agreement-form"><img alt="Services agreement form in Word" src="../../samples/thumbnails/services-agreement-form.webp"><br><strong>Services agreement form</strong></a></td>
</tr>
</table>

## Features

- **Word-style editing.** The ribbon (Home, Insert, Design, Layout, References, Mailings, Review, View and the contextual tabs), title bar with Tell me, File backstage, status bar, context menus, undo and redo, find and replace, zoom, and Editing and Viewing modes in one element.
- **Views and printing.** Print Layout with the editor's own pagination (widow and orphan control, keep rules, columns, table row splitting, hyphenation), Draft, Web Layout, Read Mode and Outline, page thumbnails, printing and Save as PDF.
- **Document structure.** Styles, lists and multilevel numbering, tables, sections, headers and footers, footnotes and endnotes, fields such as TOC, PAGE and REF, content controls and form fields, pictures, shapes, text boxes, watermarks and page borders.
- **Review.** Tracked changes (accept, reject, navigate) and a comments pane with replies and resolve.
- **Draw and equations.** Pens, highlighter, eraser, Lasso Select, Ink to Shape and Ink Replay, saved as Word ink; the Equation tab with galleries and linear format, saved as Word equations.
- **Charts and SmartArt.** Insert and edit both through the shared Office pickers, data sheet and panes; an unedited chart or diagram keeps its parts byte for byte.
- **File formats.** `.docx`, password-protected `.docx`, and legacy Word 97-2003 `.doc` and PDF files, which are converted to a Word document on open.
- **Careful saving.** An unchanged document saves as its original bytes, supported edits keep the parts the model does not cover, and an edit that cannot be saved safely is refused. See the [preservation guarantee](../../docs/docx/preservation.md).
- **Host control.** Hide ribbon controls or whole tabs, add your own ribbon tabs, backstage pages and context menu commands, route Save and Open to your storage, share a document over your own collaboration transport, theme with the shared `--office-*` tokens, and switch the interface between English, French, German, Spanish, Simplified Chinese, Japanese and Korean.

## Status and limits

Word is **Stable** under the [stability policy](../../docs/project/stability.md): a semver-stable API checked against a snapshot, the [preservation guarantee](../../docs/docx/preservation.md), and saved documents opened in desktop Word. Stable is not a claim of Word parity or of a lossless round trip.

- Pagination, line breaking and table AutoFit are the editor's own and approximate Word's; there is no kerning or complex-script shaping, and right-to-left runs are not reordered.
- A legacy `.doc` is converted to `.docx` on open, without revision marks, form-field data, macros and some drawings.
- Collaboration covers the body and comments; headers, footers and notes are incomplete.
- Draw's Ink to Math and the Equation tab's Ink Equation need a handwriting recognizer the host supplies (`setInkMathRecognizer`); none is built in, and legacy VML ink is shown read only; inserted or edited SmartArt uses an approximate layout until Word lays it out again.

The [support roadmap](../../docs/docx/parity-roadmap.md) and the [parity checklist](../../docs/project/parity-checklist.md) list every known gap.

## Privacy and network use

By default the Word packages open, render, edit and save documents on the device: linked pictures are not fetched unless the host sets `customization.allowExternalContent: true`, linked data is not refreshed, and nothing collects analytics or telemetry. A proofing service the host passes in `customization.proofing` gets text only on a command, or while it is typed when the host sets `asYouType`. Font files a host passes in the `fonts` option are registered in the page only. Missing fonts are downloaded from Google Fonts (or a mirror) only when the host sets the element's `googleFonts` property or the reader turns on font downloads in File > Options > Trust Center, which is off by default; mail merge delivery and collaboration go only where the host's `emailProvider` and `collaboration` send them. See [PRIVACY.md](../../PRIVACY.md#word-excel-and-visio) for every request and what is kept on the device.

## Documentation

[Getting started](../../docs/docx/getting-started.md) &middot; [Architecture](../../docs/docx/architecture.md) &middot; [Framework bindings](../../docs/docx/bindings.md) &middot; [Framework guides](../../docs/docx/frameworks/) &middot; [Building blocks](../../docs/docx/building-blocks.md) &middot; [Editing text](../../docs/docx/editing.md) &middot; [Theming](../../docs/docx/theming.md) &middot; [Collaboration](../../docs/docx/collaboration.md) &middot; [OneDrive](../../docs/docx/onedrive.md) &middot; [Mail merge](../../docs/docx/dev/mail-merge.md) &middot; [API](../../docs/docx/api.md) &middot; [Preservation guarantee](../../docs/docx/preservation.md) &middot; [Support roadmap](../../docs/docx/parity-roadmap.md) &middot; [Demos](../../docs/docx/demos.md)

## Development

Run these from `viewers/docx` (after `bun install` at the repository root):

```bash
bun run typecheck         # tsc and svelte-check
bun run test              # Vitest: unit and binding contract tests
bun run lint              # oxlint
bun run fmt:check         # oxfmt
bun run check:shared      # docx-core stays a logic-free re-export
bun run build:packages    # build the publishable packages into packages/*/dist
bun run check:published   # no tarball imports an internal package
bun run pack:smoke        # pack, install into a clean consumer, load .docx and .doc
bun run demo              # the demo app on a local dev server
bunx playwright install chromium
bun run test:browser      # Playwright specs in e2e/docx against the built demo (PLAYWRIGHT_PORT, default 4180)
bun install --cwd docs && bun run --cwd docs docs:build   # the docs site and every demo
```

The packages are released by the repository's shared release flow; see [releasing](../../docs/docx/releasing.md). Read [AGENTS.md](AGENTS.md) before changing code here: Word logic belongs in `src/core/docx` and the editor in `src/ui/src/docx`, not in this folder.

## License

[Apache License 2.0](LICENSE). See [`NOTICE`](NOTICE) for attributions.
