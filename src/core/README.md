<div align="center">

# ooxml-core

**Read, edit and write Word, Excel, PowerPoint and Visio files in pure TypeScript. Use the same document models in your app, scripts and AI tools.**

[![npm version](https://img.shields.io/npm/v/ooxml-core.svg)](https://www.npmjs.com/package/ooxml-core)
[![license](https://img.shields.io/npm/l/ooxml-core.svg)](https://github.com/ChristopherVR/ooxml/blob/main/LICENSE)
[![types](https://img.shields.io/npm/types/ooxml-core.svg)](https://www.npmjs.com/package/ooxml-core)
[![CI](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml/badge.svg)](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml)

[**Live demo**](https://christophervr.github.io/ooxml/) &nbsp;&middot;&nbsp;
[**Docs**](https://christophervr.github.io/ooxml/docs/) &nbsp;&middot;&nbsp;
[**Changelog**](https://github.com/ChristopherVR/ooxml/blob/main/src/core/CHANGELOG.md) &nbsp;&middot;&nbsp;
[**Report a bug**](https://github.com/ChristopherVR/ooxml/issues/new/choose)

</div>

`ooxml-core` powers [OOXML Office](https://github.com/ChristopherVR/ooxml#readme), an open-source Microsoft Office alternative. Import just the areas you need in a browser, worker, Node.js or Bun. Parsing and saving local files require no UI, native code or conversion service.

- **One structure for every format.** WordprocessingML, SpreadsheetML, PresentationML and Visio share one XML model, one packaging layer, and the same units, colour, geometry, DrawingML, chart and SmartArt code.
- **Visual fidelity.** Layout, themes, number formats and chart data are part of the document model. Save paths preserve many untouched parts and can report issues with unsupported content. See [known gaps](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-checklist.md).
- **Resource limits.** A shared ZIP reader and XML parser limit input size and reject DTDs. Formula, chart and diagram processing have work limits.
- **A real Excel engine.** A dependency-graph formula engine with dynamic arrays, `LET`, `LAMBDA` and more than 500 functions ([function list](https://github.com/ChristopherVR/ooxml/blob/main/docs/xlsx/functions.md)), number formats, and editing commands with undo.
- **Native AI tools.** Use the document operations below with your own model, or connect an agent through [MCP](https://www.npmjs.com/package/ooxml-mcp).

## Install

```bash
npm install ooxml-core
```

Optional peer dependencies turn on Node-only features; nothing else needs them.

| Peer              | Needed for                                                                                                 |
| ----------------- | ---------------------------------------------------------------------------------------------------------- |
| `node-forge`      | Signing PowerPoint packages and checking signer trust in Node (`ooxml-core/pptx/signature-node`)           |
| `@napi-rs/canvas` | Rasterising SVG pictures when a `.ppt` is saved in Node (`rasterizeSvgInNode` from `ooxml-core/pptx/node`) |

## Quick start

**Open a Word document, change it and save it**

```ts
import { loadDocx } from 'ooxml-core/docx';

const loaded = await loadDocx(bytes); // Uint8Array | ArrayBuffer
loaded.model.blocks; // paragraphs and tables
const saved = await loaded.save(); // parts the model does not cover are kept
```

**Fill a Word template**

```ts
import { loadDocx } from 'ooxml-core/docx';
import { mergeFields } from 'ooxml-core/docx/mail-merge';

const template = await loadDocx(bytes);
const { model, results } = await mergeFields(
	template.model,
	{ values: { Name: 'Ada' }, regions: { Items: [{ Item: 'Pen' }, { Item: 'Ink' }] } },
	{ unlink: true },
);
const filled = await template.save(model); // MERGEFIELD values, TableStart/TableEnd regions, HTML
```

See [filling a template](https://github.com/ChristopherVR/ooxml/blob/main/docs/docx/dev/mail-merge.md#filling-a-template), and [content control templates](https://github.com/ChristopherVR/ooxml/blob/main/docs/docx/dev/content-controls.md) for templates tagged with content controls.

**Build a PowerPoint deck**

```ts
import { PptxHandler } from 'ooxml-core/pptx';

const { handler, data, createSlide } = await PptxHandler.create({ title: 'Quarterly Review' });
data.slides.push(
	createSlide('Title Slide')
		.addPlaceholder('ctrTitle', 'Quarterly Review')
		.addPlaceholder('subTitle', 'Results and next steps')
		.build(),
);
const pptx = await handler.save(data.slides);
```

`PptxHandler.load` also imports simple text frames from zipped OpenDocument presentations (`.odp`).
Check `data.warnings` for `ODP_TEXT_ONLY_IMPORT` and save a separate PowerPoint copy.
Keep the original for formatting, notes, effects and embedded Basic modules.

**Read an Excel workbook, or stream one sheet of a very large one**

```ts
import { loadXlsx, readXlsxRows } from 'ooxml-core/xlsx';

const workbook = await loadXlsx(bytes);

for await (const { row, cells } of readXlsxRows(bytes, { sheet: 'Orders' })) {
	for (const { col, value, formula } of cells) {
		// zero-based row and col; memory does not grow with the sheet
	}
}
```

`loadWorkbook` from `ooxml-core/xlsx/load` also opens password-protected workbooks (`{ password }`), legacy `.xls` and CSV.

**Open a Visio drawing**

```ts
import { parseVsdx } from 'ooxml-core/visio';

const drawing = await parseVsdx(bytes);
for (const page of drawing.pages) console.log(page.name, page.shapes.length);
console.log(drawing.diagnostics); // what was approximated or left out
```

**Check a document's signatures**

```ts
import { signature } from 'ooxml-core/opc';

const summary = await signature.verifyPackageSignatureSummary(bytes); // any Office package
signature.isVerifiedSignatureState(summary.state);
```

**Compare two versions**

```ts
import { compareDocuments } from 'ooxml-core/docx';
import { compareWorkbooks, comparisonText, loadXlsx } from 'ooxml-core/xlsx';

const { bytes: redline } = await compareDocuments(v1, v2, { author: 'Reviewer' }); // tracked changes
console.log(comparisonText(compareWorkbooks(await loadXlsx(a), await loadXlsx(b))));
```

See [document comparison](https://github.com/ChristopherVR/ooxml/blob/main/docs/docx/dev/compare.md) and [workbook comparison](https://github.com/ChristopherVR/ooxml/blob/main/docs/xlsx/dev/compare.md).

## Native AI and automation

Use `ooxml-core/ai` for policy, provider checks and document guidance. Use `ooxml-core/automation` to inspect and edit files. A host chooses the model, what to send and when to accept an edit. The tools also work from an ordinary TypeScript program.

```ts
import { createXlsxFromSheets, readXlsxRange } from 'ooxml-core/automation';

const bytes = await createXlsxFromSheets([
	{
		name: 'Orders',
		rows: [
			['May', 'June', 'Change'],
			[26, 43, '=B2-A2'],
		],
	},
]);
const result = await readXlsxRange(bytes, 0, 'A2:C2');
console.log(result);
```

For identifiers such as `"001237"`, pass `{ preserveTypes: true }` as the second argument to `createXlsxFromSheets`. This keeps strings as text except for formulas starting with `=`. The workspace assistant and `xlsx_create` use this option for new workbooks.

- **Draft files.** Use `createDocxFromOutline` for headings, lists and tables, `createXlsxFromSheets` for typed cells and formulas, and `createPresentationFromOutline` from `ooxml-core/pptx` for editable slides with charts and speaker notes. Use `createVisioFromSteps` for a linear process diagram with connected shapes.
- **Review changes.** Use `createLiveToolHost` with a `review` callback to inspect proposed changes to open editors. Return `false` to discard an edit. Set `allowEdits` to a function returning `false` to disable writes.
- **Connect an agent.** The [MCP servers](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/mcp.md) expose file tools, guided workflows and a read-only mode. Use [the document skill](https://github.com/ChristopherVR/ooxml/blob/main/mcp/skills/ooxml-documents/SKILL.md) for cross-file checks.

## Areas

Every area is a subpath, so you load only what you use. The root entry groups the shared building blocks by namespace (`import { opc, units } from 'ooxml-core'`) and never pulls in a document format.

| Area         | Subpaths                                                                                                                                                                                                                                                | What it holds                                                                                                                                                                                                                                                                                                                                                                                            |
| ------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `docx`       | `/docx`, `/docx/embedded`, `/docx/picture-look-edit`, `/docx/shared-lists`, `/docx/shared-content`, `/docx/layout`, `/docx/load`, `/docx/mail-merge`, `/docx/content-controls`, `/docx/pdf-import`, `/docx/pdf-convert`, `/docx/pdf-export`, `/docx/ui` | WordprocessingML: model, parser, preserving writer, editing, review and comparison. `/docx/layout` is the DOM-free pagination engine (an approximation of Word); `/docx/load` adds encrypted `.docx` and legacy `.doc`; `/docx/pdf-export` is Save as PDF without the editor (Node included), measuring with the supplied font files.                                                                    |
| `xlsx`       | `/xlsx`, `/xlsx/load`, `/xlsx/collab`, `/xlsx/ui`, `/xlsx/ods`, `/xlsx/xlsb`, `/xlsx/links`, `/xlsx/pdf-export`                                                                                                                                         | SpreadsheetML: model, reader and preserving writer, formula engine, number formats, editing with undo, grid layout, pivots, slicers, auditing and comparison. `/xlsx/load` adds encrypted workbooks, `.xls` and CSV. `/xlsx/ods` reads and writes OpenDocument spreadsheets, `/xlsx/xlsb` reads binary workbooks, `/xlsx/links` holds Edit Links and connections, and `/xlsx/pdf-export` is Save as PDF. |
| `pptx`       | `/pptx`, `/pptx/node`, `/pptx/signature-node`, `/pptx/converter`, `/pptx/cli`, `/pptx/automation`, `/pptx/automation/object-model`, `/pptx/smartart-layouts`, `/pptx/designer`, `/pptx/ui`, `/pptx/pdf-export`, `/pptx/editor/*`                        | PresentationML: model, parser, writer, the slide builder, charts, SmartArt, media, converters, a CLI, signing and Node trust checks, and the PowerPoint automation tools.                                                                                                                                                                                                                                |
| `visio`      | `/visio`, `/visio/collab`, `/visio/ui`                                                                                                                                                                                                                  | Visio: `.vsdx` parsing and bounded editing, layers, data graphics, stencils, and a conservative preview of legacy `.vsd`.                                                                                                                                                                                                                                                                                |
| `opc`        | `/opc`, `/opc/compress-pictures`, `/opc/vba`                                                                                                                                                                                                            | Packaging: relationships, content types, the guarded zip reader, package comparison, document properties, URL policies and signature verification (`signature`). `/opc/compress-pictures` is Compress Pictures for OOXML packages, and `/opc/vba` keeps the VBA project part of a package.                                                                                                               |
| `xml`        | `/xml`                                                                                                                                                                                                                                                  | The shared XML model: strict parsing, serialization and namespace-aware helpers.                                                                                                                                                                                                                                                                                                                         |
| `drawingml`  | `/drawingml`, `/drawingml/text-warp`, `/drawingml/plain-picture`, `/drawingml/picture-look`, `/drawingml/model-import`, `/drawingml/word-art-edit`                                                                                                      | Format-neutral DrawingML: colour, fill, outline, effect, text-body and geometry readers and writers, and the theme model.                                                                                                                                                                                                                                                                                |
| `chart`      | `/chart`, `/chart/region-map`                                                                                                                                                                                                                           | Charts for every format: model, parser, writer, ChartEx, edits, embedded workbooks, the SVG painter and style presets.                                                                                                                                                                                                                                                                                   |
| `diagram`    | `/diagram`, `/diagram/builtin`, `/diagram/ui`                                                                                                                                                                                                           | SmartArt: the part model, layout engine, node edits, part writers and the built-in definitions. `/diagram/ui` is the small part a SmartArt UI needs before any diagram is drawn (strings, insert catalogue, design commands, node edits).                                                                                                                                                                |
| `pdf`        | `/pdf`, `/pdf/write`                                                                                                                                                                                                                                    | A DOM-free PDF reader (`openPdf`) that never runs the file's scripts or actions; `/docx/pdf-import` turns its output into an editable, approximate Word document. `/pdf/write` is the DOM-free vector PDF writer every product's Save as PDF paints into.                                                                                                                                                |
| `email`      | `/email`                                                                                                                                                                                                                                                | E-mail import: `parseEml` (RFC 5322 / MIME) and `parseMsg` (Outlook `.msg`, with compressed and HTML-encapsulating RTF bodies) into one message model, and `exportEmailPdf`, which prints it like Outlook's memo style, on request with the pages of its attached files. See [e-mail import](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/email.md).                                     |
| `crypto`     | `/crypto`                                                                                                                                                                                                                                               | ECMA-376 package encryption for every format (`decryptOoxmlPackage`, `encryptOoxmlPackage`, `isEncryptedOoxmlPackage`).                                                                                                                                                                                                                                                                                  |
| `collab`     | `/collab`, `/collab/light`                                                                                                                                                                                                                              | Real-time collaboration on Yjs: sessions, providers, awareness, transport-neutral sync and bounded update decoding. `/collab/light` is the part that loads no Yjs.                                                                                                                                                                                                                                       |
| `teams`      | `/teams`                                                                                                                                                                                                                                                | The OpenTeams workspace logic: channels and chat on Yjs, presence, WebRTC calls with pluggable signaling, and the `createTeamsClient` store.                                                                                                                                                                                                                                                             |
| `automation` | `/automation`, `/automation/node`, `/automation/add-ins`                                                                                                                                                                                                | Headless document tools shared by the MCP servers and assistants; `registerAutomationTools` registers them on an MCP server confined to one folder; `/automation/add-ins` reads Office Add-in manifests offline.                                                                                                                                                                                         |
| `vba`        | `/vba`, `/vba/run`, `/vba/run/excel`, `/vba/run/excel-edits`, `/vba/worker`, `/vba/worker-source`                                                                                                                                                       | The VBA project model of an Office package's macros over the MS-OVBA codec: read, list and edit modules, then save through `/opc/vba`. `/vba/run` is the page's side of running macros (`VbaRunner`), `/vba/worker` is the macro Worker, and `/vba/worker-source` is that Worker as text. Nothing runs unless the host starts a runner.                                                                  |
| `embedding`  | `/embedding`, `/embedding/onedrive`                                                                                                                                                                                                                     | Host contracts for embedding the editors (capabilities, customization, storage) and an optional OneDrive transport whose sign-in the host supplies.                                                                                                                                                                                                                                                      |
| `ai`         | `/ai`                                                                                                                                                                                                                                                   | The assistant policy a deployment sets (`normalizeAiPolicy`, `aiFeatureEnabled`, `checkAiEndpoint`, `userConnectionRefusal`). It makes no request.                                                                                                                                                                                                                                                       |
| `proofing`   | `/proofing`                                                                                                                                                                                                                                             | Checks spelling and grammar while people type, with the host's services                                                                                                                                                                                                                                                                                                                                  |
| `speech`     | `/speech`                                                                                                                                                                                                                                               | Pace, pauses, pitch and wording of a rehearsal                                                                                                                                                                                                                                                                                                                                                           |
| Shared       | `/units`, `/color`, `/geometry`, `/geometry/preset-shapes`, `/text`, `/math`, `/i18n`, `/i18n/japanese-korean`, `/ribbon`, `/digest`                                                                                                                    | Branded EMU, twip and point units; colour and contrast; preset shapes; text rules; Office Math to and from LaTeX; locales and translation; ribbon add-in contracts; digests and Office password hashes.                                                                                                                                                                                                  |

Legacy `.doc`, `.xls` and `.ppt` and the compound-file container come from the sibling package [`ole2`](https://github.com/ChristopherVR/ole2), inlined into the subpaths that read legacy files (`/docx/load`, `/xlsx/load`, `/pptx`, `/visio`). The main `xlsx` entry never imports it.

`loadDocument` from `/docx/load` also detects RTF and OpenDocument Text (`.odt`,
`.ott`, and flat `.fodt`) by content. These import to the Word model and save as
`.docx` through `save()`, `saveDocx()`, or the model writer. The conversion carries
font formatting and permitted embedded TrueType/OpenType faces into DOCX. It reads
font bytes in the source document and uses `mtx-decompressor` for EOT payloads.
External font references are not fetched.

## Safety and limits

- **Load limits.** `loadDocx` (`DEFAULT_DOCX_LOAD_LIMITS`), `loadXlsx` and `loadWorkbook` (`DEFAULT_XLSX_LOAD_LIMITS`) and `parseVsdx` take `limits` whose defaults refuse a zip bomb before it costs much; a workbook over a limit throws an error that `isWorkbookTooLargeError` recognises. Raise only what your files need.
- **Formula budgets.** A formula past its work or text budget returns `#NUM!` while the rest of the workbook still computes; `calculateOnOpen(workbook, { timeLimitMs })` bounds calculation on open.
- **Recalculation in slices.** `createEditSession` recalculates synchronously. With `calculationSlice` (milliseconds), edits made through `session.calculation.interactively(...)` and collaborators' changes may leave their recalculation paused; the host calls `session.calculation.resume(timeRemaining)` until it returns true (`onChange` reports `settledCalculation`). Meanwhile the other cells keep their previous values and `workbook.valuesStale` is set. The session's own reading methods, the writers and the exporters finish it first; other code that reads values calls `session.calculation.finish()`, or `finishCalculation(workbook)`.
- **Signatures.** `ooxml-core/opc` checks the signature value, every signed reference and that the signature covers the content, but trusts no signer, so an intact signature is `verified-untrusted`; a method it does not implement reports `unsupported`, never invalid. `inspectPptxDigitalSignatures` from `ooxml-core/pptx/signature-node` adds trust in Node, against roots you supply through `PPTX_VIEWER_TRUST_ROOTS_PEM` or `PPTX_VIEWER_TRUST_ROOTS_FILE` (none are built in).
- **Security problems:** report them privately, as [SECURITY.md](https://github.com/ChristopherVR/ooxml/blob/main/SECURITY.md) describes.

## Status

`ooxml-core` follows the [stability policy](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/stability.md): its public API is the subpaths in `exports`. The formats are implemented independently from the published specifications and from files Office saves. They do not claim Office parity or lossless export of content a model does not cover, and unsupported features are reported rather than hidden. Open gaps are listed in the [parity checklist](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-checklist.md).

## Privacy and network use

`ooxml-core` parses, edits and writes documents locally and collects no analytics or telemetry. It contacts another server only when you ask it to:

- a source URL you pass instead of bytes;
- collaboration or Teams servers you configure, and OneDrive when you set it up. An Excel room shares supported embedded Office files in full, even when shown as icons, and can retain old versions after deletion. A Word room shares inserted pictures, 3D models and Office objects. A PowerPoint room shares the pictures and media of the deck and, for participants who lack the file, the data behind its charts and objects.
- with `live` set on a OneDrive connection (off by default), an open file is followed: Microsoft Graph is asked for its revision, a WebSocket to the Microsoft host Graph names reports changes (`live: { notifications: false }` leaves it out), and the editor saves edits by itself;
- Excel `IMAGE` and `WEBSERVICE` formulas, only through a provider you supply (for example `createFetchImageProvider({ fetch, allowedOrigins })` as `providers.image`, or `createFetchWebserviceProvider` as `providers.webservice`); without one `IMAGE` returns `#BLOCKED!` and `WEBSERVICE` `#NAME?`, and the Excel editor passes no `WEBSERVICE` provider;
- in Node, the OCSP responder a signing certificate names, during `inspectPptxDigitalSignatures`; pass `{ checkRevocation: false }` to make no request, or `true` to ask about ECDSA certificates too.

In a web build, a few lazy pieces (Excel's non-English dictionaries, the XPath code for `FILTERXML`, Visio's TIFF decoder and embedded chart reader) load from the app's own origin and carry no document data. Linked pictures and media are not fetched unless the load allows linked content. `ooxml-core/email` makes no requests: pictures on the web in a message body are never downloaded. Every request is listed in [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md).

## Environments

- Node.js 22.3 or newer, and Bun.
- The last two major versions of Chrome, Edge, Firefox and Safari, and Safari 16.4 at least ([browser support](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/browser-support.md)).
- Every subpath ships ESM and CommonJS with TypeScript declarations.

## Documentation

- The [documentation hub](https://christophervr.github.io/ooxml/docs/) and the API guides for [Word](https://christophervr.github.io/ooxml/docx/api), [Excel](https://christophervr.github.io/ooxml/xlsx/api), [PowerPoint](https://christophervr.github.io/ooxml/pptx/core/) and [Visio](https://christophervr.github.io/ooxml/visio/api).
- [`ooxml-ui`](https://www.npmjs.com/package/ooxml-ui): the browser elements and editors built on this package. Every framework package is listed in the [ooxml README](https://github.com/ChristopherVR/ooxml#packages).
- [`ooxml-mcp`](https://www.npmjs.com/package/ooxml-mcp): the `ooxml-core/automation` tools for AI agents.
- [`docx-core`](https://www.npmjs.com/package/docx-core) and [`@christophervr/xlsx-core`](https://www.npmjs.com/package/@christophervr/xlsx-core): re-exports of `ooxml-core/docx` and `ooxml-core/xlsx` with their own stability snapshots.
- Contributing: [CONTRIBUTING.md](https://github.com/ChristopherVR/ooxml/blob/main/CONTRIBUTING.md), the [roadmap](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/roadmap.md) and [PROVENANCE.md](https://github.com/ChristopherVR/ooxml/blob/main/PROVENANCE.md).

## License

[Apache-2.0](https://github.com/ChristopherVR/ooxml/blob/main/LICENSE). Third-party notices are in [NOTICE](https://github.com/ChristopherVR/ooxml/blob/main/src/core/NOTICE) and [THIRD-PARTY-LICENSES](https://github.com/ChristopherVR/ooxml/blob/main/src/core/THIRD-PARTY-LICENSES).
