# Office tools and workflows over MCP

Choose a combined server or install just the adapter for the files you work with.

| Directory                     | Package          | CLI         |
| ----------------------------- | ---------------- | ----------- |
| `viewers/docx/mcp`            | docx-viewer-mcp  | docx-tools  |
| `viewers/xlsx/mcp`            | xlsx-viewer-mcp  | xlsx-tools  |
| `viewers/visio/mcp`           | visio-viewer-mcp | visio-tools |
| `viewers/pptx/packages/tools` | pptx-viewer-mcp  | pptx-tools  |
| `mcp`                         | ooxml-mcp        | ooxml-tools |

## Start with a review

```sh
npm install ooxml-mcp xlsx-viewer-mcp pptx-viewer-mcp
npx ooxml-tools --root /path/to/documents --formats xlsx,pptx --read-only
```

All five commands support `--root` and `--read-only`. Only the combined server takes
`--formats` (a comma-separated selection of `docx`, `xlsx`, `pptx` and `visio`). The default is
all four, so install every selected adapter. With `readOnly: true` or `--read-only` the server
registers only reads. It omits create, edit and export tools entirely. Reading can still expose
document content to the client and any model it uses. Choose the root accordingly.

## Prompts, resources and the document skill

An enabled format exposes a review prompt and, when supported and enabled, prompts for creating
and editing files. A prompt takes two strings, `filePath` and `request`. A new file needs an
unused path. A prompt returns instructions. Neither fetching a prompt nor reading its Markdown
guide opens a document. The subsequent tool calls use the normal path and permission checks.

| Format     | Prompts with writes enabled                                 | Guide                     |
| ---------- | ----------------------------------------------------------- | ------------------------- |
| Word       | `docx_review_file`, `docx_edit_file`, `docx_create_file`    | `ooxml://workflows/docx`  |
| Excel      | `xlsx_review_file`, `xlsx_edit_file`, `xlsx_create_file`    | `ooxml://workflows/xlsx`  |
| PowerPoint | `pptx_review_file`, `pptx_edit_file`, `pptx_create_file`    | `ooxml://workflows/pptx`  |
| Visio      | `visio_review_file`, `visio_edit_file`, `visio_create_file` | `ooxml://workflows/visio` |

For a client that supports skills, copy the whole [document skill](../../mcp/skills/ooxml-documents/SKILL.md)
directory from the combined package. It includes separate guides for [Word](../../mcp/skills/ooxml-documents/references/word.md),
[Excel](../../mcp/skills/ooxml-documents/references/excel.md), [PowerPoint](../../mcp/skills/ooxml-documents/references/powerpoint.md)
and [Visio](../../mcp/skills/ooxml-documents/references/visio.md). The skill works with the client's
configured MCP connection. It grants no additional access.

## Creating editable documents

- `docx_create` accepts either `paragraphs` or `blocks`. A block can be a title, heading (levels
  1 to 3), paragraph, bulleted list, numbered list or table. Tables take rectangular arrays of
  strings, up to 200 rows and 20 columns. The first row is a repeating header.
- `xlsx_create` accepts `sheets` for empty sheets or `data` for up to 50 named sheets with rows
  from A1. The workbook opens on the first sheet in `data`. Pass identifiers such as `"001237"` as strings,
  quantities as numbers and blanks as `null`. Strings starting with `=` are formulas. This operation accepts
  up to 100,000 filled cells and applies the same formula restrictions as edits.
- `create_presentation` builds a widescreen deck from up to 200 slides in one of six themes
  (`business`, `editorial`, `midnight`, `forest`, `vivid`, `minimal`). A slide has a title, speaker
  notes and one kind of content: `bullets`, a `table`, a `chart`, two `columns` to compare, one to four
  key `figures`, a `quote` or three to six `steps`. Bullets can also stand beside a chart or table as
  takeaways. A title without content becomes the cover, a section divider or the closing slide,
  with an optional `subtitle` and `byline`; `layout` overrides the choice.
  Text sits in the layouts' placeholders, and colours and fonts come from the deck's theme, so
  changing the theme restyles it. A table takes up to 10 rows and six columns. A line, bar,
  column, area, pie or doughnut chart takes up to 24 categories (six for pie and doughnut) and six
  series with one number per category, an optional number `format`, `scale` and `highlight`, and ships its
  data in an embedded workbook. Lists and tables too long for a slide continue on another one. Text
  that cannot fit at a readable size is refused with the slide to change.
- `visio_create` turns 2 to 12 ordered `steps` into a single sequence of shapes with glued
  connectors. Each label can have up to 60 characters. Use it for a linear process only.

Reopen the result. For a presentation, call `review_presentation` with `startSlide` and
`maxSlides` (default 20, maximum 50), following `nextSlide` until it is null. The review
uses unrotated top-level frames in CSS pixels and estimates text fit. Intentional bleed and
auto-fit can trigger warnings. Inspect with `export_slide_svg` before changing the layout.
Use `get_slide` with `includeChartData: true` for up to 24 cached categories and values per
series and six series per chart. A missing point is null. Check `truncated` before comparing
with source cells. The read does not refresh linked workbooks.

## Tools are headless functions in core

Word, Excel and Visio tools are defined once, in `ooxml-core/automation`
(`src/core/automation/tools/`): `docxTools`, `xlsxTools` and `visioTools`, also grouped as
`automationTools` and looked up with `findAutomationTool(name)`. Each definition carries its name,
description, kind (`read`, `create`, `edit` or `export`), accepted extensions, its parameters (a Zod
raw shape as `input`, and JSON Schema from `jsonSchema()`) and `run`, a function over the file's
bytes that validates its parameters itself. Reads never return bytes; edits return the new bytes
with a report (warnings, results); exports return the bytes of a file in another format (its
`outputExtension`, such as `.pdf`) with a report, and are not offered on a live editor. No parameter
is a file path: where the bytes come from is the caller's business. So the MCP servers, the suite's
assistant and a host's own backend call the same code and get the same validation and bounds. A host
that has an editor open on screen can run the same tools against it with `createLiveToolHost` (see
`docs/shared/embedding.md`, "Letting your assistant drive the open editor").

`ooxml-core/automation/node` adds the local filesystem: `runAutomationFileTool(files, tool, params)`
runs a tool on a file confined to a root (reads never write, creates never overwrite, edits replace
the source atomically unless `outputPath` is given, exports write a new file at the required
`outputPath` and never overwrite; a Word read, edit or export tool also takes a `.dotx` template,
read or exported as the new document it makes, and an edit writes that document to `outputPath`, a new `.docx`, leaving
the template unchanged), and `registerAutomationTools(server, tools, { rootDir })` registers a list
on an MCP SDK server with `filePath` (and `outputPath` for edits and exports), the read-only and
destructive hints, JSON text results and tool errors. Core types that server structurally and never
imports the MCP SDK at runtime. Set `workflows: true` to register prompts and resources on
servers with the corresponding SDK methods. Tool metadata exposes `schemaVersion`, `format`
and `kind` under `_meta`.

A path is judged on its text before any filesystem call, so a refused path is never contacted.
Use a path relative to the root, or an absolute path inside it, in any spelling that resolves there
(through a link, a Windows short name, or the real path of a linked root). UNC and device paths,
`..` that leaves the root and, on Windows, drive-relative paths, alternate data streams (any `:` in a
segment), device names such as `NUL` and segments ending in a dot or space all return the same error,
`Path is outside the configured root`. POSIX systems allow those names, so they are ordinary files
there. An absolute path outside the root is resolved on the local disk to decide, and gets the same
error. Links are then resolved and checked against the root as well.

The standalone packages are therefore thin: each `registerTools` is one call to
`registerAutomationTools` with its format's list, plus its stdio CLI. A new tool, a schema change
or a bound belongs in core, with its tests in `src/core/automation/`, never in a package.

The OOXML package composes the standalone packages' `registerTools` exports.
It supports all four formats by default, or an explicit subset. A selected package
that is missing or incompatible fails startup with an installation message.
Importing a package never starts a stdio transport; each CLI does so explicitly.

## Schema versions

Every tool has an integer `version` (`AutomationTool.version`, default 1), sent to MCP clients as
`_meta.schemaVersion`. Raise it when a change is breaking (a renamed tool, a new required input, a
changed input type, narrowed bounds, a changed result shape); optional additions leave it alone.
`src/core/automation/tool-schemas.test.ts` snapshots every tool's name, kind, version and JSON
input schema (docx, xlsx, visio) in `src/core/automation/__snapshots__/`; pptx has its own snapshot under `src/core/pptx/automation/__tests__/`, so a schema change
is a visible diff. See [stability.md](../project/stability.md).

## Coverage

- Word: `docx_inspect` (blocks, headers, footers and notes, stable paragraph ids, runs),
  `docx_list_form_fields`, `docx_find_text` (text or a regular expression across run boundaries,
  in every story, at most 1,000 matches, default 100, each with its paragraph id, the
  `{runIndex, offset}` where it starts and ends, and the text around it; `total` counts every
  match, also past the limit; a regular expression is refused when it can backtrack
  catastrophically: over 200 characters, more than one unbounded quantifier, a repeated group
  holding a quantifier or an alternative such as `(a+)+`, a backreference, or more than 10,000
  choices from quantifiers and alternatives at each position (an unbounded one counts as 1,000); it searches the first 10,000 characters of each paragraph
  and stops after 2 seconds in all, `unsearched` counting the paragraphs it did not finish),
  `docx_list_fields` (each field's paragraph id, first run, id (`fieldInstanceId`, as the editor's
  `reveal` takes it), instruction and shown result, in every story, at most 10,000, default 1,000; a field of the body
  or a table whose result spans blocks, such as a TOC or a merge field whose result is a table,
  also gives `endParagraphId`, the paragraph of its `end` marker; its result is read from the
  10,000 runs from its `begin` marker and cut after 10,000 characters), `docx_create`, `docx_set_run_text` (ordinary runs only),
  `docx_suggest_run_text` (the same edit as tracked changes), `docx_fill_form_fields`,
  `docx_insert_field` (a `w:fldSimple` such as a MERGEFIELD, IF or DATE at a character offset of an
  ordinary run, taking its formatting and its rich text content controls; fields whose result comes
  from outside the document are refused, under any spelling Word reads (any case, quoted, after a
  backslash): INCLUDETEXT and its older name INCLUDE, INCLUDEPICTURE and IMPORT, LINK, DDE and
  DDEAUTO, which read a file, reach a network path or start a program when Word updates them, and DATABASE,
  FILESIZE, TEMPLATE, USERNAME, USERINITIALS, USERADDRESS, INFO, RD and PRINT), `docx_remove_field` (the
  innermost field holding a run, keeping its result as plain text unless `keepResult` is false;
  a field of the body or a table whose result spans blocks is reached from any of its runs, its
  result kept as plain content, tables included, or deleted with the text after it joining the
  text before it), `docx_set_run_format` (bold, italic, underline, caps, small caps, highlight, shading, color, font
  and size set or removed on a range of runs of one paragraph, field results included),
  `docx_insert_paragraph` (before or after a paragraph of the body or a table cell, with its
  neighbour's formatting as Word's Enter, or an existing style; returns the new id),
  `docx_delete_paragraph` (refused where the document would break: the last paragraph of a story or
  cell, a section end, a field, bookmark or comment reaching past it, a note reference),
  `docx_delete_paragraphs` (consecutive blocks from one paragraph to another, tables included, or
  paragraphs of one cell, their bookmarks moved to the paragraph after them unless `keepBookmarks`
  is false),
  `docx_split_run` (two runs with the same formatting), `docx_wrap_content_control` (a new rich
  text, plain text, checkbox, list or date control around runs of a paragraph, or a rich text
  control around consecutive body paragraphs or a row of a body table, with its tag, title, lock
  and items),
  `docx_unwrap_content_control` (removes a control, keeping its content),
  `docx_set_content_control_properties` (tag, title, lock, list items, date format),
  `docx_accept_revisions` (every tracked change, or one reviewer's), `docx_set_track_changes` (the
  tools that write directly refuse a document recording changes: turn it off first) and
  `docx_export_pdf` (Word's Save as PDF, all pages or a range, with a report of substituted fonts
  and approximations; fonts the document does not embed are measured with estimated metrics). For
  custom XML parts (data an application stores in the document and reads back, which data-bound
  content controls show): `docx_list_custom_xml_parts`, `docx_set_custom_xml_part` (creates or
  replaces the part named by its root namespace, keeping its store id; well-formed UTF-8 up to
  1,000,000 characters, no DTD or entities) and `docx_remove_custom_xml_part` (refused while
  controls are bound to it). `docx_find_text`, `docx_list_fields`, `docx_set_run_text`,
  `docx_suggest_run_text` and the two field tools reach every story: the body, tables and nested
  tables, headers, footers, footnotes, endnotes and text boxes, by the paragraph ids
  `docx_inspect` lists (a header's are `wordheader1xml-p0`, a footnote's `fn2-p0`); the two reads
  give a header or footer several sections share once, and the field tools edit every section's
  copy of it alike; the format, paragraph, split and wrap tools reach the body and its tables'
  cells. A new control, inline or block, nests inside the controls the whole passage is in and
  around those wholly in it, as Word does; only a rich text or group control holds others, and a
  passage that cuts a control or lies in one whose content is locked, or runs in a hyperlink, are
  refused. An inline control takes a field only whole, in rich text. Paragraph ids are positions:
  after an insertion or a deletion, the ids that follow change.
- Excel, reads first and every read bounded: `xlsx_inspect` (sheets and their sizes; start here),
  `xlsx_read_range` (at most 10,000 cells), `xlsx_read_filled_cells` (one sheet or all, at most
  10,000 cells, default 2,000, with per-sheet totals and omitted counts; the function behind it,
  `readXlsxFilledCells`, takes `hidden: 'omit'` to leave hidden sheets, rows and columns out and
  count them, as the suite's assistant does), `xlsx_find` (at most
  1,000 matches plus the total) and `xlsx_read_table` (at most 10,000 cells); then
  `xlsx_create` and `xlsx_set_cells` (at most 10,000 inputs, recalculated by the core).
  `xlsx_propose_edits` (read-only: the diff of a list of edits and a sealed proposal) and
  `xlsx_apply_proposal` (applies an approved proposal to the unchanged file), see
  `docs/shared/agent-edit-review.md`.
- Visio: `visio_create` (linear processes), `visio_inspect` (binary image payloads omitted) and `visio_edit`, an atomic batch of
  the supported text and conservative geometry edits.

Unsupported edits reject and core warnings and diagnostics are returned. These APIs do not imply
Word, Excel or Visio parity or lossless export.

### Formulas an agent may write

`xlsx_set_cells`, `xlsx_propose_edits` and `xlsx_apply_proposal` (schema version 2) refuse a
formula, in a cell or a defined name, that can reach outside the workbook (`WEBSERVICE`,
`FILTERXML`, `HYPERLINK`, `IMAGE`, `RTD`, `CALL`, `REGISTER`, `STOCKHISTORY`, the `CUBE`
functions, `PY` and the import functions of other spreadsheet applications), calls an XLL add-in
function (`_xll.Name`), evaluates text as a formula or runs code, DDE or file access through the
Excel 4.0 macro functions a defined name can call (`EVALUATE`, `EXEC`, `RUN`, `INITIATE`,
`FOPEN`, `FWRITE` and similar), sends cell data to an AI service (`COPILOT`, `TRANSLATE`,
`DETECTLANGUAGE`) or refers to another workbook or a file path, and one the formula parser cannot
read (a DDE link, for example). The check reads the
formula with the core's parser (`formulaPolicyIssue` in `ooxml-core/xlsx`), so a function is found
wherever its name appears: called, passed by name to `MAP`, `LET` or `LAMBDA`, or written with a
storage prefix such as `_xlfn._xlws.`. Text inside a string literal is never a match. The same
policy applies to `createXlsxFromSheets`, `setXlsxCells`, `applyXlsxEdits` and the proposal
functions, and the error names the cell.

The opt-out is the host's, never the caller's: a host that trusts every caller registers
`createXlsxTools({ formulas: 'unrestricted' })` instead of `xlsxTools`, or passes
`{ formulas: 'unrestricted' }` to the functions. No tool parameter turns the check off.

XLSX inspection reports, per sheet, its state (`visible`, `hidden`, `veryHidden`), its used
range (the cells it stores, formatting included) with row and column counts, and its tables
(name, range, header and totals rows); it also reports the active sheet and the defined names
(hidden names are left out; a sheet-scoped name carries `sheetIndex`). Tables per sheet and
names are capped at 500 each, and `tablesOmitted` and `definedNamesOmitted` count the rest.
A range read returns, for each cell, its value and formula, the text as the grid displays it
(the cell's number format applied by the core formatter), the number format code (absent for
General) and, for date and time formats, the value in ISO 8601 without a time zone (`2024-04-03`,
`10:30:00` or `2024-04-03T10:30:00`; durations such as `[h]:mm` have none).
`xlsx_find` (`findXlsxCells`) searches the way Excel's Find does (formulas as typed or values as displayed,
match case, whole cell, `*` `?` `~` wildcards, optionally one sheet or range) and returns at most
1,000 matches, each with its sheet, address and the same cell view, plus the total count.
`xlsx_read_table` (`readXlsxTable`) reads a table by name (ignoring case, as Excel does): its sheet, range, header
and totals rows, column names and cells (at most 10,000, as a range read).

PowerPoint uses the same definitions: `pptxTools` in `ooxml-core/pptx/automation`
(`src/core/pptx/automation/catalogue/`), registered by `pptx-viewer-mcp` with the same
`registerAutomationTools` call. It keeps established names such as `get_slide`. Most tools wrap a core
function (`(ctx, params) => ToolResult`). The deck is
loaded from the bytes, the function runs, and an edit that marked the deck dirty returns the
saved bytes; one that changed nothing (a list action) writes nothing. Most reads and edits accept `.pptx`, `.pptm`, `.ppsx`, `.ppsm`, `.potx`, `.potm`
and `.ppam`. Legacy `.ppt` is read-only. Check each tool’s accepted extensions and the save warnings. `convert_to_markdown` takes a
relative `outputDir` only (it prefixes media links; nothing is written). The `pptxTools` list is
kept out of `ooxml-core/automation` so that entry never pulls in the PowerPoint bundle. The
PowerPoint assistant in `ooxml-ui` runs the same core tool functions and schemas on the open,
in-memory deck rather than on bytes.

`manage_table_structure` adds and removes rows and columns, merges an area of cells
(`mergeCells`: `row`, `col`, `rowCount`, `columnCount`) and splits a cell (`splitCell`).
`format_table_cells` sets borders and margins in points, `set_shape_adjustments` sets adjust handles
by guide name in raw guide values, and `list_custom_xml_parts`, `set_custom_xml_part` and
`remove_custom_xml_part` work on the presentation or one slide as the `docx_` tools do on a document
(both use `src/core/opc/custom-xml-parts.ts`). The custom XML tools need the package, so they are not
in the panel assistant, and `list_custom_xml_parts` does not read `.ppt`.

A tool that needs several steps can be written against the headless object model in
`ooxml-core/pptx/automation/object-model`: `objectModelTool` wraps such a function as an automation
tool. See [Object Model](../pptx/packages/object-model.md).

Every MCP package declares `ooxml-core` (and the combined server its viewer packages) as
`workspace:*`, so the workspace always tests them against the core in this checkout. Publishing
rewrites each to `^<version on disk>` in the packed manifest, and a package waits for a sibling
released in the same run to reach npm, so a tool change in core and the packages that register it
land in one commit and one release. The standalone packages ship JavaScript source and
declarations (the PowerPoint one is built), so no other step is needed.
Tests are excluded from npm tarballs. Install a standalone package's dependencies
and run `npm test` inside its `mcp/` directory to exercise protocol contracts.
Core round-trip, edit and filesystem tests live in `src/core/automation/`.

See [combined server usage](../../mcp/README.md) for installation and selection.
