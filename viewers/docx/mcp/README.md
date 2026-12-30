# docx-viewer-mcp

**Give an AI agent Word tools to inspect documents, draft reports, fill forms and propose tracked edits in a folder you choose.**

[![npm version](https://img.shields.io/npm/v/docx-viewer-mcp.svg)](https://www.npmjs.com/package/docx-viewer-mcp)
[![license](https://img.shields.io/npm/l/docx-viewer-mcp.svg)](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/LICENSE)

[Documentation](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/mcp.md) · [Changelog](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/mcp/CHANGELOG.md) · [Report a bug](https://github.com/ChristopherVR/ooxml/issues)

## Install

```bash
npm install docx-viewer-mcp
```

Or run it without installing through `npx` (below). It needs Node.js 22.3 or newer, on Windows, macOS or Linux, and ships plain JavaScript with type declarations.

## Client configuration

The CLI is `docx-tools`. Add it to any MCP client that starts stdio servers:

```json
{
	"mcpServers": {
		"docx": {
			"command": "npx",
			"args": ["-y", "--package=docx-viewer-mcp", "docx-tools", "--root", "/path/to/documents"]
		}
	}
}
```

`--root <dir>` (or `--root=<dir>`, or a bare first argument) sets the folder the tools may use. Without it the server uses the current directory and says so on stderr.

To add the Word tools to a server of your own, use the library entry; importing it starts no transport:

```ts
import { createServer, registerTools } from 'docx-viewer-mcp';

const server = createServer({ rootDir: '/path/to/documents' }); // a server of its own
registerTools(existingServer, { rootDir: '/path/to/documents' }); // or on a server you already have
```

The combined [`ooxml-mcp`](https://www.npmjs.com/package/ooxml-mcp) server calls this same `registerTools`.

## Workflows

Start with `docx_find_text` and `docx_inspect` to identify a paragraph and run. Choose `docx_suggest_run_text` for a tracked suggestion. To draft a new report, pass `blocks` to `docx_create` with titles, headings, paragraphs, bulleted or numbered lists and tables. Each table takes rectangular `rows` of strings with a repeating header. Plain `paragraphs` still work.

Choose `docx_review_file`, `docx_edit_file` or `docx_create_file` in a client that supports MCP prompts. Supply `filePath` and `request`. The guide at `ooxml://workflows/docx` lists the steps. Retrieving a prompt or guide opens no files.

Add `--read-only` to the command or set `readOnly: true` in the server options to expose only read tools and the review workflow. The [combined server and document skill](https://www.npmjs.com/package/ooxml-mcp) cover tasks spanning several formats.

## Tools

| Group  | Tool                                  | What it does                                                                                                                                                                                                                                                                                                     |
| ------ | ------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Read   | `docx_inspect`                        | Lists the blocks of the body, headers, footers and notes with stable paragraph ids, runs, properties and warnings.                                                                                                                                                                                               |
| Read   | `docx_list_form_fields`               | Lists content controls and legacy form fields with their ids, kinds, values and choices, and any editing restriction.                                                                                                                                                                                            |
| Read   | `docx_find_text`                      | Finds text or a bounded regular expression across run boundaries in every story; each match gives its paragraph id, the run and offset where it starts and ends, and the text around it.                                                                                                                         |
| Read   | `docx_list_fields`                    | Lists the fields of every story with their paragraph id, first run, instruction (nested fields in braces) and the text they show; a field whose result spans blocks (a TOC, a table) also gives the paragraph where it ends.                                                                                     |
| Create | `docx_create`                         | Creates a document from structured `blocks` or plain `paragraphs`.                                                                                                                                                                                                                                               |
| Edit   | `docx_set_run_text`                   | Sets the text of one ordinary run, in the body, a table, a header, footer, note or text box, and keeps its formatting.                                                                                                                                                                                           |
| Edit   | `docx_suggest_run_text`               | Proposes new text for runs as tracked changes (with an optional `author`), which the user accepts or rejects in Word.                                                                                                                                                                                            |
| Edit   | `docx_fill_form_fields`               | Fills form fields by id: text, a checkbox, a choice or a `YYYY-MM-DD` date. If any value is refused nothing is written, unless `partial` is set.                                                                                                                                                                 |
| Edit   | `docx_insert_field`                   | Inserts a field (`MERGEFIELD`, `IF`, `DATE`...) as a `w:fldSimple` at a character offset of an ordinary run in any story, which it splits; the field takes the run's formatting. Fields whose result comes from outside the document (`INCLUDETEXT`, `INCLUDEPICTURE`, `LINK`, `DDE`, `DDEAUTO`...) are refused. |
| Edit   | `docx_remove_field`                   | Removes the field holding a run and keeps its result as plain text (as Word's Unlink), or deletes it with `keepResult: false`; a field whose result spans blocks is reached from any of its runs.                                                                                                                |
| Edit   | `docx_insert_paragraph`               | Inserts a paragraph before or after another, with its neighbour's formatting (as Word's Enter) or an existing style, and returns its id.                                                                                                                                                                         |
| Edit   | `docx_delete_paragraph`               | Deletes a paragraph, unless the document would break (the last paragraph of a story or cell, a section end, a field or bookmark reaching past it).                                                                                                                                                               |
| Edit   | `docx_delete_paragraphs`              | Deletes consecutive blocks from one paragraph to another, tables included, and moves their bookmarks to the next paragraph unless `keepBookmarks` is false.                                                                                                                                                      |
| Edit   | `docx_split_run`                      | Splits a text run in two at a character offset, both keeping its formatting.                                                                                                                                                                                                                                     |
| Edit   | `docx_wrap_content_control`           | Wraps runs of a paragraph, consecutive body paragraphs or a table row in a new content control (rich text, plain text, checkbox, list or date) with a tag, title, lock and items, and returns its id. A new control nests inside or around existing ones; runs in a hyperlink are refused.                       |
| Edit   | `docx_unwrap_content_control`         | Removes a content control, named by its id or tag, and keeps its content with its formatting.                                                                                                                                                                                                                    |
| Edit   | `docx_set_content_control_properties` | Changes a content control's tag, title, lock, list items or date format.                                                                                                                                                                                                                                         |
| Read   | `docx_list_custom_xml_parts`          | Lists the custom XML parts with their root namespace and element, store id, schema references and bound controls.                                                                                                                                                                                                |
| Edit   | `docx_set_custom_xml_part`            | Creates or replaces the custom XML part named by its root namespace (its store id and bindings kept). Well-formed UTF-8, no DTD or entities.                                                                                                                                                                     |
| Edit   | `docx_remove_custom_xml_part`         | Removes a custom XML part by namespace or store id, unless content controls are bound to it.                                                                                                                                                                                                                     |
| Edit   | `docx_set_run_format`                 | Sets or removes (`null`) bold, italic, underline, caps, small caps, highlight, shading, color, font and size on a range of runs, a field's result included.                                                                                                                                                      |
| Edit   | `docx_accept_revisions`               | Accepts every tracked change, or only those by `author`, in the body, headers, footers, notes and text boxes; returns how many were accepted and how many remain.                                                                                                                                                |
| Edit   | `docx_set_track_changes`              | Turns Track Changes on or off. The tools that write directly refuse a document recording changes.                                                                                                                                                                                                                |
| Export | `docx_export_pdf`                     | Saves the document as a PDF at `outputPath` (all pages, or `pages` from one to another) and returns the report: pages, substituted fonts, characters no font could write, approximations.                                                                                                                        |

Every tool takes a `filePath` under the root; edit tools also take an optional `outputPath`, and `docx_export_pdf` a required one. A `.dotx` template is accepted by the read, edit and export tools, read or exported as the new document it makes; an edit to it writes that document to `outputPath`, which is then required and must be a new `.docx`, and the template never changes. The tools, their schemas and their bounds are `docxTools` in `ooxml-core/automation`, shared with the Office suite's assistant and any host backend, and their schemas are versioned (see [MCP tools](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/mcp.md) and the [stability policy](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/stability.md#mcp-schema-versioning)).

## Safety and limits

- **Confined to the root.** Every path must resolve inside the root, links and real paths included, and use a supported extension. UNC and device paths and paths starting with a backslash are refused everywhere; on Windows, so are names Windows would reinterpret (reserved characters, trailing dots or spaces, device names such as `NUL`, and drive-relative forms such as `C:x`).
- **Never overwritten by accident.** `docx_create` never replaces an existing file. Edit tools update the source unless `outputPath` names another `.docx`, and an edit that changes nothing writes nothing. `docx_export_pdf` never replaces an existing file either.
- **Written atomically.** Output goes to a temporary file that replaces the target only once it is complete. Files over 64 MiB are refused.
- **Checked by the core.** Documents open through the core's guarded zip reader and size limits, edits the core cannot save safely are refused, and unsupported features come back as warnings.
- **Narrow on purpose.** A draft can include native tables. Edits to existing files cover specific operations such as run formatting, fields and revisions. A run that holds a field, a picture, an equation or a revision is refused rather than rewritten. Saving keeps the parts the model does not cover, but it is not a lossless round trip for every feature Word can write; see the [preservation guarantee](https://christophervr.github.io/ooxml/docx/preservation).

## Privacy and network use

The server makes no network request of its own: it reads and writes files under its root only and talks to the MCP client over stdio. The server rejects UNC paths supplied to tools before filesystem access. Use a local root to avoid accessing network storage. Your MCP client controls which results it shares with a model. Nothing collects analytics or telemetry. See [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md#mcp-servers-mcp-and-the-viewers-mcp-packages).

## Documentation

- [MCP tools](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/mcp.md): every server, tool and bound.
- [`ooxml-mcp`](https://www.npmjs.com/package/ooxml-mcp): one server with the Word, Excel, PowerPoint and Visio tools.
- [`docx-core`](https://www.npmjs.com/package/docx-core): the Word model, for code that edits documents directly.
- The Word editors: [`docx-react-viewer`](https://www.npmjs.com/package/docx-react-viewer), [`docx-vue-viewer`](https://www.npmjs.com/package/docx-vue-viewer), [`docx-angular-viewer`](https://www.npmjs.com/package/docx-angular-viewer), [`docx-svelte-viewer`](https://www.npmjs.com/package/docx-svelte-viewer), [`docx-solid-viewer`](https://www.npmjs.com/package/docx-solid-viewer) and [`docx-vanilla-viewer`](https://www.npmjs.com/package/docx-vanilla-viewer), in the [ooxml repository](https://github.com/ChristopherVR/ooxml#readme).

## License

[Apache-2.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/LICENSE). See [NOTICE](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/NOTICE) for attributions.
