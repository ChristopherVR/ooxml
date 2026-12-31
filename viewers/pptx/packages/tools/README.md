# pptx-viewer-mcp

**Build editable PowerPoint decks with an AI agent. Inspect chart values, check slide layouts and export previews from files in a folder you choose.**

[![npm version](https://img.shields.io/npm/v/pptx-viewer-mcp.svg)](https://www.npmjs.com/package/pptx-viewer-mcp)
[![license](https://img.shields.io/npm/l/pptx-viewer-mcp.svg)](https://github.com/ChristopherVR/ooxml/blob/main/viewers/pptx/LICENSE)
[![types](https://img.shields.io/npm/types/pptx-viewer-mcp.svg)](https://www.npmjs.com/package/pptx-viewer-mcp)

[Documentation](https://christophervr.github.io/ooxml/pptx/packages/mcp) · [Changelog](https://github.com/ChristopherVR/ooxml/blob/main/viewers/pptx/packages/tools/CHANGELOG.md) · [Report a bug](https://github.com/ChristopherVR/ooxml/issues)

The tools are `pptxTools` from `ooxml-core/pptx/automation`, registered with the same `registerAutomationTools` call as the Word, Excel and Visio servers, so the PowerPoint viewers' built-in assistant runs the same code.

## Install

Nothing to install for an MCP client: it runs the server with `npx`. A global install (`npm install -g pptx-viewer-mcp`) provides the same server as the `pptx-tools` command. To use the tools from your own code:

```bash
npm install pptx-viewer-mcp
npm install yjs # only for the collaboration codec
```

## Client configuration

Point your MCP client (Claude Desktop, Claude Code, Cursor or any client that launches stdio servers) at the server:

```json
{
	"mcpServers": {
		"pptx": {
			"command": "npx",
			"args": ["pptx-viewer-mcp", "--root", "/path/to/decks"]
		}
	}
}
```

Set the document folder with `--root <dir>` (or `--root=<dir>`). Without it the server uses the `PPTX_TOOLS_ROOT` environment variable, else the working directory, with a warning on stderr. To host the tools in your own server or transport, use `createServer({ rootDir })` or `registerTools(server, { rootDir })` from `pptx-viewer-mcp/mcp`.

## Workflows

Start with `review_presentation` to see slide titles, dimensions, chart and table counts and possible text or boundary problems. Follow `nextSlide` with `startSlide`. Use `get_slide` with `includeChartData: true` for cached data (up to 24 categories and 6 series). Check `truncated` before drawing conclusions.

Pass `slides` to `create_presentation` to build an editable 16:9 deck. Pick a `theme` (`business`, `editorial`, `midnight`, `forest`, `vivid` or `minimal`). Each slide takes a `title`, optional `notes` and one of `bullets`, `table`, `chart` (line, bar, column, area, pie or doughnut), `columns`, `figures`, `quote` or `steps`. Bullets can also stand beside a chart or table. A native chart includes its own editable workbook. Check the result with `validate_presentation`, `run_accessibility_check` and `export_slide_svg`. The layout estimates cover visible, unrotated top-level frames. A rendered slide still needs a visual check.

Choose `pptx_review_file`, `pptx_edit_file` or `pptx_create_file` in a client that supports MCP prompts. Supply `filePath` and `request`. The guide at `ooxml://workflows/pptx` lists the steps. Retrieving a prompt or guide opens no files.

Add `--read-only` to the command or set `readOnly: true` in the server options to expose only read tools and the review workflow. The [combined server and document skill](https://www.npmjs.com/package/ooxml-mcp) cover tasks spanning several formats.

## Tools

Every tool takes a `filePath` relative to the root.

| Group            | Tools                                                                                                                                                                                                                                                                                                                                 |
| ---------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Slides           | `create_presentation` `review_presentation` `get_slide` `add_slide` `delete_slides` `reorder_slides` `duplicate_slide` `update_slide_properties` `set_slide_transition` `set_canvas_size`                                                                                                                                             |
| Elements         | `add_element` `update_element` `rename_element` `delete_elements` `arrange_elements` `clone_element` `set_element_animation` `group_elements` `ungroup_elements` `batch_update_elements` `set_element_lock` `replace_geometry` `set_shape_adjustments` `update_element_style`                                                         |
| Tables           | `update_table_cells` `manage_table_structure` `format_table_cells` `set_table_style_section` `create_table_style` `delete_table_style` `assign_table_style`                                                                                                                                                                           |
| Text and review  | `find_text` `replace_text` `manage_comments` `manage_hyperlinks` `run_accessibility_check`                                                                                                                                                                                                                                            |
| Charts           | `create_chart` `update_chart` `add_chart_series` `remove_chart_series` `update_chart_series_data` `format_chart_data_point` `format_chart_data_label` `format_chart_series` `set_chart_helper_line` `set_chart_color_map_override` `chart_user_shape_list` `chart_user_shape_add` `chart_user_shape_update` `chart_user_shape_remove` |
| Themes, layouts  | `get_theme_info` `apply_theme_preset` `update_theme_colors` `update_theme_fonts` `get_layouts` `apply_layout` `find_placeholders` `apply_template`                                                                                                                                                                                    |
| Deck             | `get_metadata` `update_metadata` `get_presentation_properties` `update_presentation_properties` `manage_sections` `manage_custom_shows` `manage_smart_art` `list_custom_xml_parts` `set_custom_xml_part` `remove_custom_xml_part` `validate_presentation` `repair_presentation`                                                       |
| Embedded objects | `ole_get_content` `ole_set_sheet_cell` `ole_set_document_paragraph` `ole_set_deck_slide_title` `ole_replace_file` `ole_set_object_name`                                                                                                                                                                                               |
| Export           | `convert_to_markdown` `export_to_svg` `export_slide_svg` `export_to_json` `import_from_json`                                                                                                                                                                                                                                          |

The in-memory tools are also available as camelCase functions in the package root (`replaceText`, `addSlide`, `getOleContent`; some carry a `T` suffix, such as `addChartSeriesT`, `setElementLockT` and `findPlaceholdersT`): deck data in, changed data out, no file access of its own. `PptxHandler` is re-exported, so one install loads and saves too:

```ts
import { readFile, writeFile } from 'node:fs/promises';

import { PptxHandler, replaceText } from 'pptx-viewer-mcp';

const file = await readFile('deck.pptx');
const handler = new PptxHandler();
const pptxData = await handler.load(
	file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength),
);

const {
	pptxData: updated,
	dirty,
	result,
} = replaceText({ pptxData }, { query: 'Draft', replacement: 'Final' });
if (dirty) await writeFile('deck.pptx', await handler.save(updated.slides));
console.log(result.replacementCount);
```

`executeToolWithContext(filePath, context, tool)` runs the load, tool and save cycle through a `FileSystemProvider` you supply, or writes into a live Y.Doc through a `collaboration` provider. `pptx-viewer-mcp/schemas` has every tool's Zod input schema and `pptx-viewer-mcp/codec` the `PptxCodec` between a Y.Doc and `.pptx` bytes. The [tools reference](https://christophervr.github.io/ooxml/pptx/packages/mcp) gives each tool's parameters.

## Safety and limits

- Every path is confined to the root and judged on its text before any filesystem call: `..` that leaves the root, UNC and device paths and, on Windows, drive-relative paths, alternate data streams, device names such as `NUL` and segments ending in a dot or space are refused with `Path is outside the configured root`. Links are resolved and checked against the root too.
- Most tools read and edit `.pptx`, `.pptm`, `.ppsx`, `.ppsm`, `.potx`, `.potm` and `.ppam`. Legacy `.ppt` files are read-only. Creation produces `.pptx`. An edit that changed nothing writes nothing.
- Files over 64 MiB are refused, on read and on write.
- `convert_to_markdown` takes a relative `outputDir` only and writes nothing.

## Privacy and network use

The server talks to its client over stdio and makes no network request of its own. It reads and writes files under its root, and does not fetch a deck's linked pictures. The server rejects UNC paths supplied to tools before filesystem access. Use a local root to avoid accessing network storage. Your MCP client controls which results it shares with a model. Nothing collects analytics or telemetry. See [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md#mcp-servers-mcp-and-the-viewers-mcp-packages).

## Documentation

- The [tools reference](https://christophervr.github.io/ooxml/pptx/packages/mcp) and [how the MCP servers share their tools](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/mcp.md). Node.js 22.3 or newer.
- [`ooxml-mcp`](https://www.npmjs.com/package/ooxml-mcp) serves the Word, Excel, PowerPoint and Visio tools from one server; [`pptx-viewer-core`](https://www.npmjs.com/package/pptx-viewer-core) is the engine on its own.
- The [PowerPoint viewers](https://github.com/ChristopherVR/ooxml/tree/main/viewers/pptx#readme), whose assistant panel drives these tools; part of [ooxml](https://github.com/ChristopherVR/ooxml#readme).

## License

[Apache-2.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/pptx/LICENSE).
