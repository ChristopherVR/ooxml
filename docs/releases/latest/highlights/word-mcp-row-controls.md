---
title: Wrap a table row in a content control from MCP
product: word
date: 2026-12-09
---

`docx_wrap_content_control` now takes `level: "row"` to put a table row in a rich text content
control, the shape a template gives the row it repeats for each item of a list. The row is named
by a paragraph of its cells, as `docx_inspect` gives them, and the control is unwrapped or
retagged with the existing content control tools. It works in `ooxml-mcp`,
`docx-viewer-mcp` and any host that registers `docxTools`.

Learn more: [MCP tools](../../../shared/mcp.md)
