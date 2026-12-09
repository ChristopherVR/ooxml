---
title: Format runs from MCP
product: word
date: 2026-12-09
---

The Word MCP tools can now change how text looks, not only what it says. `docx_set_run_format`
sets or removes bold, italic, underline, caps, small caps, highlight, shading, color, font and
size on a range of runs of a paragraph, the runs showing a field's result included; `null` takes
the direct formatting off so the text follows its style again. It works in `ooxml-mcp`,
`docx-viewer-mcp` and any host that registers `docxTools`.

Learn more: [MCP tools](../../../shared/mcp.md)
