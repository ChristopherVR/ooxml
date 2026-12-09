---
title: Add and edit content controls from MCP
product: word
date: 2026-12-09
---

The Word MCP tools can now build a form, not only fill one. `docx_wrap_content_control` turns a
passage into a rich text, plain text, checkbox, list or date content control with its tag and
title, or wraps whole paragraphs in a rich text control; `docx_set_content_control_properties`
changes a control's tag, title, lock, entries or date format, and `docx_unwrap_content_control`
removes it and keeps its content. A new control nests inside or around existing ones, as Word
nests them: a conditional section inside a repeating one, for example. They work in `ooxml-mcp`,
`docx-viewer-mcp` and any host that registers `docxTools`.

Learn more: [MCP tools](../../../shared/mcp.md)
