---
title: MCP field tools reach fields whose result spans blocks
product: word
date: 2026-12-11
---

A field's result can run over several blocks: a table of contents, or a merge field whose result
is a table. `docx_list_fields` now lists such a field at its `begin` marker, with the paragraph
where it ends and the text of its result, and `docx_remove_field` removes it from any of its runs:
its result stays as plain content, tables and paragraphs included, as Word's Unlink does, or goes
with it, the text after the field joining the text before it. Both work on the body and its
tables, in `ooxml-mcp`, `docx-viewer-mcp` and any host that registers `docxTools`.

Learn more: [MCP tools](../../../shared/mcp.md)
