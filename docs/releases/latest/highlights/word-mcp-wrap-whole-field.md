---
title: Wrap a whole field in a content control from MCP
product: word
date: 2026-12-09
---

`docx_wrap_content_control` now puts an inline rich text control around a whole field: a simple
field, or a complex one from its begin marker to its end marker in the same paragraph, such as a
merge field a template marks for review. Part of a field, or a run inside one, is still refused,
and so are tracked changes. The field stays live in the control: Word updates it as before. It
works in `ooxml-mcp`, `docx-viewer-mcp` and any host that registers `docxTools`.

Learn more: [MCP tools](../../../shared/mcp.md)
