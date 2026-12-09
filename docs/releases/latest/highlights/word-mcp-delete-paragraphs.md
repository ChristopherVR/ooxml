---
title: Delete a run of paragraphs from MCP
product: word
date: 2026-12-09
---

`docx_delete_paragraphs` deletes everything from one paragraph to another in one edit, the tables
between them included, or several paragraphs of a table cell. The bookmarks they hold are not
lost: they move to the start of the paragraph that follows, so a cross-reference to them still
finds a target, unless `keepBookmarks` is false. As `docx_delete_paragraph`, it refuses a deletion
that would cut a field, a comment or a section. It works in `ooxml-mcp`, `docx-viewer-mcp` and any
host that registers `docxTools`.

Learn more: [MCP tools](../../../shared/mcp.md)
