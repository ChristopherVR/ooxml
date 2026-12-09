---
title: Insert and remove fields from MCP
product: word
date: 2026-12-09
---

The Word MCP tools can now add fields to a document, not only read and fill it.
`docx_insert_field` puts a field such as `MERGEFIELD FirstName` at a character position in a run,
with the run's formatting, in the body, a table, a header, a footer, a note or a text box, and
`docx_remove_field` takes one out again, keeping its result as plain text or deleting it. Fields
whose result comes from outside the document, such as `INCLUDETEXT`, `INCLUDEPICTURE`, `LINK`,
`DDE` and `DDEAUTO`, are refused: updating them in Word reads a file, reaches a network path or
starts a program. Both tools work in `ooxml-mcp`, `docx-viewer-mcp` and any host that registers
`docxTools`.

Learn more: [MCP tools](../../../shared/mcp.md)
