---
title: Find text and list fields from MCP
product: word
date: 2026-12-09
---

The Word MCP tools can now locate what an edit should change. `docx_find_text` finds text or a
regular expression as Word's Find does, across the runs a phrase is split into, in the body,
tables, headers, footers, notes and text boxes, and gives each match as a paragraph id with the
run and character offset where it starts and ends. Regular expressions are bounded: a pattern that
can backtrack catastrophically, such as `(a+)+$`, is refused. `docx_list_fields` lists the fields
of a document with their instruction and the text they show. Both work in `ooxml-mcp`,
`docx-viewer-mcp` and any host that registers `docxTools`.

Learn more: [MCP tools](../../../shared/mcp.md)
