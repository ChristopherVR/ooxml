---
title: Word MCP tools reach headers, footers, notes and text boxes
product: word
date: 2026-12-09
---

The Word MCP run tools now reach the text of a whole document, not only the body and the cells
of its tables. `docx_inspect` lists the headers and footers of each section and the footnotes and
endnotes beside the body, and `docx_set_run_text` and `docx_suggest_run_text` take the paragraph
ids it gives there, in text boxes and in nested tables too. A header part that several sections
share is edited in each of them alike.

Learn more: [MCP tools](../../../shared/mcp.md)
