---
title: Accept tracked changes and turn Track Changes off from MCP
product: word
date: 2026-12-09
---

A document that records changes used to stop the Word MCP tools that write directly: they refuse
it, since their edits would not be tracked, and nothing could turn recording off.
`docx_set_track_changes` now turns Track Changes on or off, and `docx_accept_revisions` accepts
the tracked changes of a document, or only one reviewer's, as Word's Accept All Changes does, and
says how many remain. Both work in `ooxml-mcp`, `docx-viewer-mcp` and any host that registers
`docxTools`.

Learn more: [MCP tools](../../../shared/mcp.md)
