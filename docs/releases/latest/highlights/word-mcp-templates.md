---
title: Word templates as input to the MCP tools
product: word
date: 2026-12-09
---

The Word MCP tools now take a `.dotx` template as well as a `.docx`. A template is read as the new
document Word's File > New makes from it, and an edit writes that document to `outputPath` as a new
`.docx`, so a template can be filled without being changed. `docx_export_pdf` saves the document a
template makes as a PDF. It works in `ooxml-mcp`,
`docx-viewer-mcp` and any host that registers `docxTools` with `registerAutomationTools`;
`docxFromTemplate` makes the same document from a template's bytes.

Learn more: [MCP tools](../../../shared/mcp.md)
