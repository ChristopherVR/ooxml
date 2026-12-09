---
title: Keep application data in Word documents from MCP
product: word
date: 2026-12-09
---

The Word MCP tools can now read and write custom XML parts, the data an application stores
inside a document and reads back later, and that data-bound content controls show.
`docx_list_custom_xml_parts` lists them with their namespace and store id,
`docx_set_custom_xml_part` creates or replaces the part named by its root namespace (keeping the
store id its bound controls use), and `docx_remove_custom_xml_part` removes one. The XML must be
well-formed, and a DTD or entity declaration is refused.

Learn more: [MCP tools](../../../shared/mcp.md)
