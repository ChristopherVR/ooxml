---
title: Script PowerPoint files through an object model
product: powerpoint
date: 2026-12-22
---

A script can now edit a presentation through slides, shapes, text ranges, table cells, tags and
custom XML parts, in Node or the browser. The names follow the public PowerPoint JavaScript API
reference. Changes are queued, `context.sync()` applies them as one undoable step, and when a call
fails the file stays as it was and the error names the call. Part of that API is covered; anything
else says so instead of doing nothing.

The MCP server and the assistant also gain tools for table borders and margins and for shape
adjustments. The MCP server can read and edit custom XML parts too.

Learn more: [Object Model](../../../pptx/packages/object-model.md)
