---
title: Bring a field or a content control into view
product: word
date: 2026-12-09
---

`<docx-editor>` has a new method, `reveal(target)`, for hosts that list a document's fields or
content controls beside the editor and want a click in that list to show the place. It scrolls to a
simple field (by its `fieldInstanceId`) or a content control (by its id or its tag) and, in Print
Layout, highlights it for a moment. The document and the selection stay as they were.

Learn more: [the element API](../../../docx/api.md)
