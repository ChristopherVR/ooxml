---
title: Every field has an id, complex fields too
product: word
date: 2026-12-10
---

A field Word writes with `w:fldChar` markers, as most merge fields are, now has a `fieldInstanceId`
in the document model, as a simple field already had. The editor's `field-select` event reports it,
`reveal({ fieldInstanceId })` brings the field into view from its start to its end, and
`docx_list_fields` returns it. The id is the model's own and is never written to the file.

Learn more: [the element API](../../../docx/api.md)
