---
title: Use the same date and time formats on screen and in PDFs
product: word
date: 2026-12-20
---

Apps that embed the Word editor can set `clockDefaults` once for Print Layout, Update Fields
and PDF export. For example, `{ date: 'dd/MM/yyyy', time: 'HH:mm', language: 'en-GB' }`
shows a British English date as `03/02/2026` and a time as `16:05`. A field with its own
format keeps it.

Changing the setting redraws the page without editing the document. Press F9 to update a
selected field's saved result. An app can also choose a different format for a single
[PDF export](../../../docx/api.md).
