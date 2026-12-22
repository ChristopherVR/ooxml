---
title: Update included text and pictures in Word documents
product: word
date: 2026-12-22
---

Update Field can now refresh INCLUDETEXT and INCLUDEPICTURE fields. The application decides:
it sets `fieldFileSource`, a function that gets the file name written in the field and returns
the file, or nothing. The editor never opens a file or an address itself, and without the
function these fields keep the result Word saved.

Included text brings its formatting and tables. Pictures, notes, list numbers, missing styles,
headers, footers and sections of the included file are left out, and a message says so.

Learn more: [Fields from other files](../../../docx/dev/field-files.md)
