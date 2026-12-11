---
title: Merge fields whose result is a table
product: word
date: 2026-12-11
---

The headless mail merge now fills a MERGEFIELD whose saved result spans blocks, such as a table
between the paragraph holding the field code and the one holding the field end. Word saves fields
that way and keeps them. The value replaces the whole result, and the field is kept or unlinked as
`unlink` asks. Before, a field spanning a table kept its saved result and was reported as
unsupported, and a kept field spanning paragraphs kept them, its value in the first one.

With the new `htmlBlocks: 'field-result'` option, an HTML value holding blocks, a table for
instance, becomes the result of a kept field instead of replacing it. The field then spans the
blocks, in the same shape, so merging the document again with a text value gives back a field in
one paragraph.

Learn more: [mail merge](../../../docx/dev/mail-merge.md)
