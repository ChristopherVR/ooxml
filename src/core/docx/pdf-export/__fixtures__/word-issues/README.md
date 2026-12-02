# Word PDF export fixtures

These small documents are the reproductions attached to issues #454 and #456 through #476. The
fixed-second document varies #456 by leaving the first row in AutoFit and giving only
the second row a fixed layout. Expected positions come from Word 16's Save as PDF
output. Tests use redistributable metric-compatible or synthetic fonts.

The automatic-colour, large PNG and EMF documents are the synthetic reproductions
attached to issues #489, #490 and #491 by kribot. The Word PDFs are available in
the same issue threads.

`emf-plus-dual-table.emf` is a synthetic EMF+ dual fixture recorded with the Windows GDI+
`System.Drawing.Imaging.Metafile` API. It draws a table, two labels and a 10-by-10 bitmap.
The bitmap's PNG payload has two zero bytes after IEND for the record's four-byte alignment.

The three `row-keepnext-*` and `row-no-keepnext-control.docx` attachments from #613 exercise row pagination. The corresponding Word 16 PDFs on the issue establish the expected split after cell paragraph 9 (control and middle-only keep) or 1 (keep chain starting at the second paragraph).

`bullet-wide-hanging.docx` and `bullet-wider-than-hanging.docx` are the original
attachments from [#651](https://github.com/ChristopherVR/ooxml/issues/651). Word 16
(build 16.0.20625) puts the first list entry at 124.82 pt and 106.82 pt,
respectively. The narrow attachment has no settings part. Adding a default tab
interval of 709 twips moves the first entry to Word's second default stop at
141.74 pt. With the default interval and a 260-twip hanging indent, Word starts at
142.82 pt. `export-pdf-word-line-issues.test.ts` checks both attachments and both
variants using the measured Wingdings glyph advance.

`nowrap-fixed-width-cell-shrunk.docx` and `wrap-fixed-width-cell-control.docx`
come from [#654](https://github.com/ChristopherVR/ooxml/issues/654). The Word 16
reference keeps the second column at 100 pt with `w:noWrap` and shrinks it to
88.8 pt in the control. `autofit-nowrap-width.test.ts` checks both exports.
