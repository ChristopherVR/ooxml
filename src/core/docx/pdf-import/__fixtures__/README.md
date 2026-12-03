# PDF import fixtures (#319)

| File | Made by |
| --- | --- |
| `source/rapport.docx` | `generate.mjs` (run from `src/core`): a two-page report with headings, justified paragraphs, bold, italic, underlined, coloured and superscript text, a centred PNG picture, a header and a footer with PAGE and NUMPAGES fields. Generic content. |
| `rapport.pdf` | `export-word.ps1`: Microsoft Word 16 exported `source/rapport.docx` through its documented COM object model (`Documents.Open`, `ExportAsFixedFormat`), with document properties and structure tags. |
| `source/tableaux.docx`, `tableaux.pdf` | `generate.mjs` and `export-word.ps1` (Word 16): a ruled four-column table with a shaded header row (`w:tblHeader`, so Word repeats it on page 2), a cell spanning two columns and a vertically merged cell, crossing the page break; then a borderless three-column table. |
| `source/listes.docx`, `listes.pdf` | The same: a bulleted list on two levels (Symbol bullet, Courier New "o") with a wrapped item, and a numbered list ("1.", "a)") on two levels, both real Word numbering. |
| `source/colonnes.docx`, `colonnes.pdf` | The same: a one-column introduction, a continuous two-column section (balanced), then one column again. |
| `lettre.pdf` | The Word PDF export of this repository (`exportDocxPdf`) from `src/core/docx/layout/fixtures/table-reports/t10-tableau-entete-pied.docx`: standard fonts, no embedding, a few kilobytes. |
| `lettre-rc4-owner-only.pdf`, `lettre-aes128.pdf`, `lettre-aes256.pdf` | `encrypt.py` (pypdf, an independent implementation of the standard security handler): RC4-128 with an empty user password, AES-128 and AES-256 with the user password `secret` and the owner password `proprietaire`; printing and copying allowed, editing not. |
| `source/notes.docx`, `notes.pdf` | `generate-notes.mjs` (through `generate.mjs`) and `export-word.ps1` (Word fills in the table of contents, then exports with heading bookmarks and tags): a two-page guide with a table of contents, Heading 1 and 2 headings, three footnotes on two pages and an internal link to a bookmark. Generic content. |
| `source/notes-suite.docx`, `notes-suite.pdf` | The same scripts: a long two-paragraph footnote referenced near the foot of page 1, which Word continues at the top of page 2's note area, above page 2's own short footnote. |
| `source/notes-fin.docx`, `notes-fin.pdf` | The same scripts: three endnotes numbered i, ii, iii (Word's default `lowerRoman`) referenced from both pages and collected after the separator at the end of the document. |
| `source/cellules.docx`, `cellules.pdf` | `generate-tables.mjs` (run from `src/core`) and `export-word.ps1` (Word 16): a borderless three-column table with wrapped and empty cells, a ruled table with bulleted and numbered lists (real Word numbering) in its cells, and a ruled table with a repeated header whose tall row Word breaks across the page. Read by `../cells.test.ts`. |
| `source/dessins.docx`, `dessins.pdf` | `generate-drawings.ps1` (Word 16 through its COM object model: `Shapes.AddShape`, `AddLine`, `BuildFreeform`, `AddChart2`) and `export-word.ps1 -Names dessins`: two lines of text, then a filled and outlined rectangle, an ellipse, a red line, a freeform with a curve and Word's sample clustered bar chart, which the PDF draws as vector paths. |
| `source/rotation.docx`, `rotation.pdf` | The same scripts: body text with two text boxes whose text runs bottom to top (`vert270`) and top to bottom (`vert`). |
| `source/hanging-label-paragraph.docx`, `hanging-label-paragraph.pdf` | `generate-paragraphs.mjs` (run from `src/core`), then Word 16 (`Documents.Open`, `ExportAsFixedFormat`): justified paragraphs of placeholder text, and between them hanging paragraphs typed as a label, a tab and text whose lines wrap under the text. Read by `../hanging-paragraphs.test.ts`. |
| `source/bold-line-in-paragraph.docx`, `bold-line-in-paragraph.pdf` | The same: a justified paragraph with a long bold name, one of its lines bold from end to end. Read by `../bold-lines.test.ts`. |
| `source/typed-labels-wrapping.docx`, `typed-labels-wrapping.pdf` | The same: items typed as "1.", "-" and "1°" with a space after the label, their lines wrapping back under it, and a paragraph between the two "1°" items. Read by `../typed-lists.test.ts`. |
| `source/labels-in-running-text.docx`, `labels-in-running-text.pdf` | The same: a justified paragraph some of whose lines start with numbers and dashes of the running text. Read by `../running-text-labels.test.ts`. |
| `../../../pdf/__fixtures__/ccitt.json`, `ccitt.py` | `ccitt.py` (Pillow, which encodes with libtiff): small 1-bit images coded as CCITT Group 4, Group 3 1D and 2D and CCITT RLE, with their pixels, for the fax decoder. |
| `../../../pdf/__fixtures__/cmyk.jpg` | Pillow: a 16 x 8 CMYK JPEG with its Adobe marker. Word 16 converts CMYK pictures to RGB when it exports a PDF, so handmade PDFs in `pdf/images.test.ts` carry it instead. |

Run `export-word.ps1` with PowerShell 7; `pwsh -Command "./export-word.ps1 -Names tableaux,listes"` exports only the named documents (the committed PDFs keep their bytes otherwise). Windows PowerShell 5 hangs in the export call.

`src/core/pdf/reader.test.ts`, `../import.test.ts`, `../structure.test.ts`, `../notes.test.ts` and `../notes-continued.test.ts` read them; `e2e/docx/pdf-open.spec.ts` opens `rapport.pdf` in the editor.

The `issue-612-*` and `issue-614-*` through `issue-620-*` PDFs are the minimal Word 16 exports attached to the corresponding GitHub issues. They cover margins, numbered clauses, columns, header fields, embedded font metrics, and paragraph decoration.

The Word 16 exports attached to [#627](https://github.com/ChristopherVR/ooxml/issues/627),
[#628](https://github.com/ChristopherVR/ooxml/issues/628),
[#629](https://github.com/ChristopherVR/ooxml/issues/629) and
[#649](https://github.com/ChristopherVR/ooxml/issues/649) cover white paragraph fills, table
cell padding, unequal columns, and a logo next to a sender block.

The Word 16 exports attached to [#695](https://github.com/ChristopherVR/ooxml/issues/695),
[#696](https://github.com/ChristopherVR/ooxml/issues/696) and
[#697](https://github.com/ChristopherVR/ooxml/issues/697) cover two columns whose first lines
never share a baseline, a first page whose text starts higher than the later pages' and list
items whose bullet is drawn in another face.
`../issue-fixtures-695.test.ts` reads them.
