# Right-to-left tables

Tables with `w:bidiVisual` and what Microsoft Word 16.0.20625 makes of them, recorded by `src/core/scripts/docx-word-table-cases.py` with a hidden Word of its own through the documented COM object model. Each case has the body of its document (Courier New 11 pt, Letter page, 1 in margins, compatibility mode 15 unless `mode` says otherwise), the grid Word saves (twips) and, in points from the page's top-left corner, the texts and the upright lines of its PDF export. The other lines and the fills that the script records were taken out: these files say where things stand across the page. No user documents are opened.

- `word-tables.json`: the cases the rules were made from. The named ones were written to measure one thing each, the `random-` ones showed what was still missing.
- `word-held-out.json`: 60 more random tables, recorded after the rules were done and not used to change them.

The random tables have one to five columns, spans, `w:gridBefore`, borders of 0.5 to 4.5 pt (also on single cells), cell margins, indents, alignments, cell spacing, positions (`w:tblpPr`), fixed, AutoFit and percentage widths, and modes 14 and 15.

`layout/right-to-left-tables.test.ts` lays the same documents out and compares the texts, `pdf-export/right-to-left-tables.test.ts` the lines of some. Positions may differ by 0.6 pt.

Measured:

- The first cell of a row is at the right. `left` and `start` alike mean the side where the rows start, the right one: in the borders of the table and its cells, in `w:jc` and in `w:tblInd`, which counts from the right margin and only without another alignment.
- The cell margins are not turned round: a left margin is at the left of the cell.
- `w:gridBefore` leaves columns out at the right.
- The first and last cell of every row have the outer borders of the table, also beside columns the row leaves out. (`../../table-gap-borders.test.ts` has the same for a table from left to right.)
- A `w:bidiVisual` in a table style, in its own properties or for the whole table, changes nothing, and Word leaves it out when it saves.
- Turning a table round (`Rows.TableDirection`) writes `w:bidiVisual` and leaves the borders, the alignment and the indent as they are.
- `Borders(wdBorderLeft)` of a cell is the one seen at the left: Word writes `w:right`.
- The left and right keys, Tab and the up and down keys go through the cells as in any table.

Fitted to the `word-tables.json` cases, without a source in the standard (`E` is the width of the last cell's own left border in the first row):

- From mode 15 the outer line of the first column is half of `E` in from the right margin, and the table at the other side starts with the middle of its outer line at the margin. A centred table is halfway between.
- In mode 14 the table overhangs by the first cell's left margin, with cell spacing also by the last cell's gap and `E`.
- A positioned table is at the same distances, except that in mode 14 only the right one overhangs, by the first cell's right margin.
- The text of a cell clears half of the cell's own left border at its left, though that border is drawn at its right.

Known to differ (named in the test): in mode 14 Word sets each row of a table at the far side by the margin of its own first cell, a table centred on the page in mode 14 is 1.6 pt off, and AutoFit columns with cell spacing or a percentage width can differ by about 1 pt. The same tables without `w:bidiVisual` differ as well.
