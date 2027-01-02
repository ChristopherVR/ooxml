# Tables with cell spacing

`word-tables.json` holds hand-written tables with `w:tblCellSpacing` and what Microsoft Word 16.0.20625 makes of them, recorded by `src/core/scripts/docx-word-table-cases.py` with a hidden Word of its own through the documented COM object model. Each case has the body of its document (`{name}` stands for one of the shared `parts`; Courier New 11 pt, Letter page, 1 in margins, compatibility mode 15 unless `mode` says otherwise), the grid Word saves (twips) and, for the drawn cases, the lines, fills and texts of its PDF export in points from the page's top-left corner. No user documents are opened.

`word-edges.json` holds more of them, from a review of the first version: outer borders wider or narrower than the inside ones, cell margins that differ in a row, merges that a page break cuts, and where tables stand in mode 14 (left and right-aligned, with and without spacing).

`word-mixed-spacing.json` holds 168 of 566 more: a spacing of 0 with borders of 0.5 to 6 pt and several cell margins, merges over rows of different spacing (`mix`, `mixL`, `mw`), and floating tables in mode 14 with thick borders (`float`, `fp-`, `fo-`, `pos-`, `mz`, `grid-`). The lines are only kept for the merges with thin borders; the others are compared by their texts.

`table-cell-spacing.test.ts` and `pdf-export/table-cell-spacing.test.ts` build the same documents and compare the layout and the exported PDF with these. ISO/IEC 29500-1 17.4.44 to 17.4.46 define the element, but not how AutoFit counts it.

Known to differ: `thick` and `rowonly1` in pieces of their lines, and the second page of `thick-page-end`. There Word starts the rest of a row that the page cut 4.5 pt lower, the width of the table's border, below the repeated header rows. The test compares only the first page of that case. Where a merge goes from a row without spacing into one with it, Word leaves the line between the two rows out below the merge; here it goes on (`mixNone-120-20`, compared by its texts).

Observed in the recordings, with `s` the value of the element (half of the gap that Word's dialog shows):

- Only `dxa` values count, a value of 0 included (separate borders, no gap). `nil`, `auto` and `pct` mean no spacing. A row's own value goes before the one of its table exceptions, the table's and the table style's.
- The border of the table runs along its edge. The box of the first cell starts `2s` inside it and that of the last ends `2s` inside; between two cells each keeps `s` from the gridline. The borders of a cell lie inside its box.
- At the edges of the table the content of a cell keeps the room of the border that the cell would have there without spacing (its own, else the table's), and the cell's own border is drawn around the content: with a table border of 6 pt and inside borders of 0.5 pt, the boxes of the outer cells start 5.5 pt further in. The left one of the first row also gives the half stroke that the table stands out by.
- The contents of a row start at one height. The box of a cell with a smaller top margin than the largest of the row starts that much lower.
- A merge that a page break cuts has no top border on the next page: its sides start at the table's border. The table's bottom border stays above the page margin.
- A row is `s`, its cells with their borders, and `s` again, and the first and last row of the table (or of its part on a page) have another `s` outside.
- With a spacing of 0 the cell margin is measured from the middle of the cell's left border, so the text stands half of that border further left than with any other spacing, 1 twip included, at its left and at its right end, but never on the border. The right border changes nothing.
- A merge over rows of different spacing is as wide in each row as the spacing of that row leaves it, without a line where the width changes. In a row without spacing its sides are on the gridlines. Its text keeps the place and the width of its first row.
- Before mode 15 a floating table at the left or the right of any anchor, or at an offset from it, stands out by what lies outside the text of its first row: half of the outer cell's border, and the cell margin or the other half of the border, whichever is wider. With spacing it is the margin, the gap and one and a half borders. The same goes for an anchor of `text` and for none. From mode 15 the edge of the table is at the position.
- AutoFit works on the boxes. The saved grid adds `3s` to an outer column, `2s` to an inner one and `4s` to a single one, with the `s` of the first row, and a preferred cell width is the width of the box.
- Nothing collapses: each cell draws its own borders, or the table's inside borders on all four sides, and the table draws its outer ones. The table's shading fills the gaps, and a cell whose fill is `auto` is white on it.
