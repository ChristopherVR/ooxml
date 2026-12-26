# Tables with cell spacing

`word-tables.json` holds hand-written tables with `w:tblCellSpacing` and what Microsoft Word 16.0.20625 makes of them, recorded by `src/core/scripts/docx-word-table-cases.py` with a hidden Word of its own through the documented COM object model. Each case has the body of its document (`{name}` stands for one of the shared `parts`; Courier New 11 pt, Letter page, 1 in margins, compatibility mode 15 unless `mode` says otherwise), the grid Word saves (twips) and, for the drawn cases, the lines, fills and texts of its PDF export in points from the page's top-left corner. No user documents are opened.

`table-cell-spacing.test.ts` and `pdf-export/table-cell-spacing.test.ts` build the same documents and compare the layout and the exported PDF with these. ISO/IEC 29500-1 17.4.44 to 17.4.46 define the element, but not how AutoFit counts it.

Observed in the recordings, with `s` the value of the element (half of the gap that Word's dialog shows):

- Only `dxa` values count, a value of 0 included (separate borders, no gap). `nil`, `auto` and `pct` mean no spacing. A row's own value goes before the one of its table exceptions, the table's and the table style's.
- The border of the table runs along its edge. The box of the first cell starts `2s` inside it and that of the last ends `2s` inside; between two cells each keeps `s` from the gridline. The borders of a cell lie inside its box.
- A row is `s`, its cells with their borders, and `s` again, and the first and last row of the table (or of its part on a page) have another `s` outside.
- AutoFit works on the boxes. The saved grid adds `3s` to an outer column, `2s` to an inner one and `4s` to a single one, with the `s` of the first row, and a preferred cell width is the width of the box.
- Nothing collapses: each cell draws its own borders, or the table's inside borders on all four sides, and the table draws its outer ones. The table's shading fills the gaps, and a cell whose fill is `auto` is white on it.
