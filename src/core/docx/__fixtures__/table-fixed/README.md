# Fixed-layout table columns

`word-tables.json` holds the bodies of hand-written and randomly generated documents (`{name}` stands for one of the shared `parts`) with the grids that Microsoft Word 16.0.20625 saves for them, recorded by `src/core/scripts/docx-word-table-cases.py` with a hidden Word of its own; `nestedGrid` is the grid of the table in the first cell. Courier New 11 pt, cell margins of 108 twips, Letter page, 1 in margins, compatibility modes 14 and 15. No user documents are opened. `layout/table-autofit-recorded.test.ts` lays all of them out.

The names start with the series: `own-` tables with a width of their own, `auto-` without one, `gap-` with `w:gridBefore` and `w:gridAfter`, `gapb`, `gapn`, `gapa`, `span` and `cell` with a narrow column, and `nested-` AutoFit tables in a cell of a fixed table. 36 nested tables were also exported with borders: the lines in the PDF are at the edges of the saved grid.

Observed in the recordings:

- Word does not AutoFit a table inside a fixed-layout table. It lays it out as a fixed one: 36 tables have the same grid with and without `w:tblLayout w:type="fixed"`, and a long word is broken in its cell.
- The saved grid (`w:tblGrid`) counts only for cells without a width. Each column takes its widest cell, a cell without a width counting with the width of its grid columns, and a merged cell widens its last column to reach its own width. The columns that `w:gridBefore` and `w:gridAfter` leave empty count as a cell.
- A column with a cell has both cell margins and 20 twips as its minimum, and a merged cell as well. A column that only gaps and parts of merged cells cover can be narrower, and is dropped when nothing gives it a width.
- Columns that do not add up to the table's own width (`w:tblW`) grow in proportion to their width, or shrink in proportion to what they have over their minimum. The columns with percentages keep their share.
- A percentage table width, and the room for an automatic table with percentage cells, is of the text column the table is in, or of the room its cell leaves it.

Every edge of these tables is within 11 twips of Word: 634 of 640 random tables, 335 of 335 nested tables in series and 220 of 230 random nested ones that were recorded last. Of 240 random tables with gaps, 208 are.

Not laid out as in Word (`DIFFERENT` in the test): a percentage and a width in twips in different rows of one column of an automatic table, percentages beside merged cells in some tables, and percentage gaps (`w:wBefore`, `w:wAfter`) that Word does not count.
