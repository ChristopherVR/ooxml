# Table buttons of Word

Random tables with merged cells and what the table buttons of Microsoft Word 16.0.20625 make of them: Insert Left, Insert Right, Delete Columns, Insert Above, Insert Below, Delete Rows and Split Cells. Recorded by `src/core/scripts/docx-word-table-edits.py`, which presses the buttons through the documented `CommandBars.ExecuteMso` in a hidden Word of its own, with the cursor in one cell. No user documents are opened.

- `word-buttons.json` (seed 11): 100 tables, the ones the rules were read from.
- `word-held-out.json` (seed 909, `more`): 160 tables that were not used to make the rules, also with rows that leave columns out, right-to-left tables and set widths.
- `word-selected.json` (seed 21) and `word-selected-held-out.json` (seed 2121), `selected`: 60 tables each with several cells selected (`cells`) when Insert Left, Right, Above or Below is pressed. The rules were read from both, so the second is not an independent check.
- `word-widths.json` (seed 31) and `word-widths-held-out.json` (seed 3131), `widths`: 80 tables each where `Selection.Cells.SetWidth` moves the right border of the selected cells by `delta` twips; `ruler` names the `WdRulerStyle`, as in `../table-resize`.

A row is text: `text:span^` for a cell (`.` without text, `^` starts a vertical merge, `|` continues it) and `(n)` for columns left out before the first cell. `row` and `index` say where the cursor is.

What they show:

- A new column is one cell in every row, at the edge of the cell with the cursor. A merged cell that this edge runs through moves right as a whole, and a row that ends sooner gets the cell at its end.
- All new cells are equally wide: Insert Left takes the width of the cell with the cursor, Insert Right that of the cell after it, or its own if it is the last.
- In a right-to-left table left and right are as seen.
- Deleting a column takes every cell that is partly in it. The others keep their widths and close up, a row without cells goes, and merges that no longer line up come apart.
- In a cell that is merged over several rows the cursor counts as in the first of them, for inserting below and for deleting.
- A set table width grows and shrinks with its columns, a percentage up to 100 %.

`Selection.InsertColumns` and `Selection.InsertColumnsRight` of the object model do something else: they number the cells of the first row, insert at that number in every row and so leave rows of different lengths. The recordings in `word-table-structure.json` were made that way once; its column cases were recorded again with the buttons.

In tables with a percentage width Word fits the columns again after the edit, so only their cells and merges are compared.

With several cells selected:

- Insert Above and Below add as many rows as the selection is in, from its first row to its last. One merged cell counts with all its rows, several cells of one row with those of the shortest, and of cells in several rows the last row is the one where the lowest start.
- Insert Left and Right add as many columns as cells are selected in a row, each as wide as the single new column would be. A merged cell counts in each of its rows.
- The border of selected cells moves in their rows only, and each row's cells follow as the ruler style says. Merges whose cells no longer line up come apart. A set table width follows its longest row: it grows with it, and shrinks when the only longest row gets shorter (no recorded table does; a table of 3 and 2 cells with a width of 6000, whose last cell went from 100 to 60 points, was checked in Word by itself and got 5200). A percentage stays.

`table-column-edits.test.ts` lists 9 and 7 insertions and 3 moves that Word did not do by the cells it lists as selected: it refused six, and in the others it also took merged or end-of-row cells beside them or, once, inserted after the merged cell. Word cannot be driven by the mouse through its object model, so that a drag with cells selected is `Cells.SetWidth` of them is what its documentation describes, not a measurement.
