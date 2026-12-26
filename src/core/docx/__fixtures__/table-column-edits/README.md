# Table buttons of Word

Random tables with merged cells and what the table buttons of Microsoft Word 16.0.20625 make of them: Insert Left, Insert Right, Delete Columns, Insert Above, Insert Below, Delete Rows and Split Cells. Recorded by `src/core/scripts/docx-word-table-edits.py`, which presses the buttons through the documented `CommandBars.ExecuteMso` in a hidden Word of its own, with the cursor in one cell. No user documents are opened.

- `word-buttons.json` (seed 11): 100 tables, the ones the rules were read from.
- `word-held-out.json` (seed 909, `more`): 160 tables that were not used to make the rules, also with rows that leave columns out, right-to-left tables and set widths.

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
