# Moving a column border: Word's own results

`word.json` holds tables before and after Word 16 (build 16.0.20625) set a column or the left edge of
the table through its object model: `Cells.SetWidth`, `Column.SetWidth` (percentage tables) and
`Rows.SetLeftIndent`, each with the four documented `WdRulerStyle` values. They are the four mouse
gestures: a plain drag (`wdAdjustFirstColumn`, here `neighbour`), Shift (`wdAdjustNone`, `table`), Ctrl
(`wdAdjustProportional`, `proportional`) and Ctrl+Shift (`wdAdjustSameWidth`, `even`). Word cannot be
driven by the mouse through its object model, so the link from gesture to ruler style is the one its
documentation and WordTips describe, not a measurement.

`rows` lists each cell as `[width, span, merge]`; widths are twips. Every table is random and hand
made, saved by Word before and after. `set` keeps what was looked at while the rules were written
(`used`) apart from what was recorded afterwards and never tuned to (`held-out`).

The comparison allows 2 twips a column and 12 fiftieths of a percent. In an AutoFit table only the
cells' widths are compared, since Word lays the grid out from the text again. `table-resize.test.ts`
names the cases that differ: Ctrl+Shift evens each row's cells where cells span columns, while the
editor evens the grid columns, and two spaced or indented AutoFit tables whose columns Word moved
again to fit its text.

A double click on a border (`Column.AutoFit`) gives the longest line of the column's cells, the side
margins and 94 to 213 twips more (36 columns: Calibri, Times New Roman and Arial, 10 and 14 pt, three
texts, margins 0 and 108). The editor adds 140: that number is fitted, not Word's rule.
