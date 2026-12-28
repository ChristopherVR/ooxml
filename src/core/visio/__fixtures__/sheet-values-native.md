# ShapeSheet values and rows of Visio 16

Recorded with `scripts/office/visio/record-visio-sheet-values.ps1` (Visio 16.0, no display used).

- `sheet-values-original.vsdx`: a rectangle, an instance of a master made from the same rectangle
  and a shape that reads the document sheet.
- `sheet-values-native.json`: 46 edits typed into the ShapeSheets of the two shapes, of the page and
  of the drawing, and for every cell they name the formula, the result and the error in Visio;
  `narrow` holds the same after the width of both shapes became 1.5 in.

What the files Visio saved show:

- A formula that gives text is saved as `V='text' U='STR' F='...'`, one that gives a colour as
  `V='#rrggbb'`, with `U='COLOR'` in `User` values only.
- `=` and `<` compare numbers. Text is read as a formula first and counts as 0 when it is none, so
  `"a"="b"` is TRUE and `"5"<"6"` is TRUE. `STRSAME` compares the text itself.
- A number joined to text has 14 significant digits (`3.3333333333333`), an exponent from `1E14` up
  and below `0.0001`; TRUE and FALSE are words and a colour is `RGB(10, 20, 30)`.
- A new row holds the cells listed in `edit-sheet-row.ts`. Rows without a name are `Row_` and the
  position, also on an instance that has rows from its master. Handles and connection points start
  at `Width*0` and `Height*0`; `Scratch` cells hold `F='No Formula'`.
- As soon as one connection point has a name, all have one.

Our own edits of the original, opened in Visio with `-CoreOutputPath`: 104 of 104 formulas, results
and errors are the same, before and after the width changes there.
