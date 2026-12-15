---
title: Use worksheet functions and edit Word text in VBA
product: vba
date: 2026-12-15
---

Excel macros can use 21 worksheet functions, including `Sum`, `Average`, `Match`,
`VLookup`, `HLookup`, `SumIfs` and `CountIfs`. Use `Index` on a range to get
an editable cell, row or column. Macros can respond to worksheet and workbook change events
from macro edits, range selection and sheet switches. These handlers run before the next VBA statement.
After you enable macros, typing in the spreadsheet editor, selecting cells and
switching sheets can also trigger their handlers.
When you fill a selection with Ctrl+Enter or clear several ranges at once,
your change handler receives a single target for each sheet you edited.
You can check required fields in `Workbook_BeforeSave` and cancel a save or
use `Workbook_BeforeClose` to keep a workbook open. `Workbook_AfterSave`
reports whether the editor could write the file.
Use relative subranges and `SpecialCells` to work with just the blank cells,
constants or formulas in a range. `SpecialCells(xlCellTypeVisible)` skips hidden
rows and columns, including rows hidden by a filter. Calc macros can navigate the used area and
select a range through the document controller.

Use `Range.Font`, `Interior.Color` and `WrapText` to format cells from an Excel
macro. For example, `Range("A1:C1").Font.Bold = True` makes a heading row bold.
`ClearFormats` removes formatting without clearing the values.
In Calc, set `CellBackColor`, `CharColor` or `IsTextWrapped` on a cell or
range. Font changes and fills support Undo and survive saving an ODS copy.
Automatic text color stays distinct from black.

Open a DOCM or ODT file from the Word demo's file chooser and select **View > Macros**.
Word and Writer macros can read and edit visible cells, including cells that
span several rows or columns. In Word, use `Table.Uniform` before accessing
individual rows or columns. In Writer, check `CellName` and `RowSpan`.
Use `Cell.Merge` or `Cell.Split` to change the layout of a plain Word table.
In Writer, use `createCursorByCellName("A1")` to select cells, then call
`mergeRange()` to combine them or `splitRange(1, False)` to divide one cell
into two columns.
You can undo each change or save the new layout with the document.
In Word, replacing a selected cell's text preserves its end mark and supports undo.
Use a macro to set the font, size, bold or italic on a passage in Word or Writer.
At the insertion point in Word, set `Selection.Font.Bold = True` before
`Selection.TypeText` to type a bold heading.
In Writer, set `CharWeight` with the cursor inside a word to make the whole
word bold. At a word boundary the change applies to the next insertion there.
Word macros can set paragraph alignment and spacing through `ParagraphFormat`.
Use `ActiveDocument.Tables(1).Rows(1).Range.Font.Bold = True` to emphasize
the first row. You can also format text and
paragraphs across several cells.
In Writer, use `ParaAdjust`, `ParaTopMargin` and `ParaBottomMargin`.
Word macros can find and replace text in a range or selection. Writer macros can
move through paragraphs and find and replace words. Applications
embedding the macro runner can supply modal or modeless forms or run selected VBA-compatible
Basic modules against Calc, Writer and Impress document objects.
Applications can read an existing UserForm's layout and initial values for
labels, text boxes, check boxes and command buttons. Applications can also
inspect option buttons, toggle buttons, lists, combo boxes, spin buttons
and scroll bars. Forms that use these six controls still require a separate
host to display and run them.
Macros can call helpers in other explicitly selected modules, including modules
from another local library in the document, using names such as
`Reports.Helpers.Total`. Applications can opt individual
plain Basic modules into support for assignments such as `doc = ThisComponent`
when `doc` is an Object, a Variant or an implicit variable.
Plain Basic macros can also build arrays of local UNO records, including
property values, cell addresses, dates and dimensions.
Applications can list Basic modules without opening the source, then preview
the selected code and its macros before asking for permission to run them.

PowerPoint macros can find and replace text within part of a shape. Impress
macros can switch slides and select shapes when the editor provides these controls.
Use a PowerPoint text range or an Impress text cursor to change the font,
size, bold, italic or underline of selected words. You can undo a change
or keep it when you save the presentation as PowerPoint.

Named `ByRef` arguments in VBA class calls now update the caller's variable.
Binary dictionary keys keep their final byte even when a string has an odd length.
Typed `Double` expressions retain extra precision until the result is stored.
Plain Basic now builds Calc colors with `RGB` in LibreOffice order.

Applications using the macro runner can pause a macro, inspect its call stack
and scalar variables, and step through procedure calls.

See [macro host support and limitations](../../../shared/vba.md).
