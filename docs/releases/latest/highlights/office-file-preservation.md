---
title: Keep macros with the right Office file
product: suite
date: 2026-12-13
---

Saving an Office file now checks more than its filename. For example, when you edit an
Excel add-in, the editor uses the workbook's declared format to keep the add-in extension
and its VBA project together. Conversions that need a separate copy leave the original
file available.

In an editable, unshared Excel workbook, Ctrl+click a button, picture, shape or chart
and choose **View > Assign Macro** to set or clear its local macro. The assignment
follows the module if you rename it in the VBA editor. Saving a module rename also
updates supported custom ribbon callbacks such as `Tools.Refresh`. Running the macro
still requires permission for that workbook.

In Word, renaming a module also updates matching local keyboard shortcuts,
`MACROBUTTON` fields and legacy form entry and exit references when you save.
The editor keeps these
bindings for use in Word without running the form macros.

When you fill in a legacy Word form, leaving an edited plain text field applies
common number, date and capitalization formats. For example, typing `2026-12-13`
in a field formatted as `dd/MM/yyyy` gives `13/12/2026`.
If the form uses **Calculate on exit**, changing a quantity can also refresh
a total such as `=Price*Quantity`.

When you edit a document embedded in a presentation, the editor also checks for changes
that would remove a VBA project or invalidate a document signature. If the edit cannot
be applied safely, open the embedded file separately and save a copy.

OneDrive recovery also keeps custom ribbon buttons and their local images with the
VBA project. If two versions change the buttons and the code independently, you can
review both versions before deciding which to keep.
