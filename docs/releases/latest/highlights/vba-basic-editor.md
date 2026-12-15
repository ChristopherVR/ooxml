---
title: Choose which LibreOffice Basic modules to run or keep
product: vba
date: 2026-12-15
---

Open a Calc spreadsheet, Writer document or Impress text presentation and press **Alt+F8**. Choose the
local modules your macro needs. You can also use **Alt+F11** to review their
source before enabling them.

![Choose Basic modules in an open spreadsheet, with separate check boxes for Standard.Entry and Reports.Helpers](../assets/vba-select-basic.webp)

Only the modules you select are available to run. Changing the selection
requires fresh consent. The presentation editor can import ODP slides with simple
text frames. Empty title, subtitle and outline frames keep their places so macros
can still address shapes by index. Keep the original file with its libraries when
saving a PowerPoint copy.

In the spreadsheet editor, **File > Save As** lets you choose the Basic modules
to keep in an ODS copy. Each copy starts with no modules selected. Include any
helpers your macro calls. Other scripts, event bindings and dialogs are left out.
The original stays open and your choice has no effect on permission to run code.

![The Save an ODS copy dialog with Reports.Helpers selected and Standard.Entry unchecked](../assets/vba-ods-save-copy.webp)

See [supported Basic operations and save options](../../../shared/vba.md#libreoffice-calc-writer-and-impress-modules).
