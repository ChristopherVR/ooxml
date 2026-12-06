---
title: Replace, add or remove the VBA project of Office files
product: suite
date: 2026-12-06
---

Word, Excel, PowerPoint and Visio files now report their VBA project the same way when they open
(whether there is one, whether it is signed, and whether the file type declares it), and every
product's save takes a `vbaProject` option that replaces the project, adds one or removes it. Adding
a project saves a macro-enabled file (a `.docx` becomes `.docm`, an `.xlsx` becomes `.xlsm`), and
removing it saves the macro-free type again. Macros are kept byte for byte and are never run.

Changing a project removes its digital signatures, since they no longer match it, and the save says
so with a warning. A project, or an Excel 4.0 macro sheet, in a file whose type does not declare
macros is reported when the file opens and is never saved as runnable, whatever the file is called.
Word and PowerPoint remove such a project when they save; Visio edits a drawing that has one only
once it is removed (`vbaProject: null`).
