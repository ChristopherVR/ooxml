---
title: Buttons that run a macro from another workbook
product: excel
date: 2026-12-27
---

A button, picture, shape or chart can be assigned a macro that lives in a different workbook, such
as a shared tools file. The Excel editor now runs those macros. When you click the object, a dialog
shows the macro, the file and the address the link points to. If you choose Open, the workbook gets
its own message bar with its name, and its macros stay off until you select Enable Content there.
The next click runs the macro on the workbook in front of you.

Enabling the linked workbook does not enable macros in your own workbook, or the other way around.
The linked workbook is not shown and its macros cannot change it. In the browser you pick the file
yourself unless the site that hosts the editor supplies it.

![The question before a linked workbook is opened](../assets/excel-linked-macros.webp)

_The dialog names the macro, the file and the full link address._

Learn more: [Macros in a linked workbook](../../../shared/embedding.md#macros-in-a-linked-workbook)
