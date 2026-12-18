---
title: Watch VBA expressions while a macro is paused
product: vba
date: 2026-12-19
---

Type an expression such as `count > 10` in the VBA editor's **Watches** tab. Each time the
macro pauses, the editor shows the expression's value and type for the procedure you select in
**Call stack**, or the reason it has none.

The **Immediate** window works there too: `?count * 2` prints a value from the paused procedure,
and Shift+Enter adds a line to ask for several at once.

Both read copies of the procedure's simple variables and never call your procedures, so
looking at a value cannot change the macro or the document.

[See what a watch can read](../../../shared/vba.md#stepping-through-a-macro).
