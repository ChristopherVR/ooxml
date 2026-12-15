---
title: Step through a macro and inspect variables
product: vba
date: 2026-12-15
---

Choose **Step Into** in the Macros dialog to pause before the first statement.
Press F8 to follow a call, Shift+F8 to step over it or F5 to continue. Click
a line number before running a macro to set a breakpoint.

![The editor paused in AddFee with the next statement highlighted and two Long values in Locals](../assets/vba-debugger.webp)

Choose a caller in **Call stack** to check the values it passed. Use **+** in
**Locals** to follow a variable in **Watches**. This works with enabled VBA
projects and the Basic modules you select in an OpenDocument file.

[See debugger shortcuts and limits](../../../shared/vba.md#stepping-through-a-macro).
