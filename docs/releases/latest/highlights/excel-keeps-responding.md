---
title: Excel keeps responding while it calculates
product: excel
date: 2026-12-23
---

Changing a cell that many slow formulas depend on no longer freezes the sheet. After a tenth of a
second the editor gives the page back and calculates the rest in short steps: you can keep typing,
scrolling, undoing and formatting, cells show their new values as they are ready, and the status bar
shows how far it is.

Nothing is saved half calculated. Saving, exporting, printing, copying, macros and Goal Seek wait
for the final values, and the results are the same as when everything is calculated at once. One very
slow formula still has to finish on its own, and some edits wait for the calculation first, for
example with iterative calculation or data tables.
