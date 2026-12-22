---
title: Visio edits follow limits, linked cells and category rules
product: visio
date: 2026-12-22
---

Moving or resizing a Visio shape now respects a `BOUND` in its ShapeSheet: the value stops at the
limit and the limit stays in the formula. Where a cell sends its value elsewhere with `SETATREF`,
the edit lands in the cell it names.

Lists and containers that only accept some shape categories can be edited too. A shape joins when
its categories allow it, and one that does not fit is left where you dropped it.
