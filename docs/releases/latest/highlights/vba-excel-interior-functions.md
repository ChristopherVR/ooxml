---
title: Excel macros get fill patterns and more worksheet functions
product: vba
date: 2026-12-19
---

A macro can now read and write the whole `Range.Interior` object, not only `Color`: `Pattern`
(for example `xlPatternLightUp`), `PatternColor`, `ColorIndex`, `ThemeColor` and
`TintAndShade`. The values save to the workbook as the fill Excel writes and reopen unchanged, and
Undo restores the formatting of the whole macro in one step. Gradient fills are not supported and
raise error 1004.

About seventy more worksheet functions, such as `WorksheetFunction.Round`, `Large`, `Text`,
`SumProduct`, `Pmt` and `Norm_Dist`, now run through the workbook's own formula engine, so a
macro and a cell formula give the same answer, checked against Excel. An error result raises error 1004, as in Excel.
