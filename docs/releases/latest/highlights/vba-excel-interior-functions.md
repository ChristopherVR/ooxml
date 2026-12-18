---
title: Excel macros get fill patterns, character fonts and more worksheet functions
product: vba
date: 2026-12-19
---

A macro can now read and write the whole `Range.Interior` object, not only `Color`: `Pattern`
(for example `xlPatternLightUp`), `PatternColor`, `ColorIndex`, `ThemeColor`,
`PatternThemeColor`, `TintAndShade` and `PatternTintAndShade`. The values save to the workbook as the fill Excel writes and reopen unchanged, and
Undo restores the formatting of the whole macro in one step. Creating a gradient fill is not
supported and raises error 1004; writing a color over one replaces it with a solid fill.

Ninety-five more worksheet functions, such as `WorksheetFunction.Round`, `Large`, `Text`,
`SumProduct`, `Pmt` and `Norm_Dist`, now run through the workbook's own formula engine, so a
macro and a cell formula give the same answer. The results were compared with the same formulas
evaluated in Excel. An error result raises error 1004, as in Excel. These parts ship in their
own entry that only the Excel editor loads.

A macro can also format part of a cell's text with `Range.Characters(start, length).Font`, such as
`Range("A1").Characters(2, 3).Font.Bold = True`. The other runs of the cell are kept when the
workbook is saved and reopened, and Undo reverts one such change in one step.
