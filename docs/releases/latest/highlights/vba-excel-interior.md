---
title: Excel macros can set fill patterns and theme colors
product: vba
date: 2026-12-19
---

A macro can now read and write the whole `Range.Interior` object, not only `Color`: `Pattern`
(for example `xlPatternLightUp`), `PatternColor`, `ColorIndex`, `ThemeColor` and
`TintAndShade`. The values save to the workbook as the fill Excel writes and reopen unchanged, and
Undo restores the formatting of the whole macro in one step. Gradient fills are not supported and
raise error 1004.
