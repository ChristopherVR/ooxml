# Lines that mix fonts, and raised and lowered letters

One text per page, each for one rule of `font-measures.ts` and `layoutVisioText`:

- Each font lies with a share of its size above the baseline and the rest below it: the typographic
  ascent and descent of its `OS/2` table, scaled so that they add up to the size. A line is its line
  spacing times the most any font on it has above plus the most any has below. In one font that is
  the size itself. The baseline stays at three quarters of the height, and exact spacing stays exact.
- Every font on the line counts: that of a space at its end, of a line break and of the paragraph mark,
  a bold or italic face with other numbers, and the font of raised or lowered letters at full size.
- Chinese, Japanese and Korean letters are in the run's font where it has them, else in
  `Char.AsianFont`, else in MS Gothic, or Malgun Gothic for Hangul. The run's own font counts only
  where another of its characters, its line break or the paragraph mark is on the line.
- Superscript and subscript have the size and offsets of the font's `OS/2` table (Arial 0.65 and 0.477
  up, Georgia 0.65 and 0.265). Calibri, Cambria and most Asian fonts have two thirds, 0.3 up and
  0.14 down instead, whatever their table says.

![Visio 16, the renderer before the change and after it](text-fonts-native.png)

`text-fonts-native.vsdx` is generated and contains no third-party content. `text-fonts-native.json` holds,
for each page, the `TEXTHEIGHT` of the text (and the `TEXTWIDTH` where letters are raised or lowered)
and the parts of its lines: the text, its font size and its baseline, in points from the top of the
shape. They were read from the PDF Visio 16.0 (build 20625) exports
(`scripts/office/visio/record-visio-text-lines.ps1`); its PNG export shows the same. Only output was
measured; no Visio binary was inspected.

The numbers of the fonts are in `src/core/text/font-metrics/visio-font-measures.generated.ts`, which
`scripts/office/visio/make-visio-font-measures.py` writes from the published `OS/2` tables after comparing
each regular face with what Visio exports at 100 pt. They are not the ascents and descents
Word and PowerPoint go by (`office-font-metrics.generated.ts`), which are the Windows ones.

Also recorded, and not followed: an emoji, a check mark or a Thai letter that the font lacks counts
with the font Visio finds for it (Segoe UI Emoji, Segoe UI Symbol, Leelawadee UI), 2.6% more in Calibri; and
a simplified Chinese character that MS Gothic lacks, without an Asian font set, counts as Microsoft
JhengHei, 2.8% more than here.
