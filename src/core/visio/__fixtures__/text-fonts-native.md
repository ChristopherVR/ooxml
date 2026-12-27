# Lines that mix fonts, and raised and lowered letters

One text per page, each for one rule of `font-measures.ts` and `layoutVisioText`:

- Each font lies with a share of its size above the baseline and the rest below it: the typographic
  ascent and descent of its `OS/2` table, scaled so that they add up to the size. A line is its line
  spacing times the most any font on it has above plus the most any has below. In one font that is
  the size itself. The baseline stays at three quarters of the height, and exact spacing stays exact.
- What counts on the line: the fonts of its text, that of a space at its end, of a line break and of
  the paragraph mark, a bold or italic face with other numbers, and the font of raised or lowered
  letters at full size. The font of a bullet counts in Visio too (Arial with the default bullet is 1.3%
  higher), which is not done here.
- Each Chinese, Japanese or Korean letter counts with the font it is drawn in. In a run whose own font
  is for such letters that is the font of the run. Else Hangul is in Malgun Gothic, and
  `Char.AsianFont` has the others: a Japanese font all of them, a Chinese or Korean one only the
  ideographs, not kana, full-width forms or punctuation. The run's own font counts only where another of
  its characters, its line break or the paragraph mark is on the line.
- What `Char.AsianFont` does not give comes from MS Gothic beside a sans serif font (Calibri, Arial,
  Segoe UI, Verdana, Tahoma) and from Yu Gothic beside a serif, monospaced or script one (Times New
  Roman, Georgia, Cambria, Consolas, Comic Sans MS). This is Windows' choice, not the file's: it was
  recorded on Windows 11 in English and can differ on another computer. The table marks each font it
  has; a font it does not have is laid out as before, so it needs no default. An Asian font that is
  not installed gives the same result as none, and one that is not in the table counts as such:
  Visio could not be recorded with Meiryo, MS Mincho, SimHei, DengXian, MingLiU or Batang here.
- Superscript and subscript have the size and offsets of the font's `OS/2` table (Arial 0.65 and 0.477
  up, Georgia 0.65 and 0.265). Calibri, Cambria and the Asian fonts have two thirds, 0.3 up and
  0.14 down instead, whatever their table says. Asian letters in a raised Latin run have those of the
  Asian font, so one run can have letters of two sizes. Letter spacing does not change that: it is
  added after each letter and the paragraph mark, in `TEXTWIDTH` as well.
- Initial capitals go by the whole text, not by the run: a letter starts a word unless a letter, a digit
  or an apostrophe is before it, whatever the format of that one, and not because a line begins with
  it. The text after a field does start a word; that of the field itself need not. A letter without a
  capital of one letter (U+00DF) stays as it is.
- An underline below raised letters and the letters beside them, raised or not, is one straight line
  where the lowest of them has it (`underline` in the JSON file, the middle of the line). Lowered letters
  have their own. Spaces at the end of a line have none.

![Visio 16, the renderer before the change and after it](text-fonts-native.png)

`text-fonts-native.vsdx` is generated and contains no third-party content. `text-fonts-native.json` holds,
for each page, the `TEXTHEIGHT` of the text (and the `TEXTWIDTH` where letters are raised or lowered)
and the parts of its lines: the text, its font size and its baseline, in points from the top of the
shape. They were read from the PDF Visio 16.0 (build 20625) exports
(`scripts/office/visio/record-visio-text-lines.ps1`); its PNG export shows the same for those of the first 17 pages. Only output was
measured; no Visio binary was inspected.

The numbers of the fonts are in `src/core/text/font-metrics/visio-font-measures.generated.ts`, which
`scripts/office/visio/make-visio-font-measures.py` writes from the published `OS/2` tables after comparing
each regular face with what Visio exports at 100 pt. They are not the ascents and descents
Word and PowerPoint go by (`office-font-metrics.generated.ts`), which are the Windows ones.

Also recorded, and not followed:

- A symbol, emoji or Thai letter that the font lacks counts with the font Visio finds for it. That can be
  `Char.AsianFont` (U+203B, U+2163, U+25C6 in Arial with Yu Gothic: 10%; U+25A0 in Calibri: 13%), or Segoe
  UI Symbol, Cambria Math, Arial or Leelawadee UI (up to 3%). It takes the character list of each font.
- An ideograph that the Asian font lacks: Malgun Gothic has the traditional forms, but not U+56FD or
  U+753B, which Visio takes from MS Gothic (5% more than here). A simplified Chinese character that MS Gothic
  lacks counts as Microsoft JhengHei beside Calibri, 2.8% more than here without an Asian font and 0.9%
  more with Yu Gothic, but as SimSun beside Times New Roman, 1.8% less.
- Bopomofo counts as Microsoft JhengHei (2.8% more than here) and a radical such as U+2F00 as Yu Gothic
  (1.9% more), whatever `Char.AsianFont` is. PMingLiU-ExtB as the Asian font lacks the usual ideographs,
  and Yu Gothic takes its place beside Calibri (1.9% more).
- A zero-width space in Courier New between Arial counts as Cambria Math, 0.9% less than here.
- An underline is as thick as its font says, 0.05 to 0.07 of the size, and up to 0.3 pt higher or lower
  than here at 30 pt. Below letters of several sizes Visio puts it between their lines (0.8 pt higher than
  here for 30 and 50 pt). Without raised letters on the line the browser draws it, below the spaces at the
  end of a line too.
- A strikethrough is set by the letters of each font: at 30 pt, in Arial beside Yu Gothic, it is 4.9 pt
  higher through the Yu Gothic letters where they are not raised, and 2 pt lower where they are. Here it is
  the browser's: straight in unraised text, and about 2 pt too high for Arial.
- Initial capitals: Visio does not start a word after U+2019, an underscore or a combining accent either.
- Ideographs outside the Basic Multilingual Plane come from MingLiU-ExtB, 5% less than here.
