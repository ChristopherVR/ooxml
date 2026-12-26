# Vertical and stacked text as PowerPoint sets it

`vertical-text.pptx` is a deck built for these checks, in Arial and MS Gothic. Slide 1 holds the six
values of `a:bodyPr/@vert` with Latin and Japanese text, then with 70 % line spacing, paragraph
spacing, uneven insets and a centred anchor. Slide 2 holds numbered lists, two columns, a word longer
than its line, a body shrunk by normal autofit and a line of mixed sizes. Slide 3 is a table with a
column for each value, anchored at the top and in the middle.

`powerpoint.json` holds the place of every character in PowerPoint's own PDF of the deck, in points:
for upright characters the centre of the advance and the baseline, for turned ones the origin and the
angle. PowerPoint 16.0.20625, exported through its documented COM object model.

## Measured

`P` is the single line space, 1.2 em of the largest size in the line, and `ascent` and `descent` are
the font's Windows ascent and descent.

- `eaVert`: lines run down, columns go left. East Asian characters stand upright, everything else is
  turned a quarter clockwise. Each run is centred on the middle of the column, so the baselines of two
  sizes differ: a turned run's baseline lies `(ascent - descent) / 2` left of it.
- `mongolianVert`: the same characters in columns that go right.
- `wordArtVert` (columns go right) and `wordArtVertRtl` (left): every character upright in a cell of
  its own, centred in its column. A cell is `ascent + descent` high plus `(ascent + descent) / 6` above
  it. Measured over 35 fonts at 12 to 40 pt; Gabriola, whose metrics ask for its typographic line, differs. A column is as wide as its highest cell; the last one of a
  paragraph counts the paragraph mark. A space has a cell.
- Line spacing above 100 % is added before a column that goes left and after one that goes right.
  Below 100 %, three quarters of the reduction are taken off before the column. In text that goes right
  that is the other quarter, and the last column of the text loses nothing.
- In text that goes right, the space after a paragraph lies left of its last column and the space
  before it right of its first one. `spcBef` of the first and `spcAft` of the last paragraph are
  dropped, as in horizontal text.
- Brackets, the long vowel mark, dashes and colons are turned (UAX #50, `Tr`). In a stack they take one
  em, not a cell; colons stay upright there.
- In a stack, text follows a long bullet directly instead of going to the next tab stop.
- A table row does not grow for sideways or stacked text: it keeps the height of the file and the text
  is cut off or runs out. Read as `Rows(1).Height` of 48 one-cell tables, eight sizes of cell and text
  for each value; the same eight with horizontal text grew wherever the text was too high.

## Fitted

- Fonts whose `hhea` line gap goes past the Windows metrics (Yu Gothic, SimSun) have 1.5 times that
  leading above a stacked character instead of the sixth, if it is more: fitted to these two fonts.
- An upright glyph stands where the font's vertical metrics put it. The offsets of Yu Gothic, YaHei,
  JhengHei and Malgun Gothic come from the fonts' `OS/2` and `vmtx` tables and agree with PowerPoint's
  slide pictures within 0.02 em. In PowerPoint's own PDFs Yu Gothic stands 0.18 em further left and
  0.1 em lower than in its slide pictures; the pictures are followed.
- Full stops, commas and small kana are the horizontal glyphs moved by one average distance. A font's
  own vertical glyph can lie up to 0.12 em elsewhere in Japanese fonts, and further in Chinese and
  Korean ones, which centre or keep some of these marks.
