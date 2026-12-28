# Vertical text

One text per page with `TextDirection` 1, each for one rule of `visioVerticalLetters`
(`src/core/visio/ui/vertical-text.ts`), and one without it. In vertical text:

- The block is laid out like horizontal text in a box turned a quarter clockwise: lines run from the top margin
  to the bottom one, the first line is at the right margin and the next is to its left. `VerticalAlign` moves the
  lines to the right, the middle or the left, `Para.HorzAlign` moves the text along its line, and indents, tabs,
  bullets, justified, distributed and right-to-left lines keep their rules. A flipped shape takes the block along,
  its letters are not mirrored, and angles of the shape and of the text block turn it as they do otherwise.
- Letters are placed from the middle of their line, not from a common baseline, and the height of a line
  comes from its largest size alone. A line can be filled to its last point, where a horizontal one wraps.
- Chinese, Japanese and Korean characters and full-width forms stand upright, with U+2025 and U+203B; all other letters
  are turned with the line, half-width kana included. In a font that has vertical metrics, circles, stars,
  squares, triangles, circled numbers, dashes, dots and curly quotes stand upright too. All characters of such a font
  take the forms it has for vertical text (its `vert` feature), turned ones too: U+2192 points to the left in
  MS Gothic, whose form for it points down.
- Where a turned letter lies beside the middle follows from the ascents and descents of its font. With the ascent and
  descent of `usWin` as shares of the font size, and those of `sTypo` made to add up to one size, the baseline is
  half the difference of the first two beside the middle, less a correction for how far `usWin` exceeds
  the size. An upright character is centred on the line, and is as far apart from the next as the font says (`vmtx`).
- Underlines, overlines and strikethroughs run beside and through the letters along the line. Neighbouring
  letters have one straight underline, that of the letters whose baseline is farthest to the left, raised
  ones included. Those without an underline have one straight overline, that of the letters whose baseline is
  farthest to the right, lowered and small ones included, however far into larger letters it goes. Where
  several fonts share that baseline (Arial and its bold face), it is their average, weighed by width. Letters
  with an underline have overlines of their own, by their own fonts, and so have raised ones, but neighbours raised as much as each
  other share one. A strikethrough goes through the middle of upright letters. Raised and lowered letters move to the right and the left.

![Visio 16 and the renderer](vertical-text-native.png)

`vertical-text-native.vsdx` is generated and contains no third-party content. `vertical-text-native.json` holds, in
points from the top left corner of the shape, the start of each letter on its baseline and the lines at the letters
(x, y, length), read from the PDF Visio 16.0 exports (`scripts/office/visio/record-visio-text-lines.ps1`).
Stretched and turned letters are outlines there: `outlines` holds where they start and end down the
page, and `words` the middle of `ab` and `cd`. Another 110 texts in 16 fonts were compared the same way.
The lines beside letters of several fonts and sizes are in `vertical-lines-native.vsdx`, also generated, whose
`vertical-lines-native.json` has the rectangle of each line: in vertical text its middle from the left, its start from the
top, its length and its thickness, in points. Another 138 vertical and 36 horizontal
texts of this kind, half of them the others in reverse order, were recorded and agree within 0.1 pt.
Only output and the published tables of the fonts were read; no Visio binary was inspected.

Not followed:

- The PDF export puts upright letters of Yu Gothic, Malgun Gothic and the Microsoft Chinese fonts beside their lines,
  the PNG export in the middle of them, as the renderer does.
- The two exports turn the arrows of MS Gothic differently. The PNG export, which the renderer follows, turns the
  vertical form with the line: U+2192 points left, U+2190 right, U+2191 down and U+2193 up. In the PDF export they
  point down, up, right and left.
- In a font without vertical metrics, a browser takes symbols the font lacks from a font of its own choice, so they can
  lie otherwise than in Visio (U+2025, U+2642).
- Which other symbols stand upright was recorded for some 110 characters; circled numbers from 3 are taken to be as 1 and 2.
