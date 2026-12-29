# How high a line with a bullet is

A bullet counts on its line like any other character: the line is its spacing times the most that the text or the bullet
has above the baseline plus the most that one of them has below it (`text-fonts-native.md`). The renderer counted only the
size of the bullet, not its font.

![Visio 16, the renderer before the fix and after it](bullet-line-height-native.png)

- The built-in bullets are in Symbol, Courier New and Wingdings. Beside Arial or Calibri that makes a line 1 to 4% higher,
  beside MS PGothic up to 10% and beside Yu Gothic up to 12%.
- A character of the user's own (`BulletStr`) counts in the font of the text, or in `BulletFont`, which also counts for a
  built-in bullet.
- `BulletFontSize` counts too: a bullet of half the size changes nothing here, one of twice the size doubles the line.
- Only the first line of a paragraph has the bullet. Exact line spacing stays exact.

`bullet-line-height-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content.
`bullet-line-height-native.json` holds the lower edge of the letter H on each line, in font sizes from the top of the shape,
measured in its PNG export at 300 dpi. 12 fonts were compared with all seven built-in bullets, all within 0.5% of this rule.
Only output was measured; no Visio binary was inspected.

`bullet-own-character-native.vsdx` (`scripts/office/visio/record-visio-bullet-lines.ps1`) has twelve bullets of the user's
own, and its `.json` the height of their lines at 100% spacing, in font sizes, measured the same way. Such a bullet counts
in the font that draws it, as a letter of the text does: a Chinese, Japanese or Korean character beside Arial is in MS
Gothic, Malgun Gothic or the text's own Asian font, which makes the line up to 11% higher, and a bold text has a bold
bullet. As in the text itself, a symbol that the font lacks still counts in that font here: beside Arial a line with a
reference mark (U+203B) is 8% higher in Visio, and stars, ticks and arrows make up to 1.5%.
