# Bullet positions

Where Visio puts a bullet and the text after it:

- The bullet stands at `IndLeft + IndFirst`. The renderer drew it at `IndLeft`, minus `TextPosAfterBullet`.
- The text starts at the next stop past the start of the bullet, measured from the left margin:
  `TextPosAfterBullet` when that lies past it, and otherwise `IndLeft` or the next multiple of
  `DefaultTabStop`, whichever comes first. The tab stops of the paragraph do not count.
- Where the bullet is wider than the gap, the text follows it directly.
- The first line has the room that is left after the bullet. Later lines start at `IndLeft`.
- A centred or right-aligned line is laid out like a left-aligned one, then moved with its bullet.
- Indents cannot reach past the left edge of the text block. A hanging bullet that starts left of the
  margin has its stops measured from the bullet.
- A bullet takes the colour of the first character, and a character of the user's own (`BulletStr`)
  also its font, bold and italic. A larger bullet makes its line higher.
- The built-in bullets are characters of Symbol, Courier New and Wingdings, whatever the text's font.
- Outside bullets, the left indent is a tab stop as well, and `DefaultTabStop` sets the spacing of the
  tabs after the last stop. The renderer always used half an inch.

![Visio 16, the renderer before the fix and after it](bullet-positions-native.png)

`bullet-positions-native.vsdx` is generated and contains no third-party content. `bullet-positions-native.json` holds
where bullet and text start in points from the left edge of the shape, measured in the picture that Visio 16.0
(build 20625) exported at 600 dpi, less the side bearings of the letters, and the advances of the Arial letters
used, in ems. The rules come from about 600 other shapes, and were checked on 64 random combinations.
The picture is used because the SVG that Visio exports has a plain space between bullet and text, so its first lines
do not start where Visio paints them. Only output was measured; no Visio binary was inspected.
