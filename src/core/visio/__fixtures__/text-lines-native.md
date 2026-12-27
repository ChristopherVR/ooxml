# Where Visio puts the lines of a text

One text per page, each for one rule of `layoutVisioText`:

- A line is as high as the line spacing says, of the largest font size on it (paragraph mark included), and
  its baseline is at three quarters of that height. No font metric counts.
- Space before the first paragraph and after the last one is not used; a last empty paragraph counts.
- Text is aligned between the top and bottom margins, also when it is higher than that.
- Lines break after spaces, hyphens and slashes, not after other punctuation or at a change of format. Widths are
  sums of advances, without kerning. A tab goes to the next line with the word after it.
- Spaces hang past the edge and do not count for alignment. Indents do not move text out of its box.

![Visio 16, the renderer before the change and after it](text-lines-native.png)

`text-lines-native.vsdx` is generated and contains no third-party content. `text-lines-native.json` holds, for each page, the
`TEXTHEIGHT` of the text and its lines: the text without spaces, where it starts and its baseline, in
points from the upper left of the shape. They were read from the PDF Visio 16.0 (build 20625) exports; its PNG export agrees
to within a pixel (`scripts/office/visio/record-visio-text-lines.ps1`).
Only output was measured; no Visio binary was inspected.
