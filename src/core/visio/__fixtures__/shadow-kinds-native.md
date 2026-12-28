# The kinds of a shadow, and what casts one

What Visio 16.0 painted for generated shapes, measured in its PNG export (every shadow is red).

![Visio 16 on the left, the renderer on the right](shadow-kinds-native.png)

Page `outer`. `box` is where the shadow is in page inches, `most` its strongest paint:

- **Scale** (`ShapeShdwScaleFactor`, or `ShdwScaleFactor` of the page with type 0): about the middle of the box of what
  is painted, line and arrowheads included, on the page and not in the turned shape. It stops at 200%; 0% and less paint
  nothing. Lines get wider with it, a blur does not.
- **Oblique** (type 2): slanted about the lower edge of that box. What is `h` above it goes `h * scale * sin(angle)` to the
  right and `h * scale * cos(angle)` up, so that it falls below from 90 degrees on. The angle of another type is ignored.
- **Blur**: a Gaussian blur whose deviation is a third of `ShapeShdwBlur` (6 pt of 18 pt here; 0.328 to 0.338 of blurs
  from 4 to 32 pt).
- **Text** casts a shadow when the fill pattern is 0, with or without a line. Beside a fill it casts none, even when that
  is clear. Its background casts one with it. Scaled or slanted, it has a box of its own: its lines with about half a
  letter height of room around them.
- **Pictures**, metafiles too, always cast the shadow of what is opaque in them, as cropped, turned and flipped.
- **Arrowheads** cast one like their line.
- **Fill and line** that can be seen through cast one over the other: 0.75 where two halves overlap.
- A **group** with `ShapeShdwShow` 1 or 2 casts all it draws, every text, picture and arrowhead of its members included,
  and is scaled as a whole. With 0 its members cast nothing by it.

Page `inner` (type 3): the shadow lies on the shape, where a copy of it that is moved by the offset and blurred leaves it
uncovered. `across` and `down` are how much of a row and a column 0.1 inch from the upper and left edge is red.
It is above the fill, line and picture and below the text of a filled shape, ignores the scale, and paints nothing without an
offset and blur. A group with `ShapeShdwShow` 0 has it on its own geometry, with 1 or 2 over all it draws.

`shadow-kinds-native.vsdx` and `shadow-kinds-native.json` are written by
`scripts/office/visio/record-visio-shadow-kinds.ps1` and contain no third-party content.
Only output was measured; no Visio binary was inspected.
