# Where a line is painted: compound types, dashes, corners and arrowheads

What Visio 16.0 painted for generated shapes, sampled in its PNG export. Each case is a cell of 2 by 2 inches with a sample
every 4 pixels: `ink` marks the dark ones, `sure` those whose neighbors all agree with them.

![Visio 16 above, the renderer below, for each of the four pages](line-outlines-native.png)

- **Compound lines.** `CompoundType` 1 is a double line of three equal bands, 2 thick and thin (0.6, a gap of 0.2, 0.2), 3
  the other way round and 4 a triple line (1/6, 1/6, 1/3, 1/6, 1/6), from the left side of the line's direction. Any other
  value is a plain line. The gaps are clear, so the fill shows in the inner half. A round end is not split; flat and extended
  ends are. Each dash is such a line of its own and a round dot is solid. The arrowheads are those of a plain line. A
  compound line under one and a half pixels is a plain one.
- **Dashes.** On an open line they start at its start. On a section that is one closed outline they start with its last
  straight row, or with the last of about 64 pieces to a turn when that row is a curve, and the first dash comes a line
  width later with round ends, half of one with extended ends and at once with flat ends. An outline of several parts has
  each part dashed from its own start.
- **Corners.** With round ends (`LineCap` 0) corners are round. With flat and extended ends they are mitred up to twice the
  width of the line, which is an angle of 60 degrees, and cut off below that. The start of a section that is one closed outline is
  such a corner; with several parts it is not joined.
- **Arrowheads.** A move-to before the first or after the last drawn row carries the arrowhead of its end, which points away
  from the next point of the section. A last part without extent does the same. Rows that repeat the end point are passed
  over. Where both setbacks of an arc overlap, the line stays whole and each arrowhead lies as it would without the other.
- **No extent.** A part whose rows all have the same point paints nothing, whatever its ends. One of a thousandth of an
  inch paints a dot.
- **Glow.** The glow of a filled shape with a dashed outline is a band around the fill and a wider one around each dash. This was
  seen in one recording that is not in the repository.

Left: a compound line folded sharper than 60 degrees has strands that cross in the corner in Visio, where ours stop at each
other. An arrowhead on an arc lies up to six degrees off when the arc is about as short as the arrowhead.

`line-outlines-native.vsdx` and `line-outlines-native.json` are written by
`scripts/office/visio/record-visio-line-outlines.ps1` and contain no third-party content.
Only output was measured; no Visio binary was inspected.
