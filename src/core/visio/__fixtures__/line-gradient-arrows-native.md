# The arrowheads of a line with a gradient

What Visio 16.0 painted for generated lines with a gradient and arrowheads, sampled in its PNG export at points in inches
from the start of each line.

- Arrowheads are painted with the gradient of the line, not with its plain color.
- They widen the area of the gradient on every side by one distance: from the tip of an arrowhead to the farthest corner
  of the box around it. With two arrowheads it is the longer one, also on the side of the shorter. That replaces the
  half or whole width of the line (`line-gradient-ends-native.md`) where it is more, for round and for flat ends.
- The box is that of the outline without the width of its line. For three codes another box fits: 7, 23 and 42.
- A closed, filled outline has no arrowheads, and yet its gradient has the wider area when their codes are set.
- Beside a fill gradient the arrowheads take the wider area, while the line keeps the area without its width.

Left: in that last case Visio spans the line's own colors over the line as it is cut back for its arrowheads, where ours
spans them over the whole outline. That was measured for two shapes and is not drawn. A closed outline without a
fill was not measured.

The PNG export of Visio also has other outlines than its SVG export for some arrowheads, which the renderer takes from the
latter (`arrowheads-native.md`): 35 to 38 end in a disc and not in a ring, the disc of 42 ends where the line does, 8 is narrower, 23 is
longer, and a line of several segments is cut back at its end as well.

`line-gradient-arrows-native.vsdx` and `line-gradient-arrows-native.json` are written by
`scripts/office/visio/record-visio-line-gradient-arrows.ps1` and contain no third-party content.
Only output was measured; no Visio binary was inspected.
