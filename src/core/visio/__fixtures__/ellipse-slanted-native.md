# Ellipses with slanted control points

An `Ellipse` row has a centre and two points. They are at right angles in an ordinary ellipse. In a skewed shape or a circle
seen in perspective they are not, and the reader left out the whole outline with its fill.

Visio takes the two points as the ends of conjugate radii: the ellipse is the circle that a skew turned into this shape. It
goes through both points, and its axes lie elsewhere. The outline starts at the end of the longer axis.

![Visio 16, the renderer before the fix and after it](ellipse-slanted-native.png)

`ellipse-slanted-native.vsdx` is generated and contains no third-party content.
`ellipse-slanted-native.json` has the radii and the start in points, from the SVG export of Visio 16.0 (build 20625); the
values of "right angle" follow from its cells. Only output was measured; no Visio binary was inspected.
