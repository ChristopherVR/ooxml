# The area of a line gradient, by the ends of the line

What Visio 16.0 painted for generated shapes, sampled in its PNG export at points in inches from the lower left corner of
each outline.

- With round line ends (`LineCap` 0) a line gradient spans the outline and half the width of the line on every side. With flat
  and extended ends it spans the whole width on every side, so the line does not show the ends of the blend. That is the
  same for straight lines, boxes, rounded corners, dashes and compound lines, and for linear, round and rectangular gradients.
- Beside a fill gradient that is on, the area is the outline alone for every kind of end. A gradient that runs across a
  straight line then has no length, and the line has the color of its first stop.
- Past that area a linear gradient blends back, as its mirror image, and so does a round one at the ends of a straight
  line. At the corners of an outline with an area a round one paints nothing (`gradient-kinds-native.md`).
- A color in a later stop whose transparency is saved nowhere, as when only colors and positions were set, is opaque.

Left: beside a fill gradient that stays upright (`RotateGradientWithShape` 0), Visio's line gradient
keeps its direction on the page and repeats back and forth from the corner of the page, once in the width (or height) of the
unturned shape and four times half the line. So it moves over the shape as the shape moves. That was measured for 24 shapes,
and is not drawn: whether other views start at the same corner is not known.

`line-gradient-ends-native.vsdx` and `line-gradient-ends-native.json` are written by
`scripts/office/visio/record-visio-line-gradient-ends.ps1` and contain no third-party content.
Only output was measured; no Visio binary was inspected.
