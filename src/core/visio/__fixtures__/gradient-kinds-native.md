# Line gradients of every direction, upright rectangles and missing stops

What Visio 16.0 painted for generated shapes, sampled in its PNG export at points in inches from the origin of each shape.

![Visio 16 above, the renderer below](gradient-kinds-native.png)

- `LineGradientDir` 1 to 12 are those of a fill, over the outline and half the width of the line on every side
  (all of it with flat ends, `line-gradient-ends-native.md`). 13 follows
  no outline: it is the round one, 3. All turn with the shape.
- Beside a fill gradient that is on, the area leaves out the width of the line. A round gradient then paints nothing past
  its end, which cuts the corners of the line, and a rectangular one goes on as its mirror image. From a corner
  (8, 9, 11 and 12) that puts the first color outside the two sides that meet there and the last one outside the others.
- A rectangular fill gradient that stays upright in a turned shape (`RotateGradientWithShape` 0) spans the upright bounds of
  the outline on the page, like a linear one.
- In a drawing without a theme, a line gradient that is on without stops of its own is white: the one stop of the root
  style. It is opaque whatever `LineColorTrans` says. The direction and angle come from the root style too.
- One stop, with all others deleted, paints no line and casts no shadow of one. With all stops deleted, of the line or of the
  fill, neither the line nor the fill is painted.

`gradient-kinds-native.vsdx` and `gradient-kinds-native.json` are written by
`scripts/office/visio/record-visio-gradient-kinds.ps1` and contain no third-party content.
Only output was measured; no Visio binary was inspected.
