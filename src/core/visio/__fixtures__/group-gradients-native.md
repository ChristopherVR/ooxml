# Gradients that span their group

How Visio 16.0 (build 20625) paints a member of a group with `UseGroupGradient` 1.

![Visio 16 and the renderer after the fix](group-gradients-native.png)

- The member keeps its own stops, direction and angle, but they span the outlines of all members of the group. Members
  without a fill count too. The width and height of the group do not matter.
- The gradient has the direction of the group: a member that is turned in it does not turn it (`Turned member`), a turned
  group does (`Turned group`). With `RotateGradientWithShape` 0 it stays upright on the page and spans the upright bounds of
  the outlines there (`Upright`).
- When the group is in another group and has `UseGroupGradient` 1 too, the outer one is spanned (`Outer`), else the inner
  one (`Inner`).
- A shape that is in no group is painted as without the setting (`Alone`), and so is the gradient of a line (`Edge`).

Not the same as Visio: a gradient along the outline (`FillGradientDir` 13, `Path`). It is painted as the rectangular one
from the middle, which differs where a member ends inside the area. The json leaves it out.

Before, the shape was painted with its foreground color.

`group-gradients-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. The colors in
`group-gradients-native.json` are from its PNG export, at points in inches from the origin of each shape. Only output was
measured; no Visio binary was inspected.
