# The area a gradient spans

The reader laid a gradient over the shape's width and height. Visio lays it over what is painted. Where the two differ, the
colours were shifted, and a shape whose width and height are 0 lost its gradient altogether.

| | Area |
|---|---|
| Fill gradient | the bounds of all geometry sections with a fill, together |
| Line gradient | the bounds of all sections with a line, half a line width larger on every side |
| Sections without the fill or line, or hidden by `NoShow` | do not count |
| Curves | their outline, not their control points |
| `RotateGradientWithShape` 0 on a turned or mirrored shape | the upright bounds of the turned outline, not of its turned box |

This holds for linear, radial and path gradients and for those of a theme. The classic gradient patterns 25 to 40 follow it as
well; their colours between the ends still differ from Visio's.

![Visio 16, the renderer before the fix and after it](gradient-area-native.png)

`gradient-area-native.vsdx` is generated and contains no third-party content.
`gradient-area-native.json` holds the colours Visio 16.0 (build 20625) painted at points given in inches from the origin of
each shape. Only output was measured; no Visio binary was inspected.
