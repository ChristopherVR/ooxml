# The area a gradient spans

The reader laid a gradient over the shape's width and height. Visio lays it over what is painted. Where the two differ, the
colours were shifted, and a shape whose width and height are 0 lost its gradient altogether.

| | Area |
|---|---|
| Fill gradient (`FillGradientEnabled` 1) | the bounds of all geometry sections with a fill, together |
| Classic gradient, linear or radial (`FillPattern` 25 to 30 and 36 to 40) | the bounds of all sections, with a fill or not |
| Classic gradient, rectangular (`FillPattern` 31 to 35) | the bounds of all sections with a fill |
| Line gradient | the bounds of all sections, with a line or not, half a line width larger on every side |
| Line gradient of a shape whose fill gradient is on | the bounds of all sections with a line, without the width of the line, also for a straight line; one across a straight line is the colour of its first stop |
| Sections hidden by `NoShow` | never count |
| Curves | their outline, not their control points |
| `RotateGradientWithShape` 0 on a turned or mirrored shape, or in such a group | the bounds of the outline as it lies upright on the page; a line gradient turns all the same, unless the fill gradient is on (then Visio shifts and wraps its colours, which the viewer does not follow) |

The rules on sections and groups were recorded with [another drawing](gradient-sections-native.md). They hold for linear, radial,
rectangular and path gradients and for those of a theme. A rectangular gradient that has to stay upright in a turned shape is
drawn since [then](gradient-kinds-native.md). The classic gradients are blended as on Visio's page
([measured later](half-transparent-native.md)), and the width of the line counts whole with flat ends
([ends](line-gradient-ends-native.md)).

![Visio 16, the renderer before the fix and after it](gradient-area-native.png)

`gradient-area-native.vsdx` is generated and contains no third-party content.
`gradient-area-native.json` holds the colours Visio 16.0 (build 20625) painted at points given in inches from the origin of
each shape. Only output was measured; no Visio binary was inspected.
