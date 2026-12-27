# NURBS knots that differ in the last places

Visio writes the second last knot of a curve in the cell `A` with 16 digits, and the knots before it in the formula of the
cell `E` with 14. Equal knots can then differ in the last places, also downwards. The reader took such a curve for damaged
and left its whole geometry section out.

- `equal`: all three inner knots are 0.34164693698854.
- `rounded down`: the one in cell `A` is 0.3416469369885391, a little less than the two before it. Visio draws the same outline.

![Visio 16, the renderer before the fix and after it](nurbs-knot-rounding-native.png)

`nurbs-knot-rounding-native.vsdx` is generated and contains no third-party content.
Only output was measured (Visio 16.0, build 20625); no Visio binary was inspected.
