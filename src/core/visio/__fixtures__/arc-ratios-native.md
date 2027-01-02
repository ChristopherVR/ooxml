# Elliptical arcs with a negative ratio or a ratio of 0

How Visio 16.0 (build 20625) draws an `EllipticalArcTo` row whose axis ratio (cell `D`) is not above 0.

![Visio 16 and the renderer after the fix](arc-ratios-native.png)

- The sign is ignored: -2 gives the same arc as 2. A formula such as `Width/Height` is negative in a shape with a negative
  height.
- With a ratio of 0 there is no curve. Visio draws a straight line to the end. When the control point lies outside the circle
  around start and end, the line goes over the control point (last shape). The same holds for three points on one line,
  whatever the ratio is.

The shapes are named by their cells: `D`, `C` and the control point `A` and `B`. Each arc runs from (0, 0) to (1.2, 0).

Before, a geometry section with such an arc was left out.

`arc-ratios-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. Only output was
measured; no Visio binary was inspected.
