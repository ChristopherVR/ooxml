# Long curves

How Visio 16.0 (build 20625) draws curves that are large or have many points.

![Visio 16, the renderer before the fix and after it](long-curves-native.png)

- `large` is a curve with 40 control points, 180 inches wide on a page with a scale of 1:48. Sampled to 0.0001 inch it
  needs more than 2,048 line segments.
- `many points` is a curve with 320 control points.

Before, both were left out with a notice. A curve without weights, of degree 1 to 3, is a row of lines or Beziers, which
SVG can draw as they are. So it is written that way now, without sampling, and may have 512 control points. Other curves
are still sampled, more coarsely when they would need more than 2,048 segments.

`long-curves-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. Only output was
measured; no Visio binary was inspected.
