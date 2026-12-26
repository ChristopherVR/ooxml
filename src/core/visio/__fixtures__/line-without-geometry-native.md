# Lines without geometry

Visio draws a shape with two ends (`BeginX` to `EndY`) only when it has a Geometry section. The renderer drew a straight
line for each one without, so arrows made of a group got an extra line along their edge.

- `group`: a group with two ends and a member. Only the member is drawn.
- `group with a line` and `line`: with geometry, so the line is there.
- `line without geometry`, `arrow without geometry` and `only the ends`: nothing is drawn.

![Visio 16, the renderer before the fix and after it](line-without-geometry-native.png)

`line-without-geometry-native.vsdx` is generated and contains no third-party content. `line-without-geometry-native.json` says how
many outlines of its own Visio 16.0 (build 20625) painted for each shape in its PNG export.
Only output was measured; no Visio binary was inspected.
