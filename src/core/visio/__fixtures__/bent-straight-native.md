# Straight connectors with a bend

![Visio 16 and the renderer before and after the fix](bent-straight-native.png)

A connector with the straight style (`ShapeRouteStyle` 16) can be bent by hand: Ctrl and a drag of the line. Visio saves the
bends in its Geometry and draws them.

Before, the renderer drew a new line between the two ends. It does that to take back the line jumps that Visio saves in
the same rows. A jump leaves the line and comes back to it before the end, a bend does not, so the two can be told apart.

`bent-straight-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. Only output was
measured; no Visio binary was inspected.

## With line jumps

`bent-straight-jumps-native.vsdx` (same build, made through automation) has a bent connector on a page that adds line
jumps to level lines. Visio saves the jumps of all connectors: the bent one jumps over an upright line, on a run that is
neither level nor upright, and two others jump over the bent one where it was bent to. The renderer draws the jumps in
the same places.
