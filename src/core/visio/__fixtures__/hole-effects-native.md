# Effects of a shape with a hole

Visio works out every effect from the area a shape fills, all its sections together with the even-odd rule
(`geometry-holes-native.md`). A hole stays open in the shadow, the glow, the bevel, the contour and a custom fill pattern, also
when both outlines run the same way round and when the effect belongs to a group around the shape.

- The glow goes round the edge of a hole, round the crossing of an outline that crosses itself, and along the side that closes
  an open outline, where there is no line. It does not run from one closed part of a section to the next.
- An extrusion has walls inside a hole. Where outlines cross, the walls change sides; an open outline has a wall on its
  closing side.

![Visio 16, the renderer before the fix and after it](hole-effects-native.png)

The sides of the solids are lighter in Visio: only its default light is reproduced on them.

`hole-effects-native.vsdx` is generated and contains no third-party content. `hole-effects-native.json` lists points of each
box (from its lower left, in shares of its size) with whether the PNG that Visio 16.0 (build 20625) exported is painted there.
Only output was measured; no Visio binary was inspected.
