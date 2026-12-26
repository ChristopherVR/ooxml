# Which lines get arrowheads, and how large

`arrow-sizes-native.vsdx` is drawn by `scripts/office/visio/record-visio-arrow-sizes.ps1` in an invisible Visio 16.0
(build 20625) and contains no third-party content. `arrow-sizes-native.json` holds the ink box of each shape in the PNG
export at 600 pixels per inch: left, bottom, right and top in paper inches from the start of the line.

- An arrowhead keeps its size on a line shorter than it (`short begin`), where both overlap (`overlap`), beside a
  repeated move-to row, on a closed outline and on a page with a drawing scale.
- A geometry section that can be filled (`NoFill` is 0) has no arrowheads, open or closed, whatever its fill pattern.

![Visio 16, the renderer before the fix and after it](arrow-sizes-native.png)

Only output was measured; no Visio binary was inspected.
