# Thin lines of shapes

How much Visio 16.0 paints of a thin level line in its PNG exports at 96, 192 and 300 pixels an inch: `ink` is the black across
the line in pixels, its width by the share of it that is drawn.

- A solid line under one and a half pixels is one pixel wide. From there on it has its own width, to a quarter of a pixel.
- A dashed line keeps its own width, also under a pixel, unless it is thinner than about 0.135 pt. Then it is one pixel wide
  with flat ends, and its dashes are counted from a 600th of an inch. Dashes with round ends are drawn longer while such a
  unit is under half a pixel.
- The pictures of stencil masters (`Master.ExportIcon`) give lines of 0.24 and 0.75 pt the same one pixel. This was seen
  once and is not in the recording.

On screen a pixel is one of the screen, so on a dense one it is less than a CSS pixel.

`thin-lines-native.vsdx` and `thin-lines-native.json` are written by
`scripts/office/visio/record-visio-thin-lines.ps1` and contain no third-party content.
Only output was measured; no Visio binary was inspected.
