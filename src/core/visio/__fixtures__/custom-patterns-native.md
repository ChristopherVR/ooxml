# Line patterns, fill patterns and line ends a drawing defines itself

`custom-patterns-native.vsdx` is drawn by `scripts/office/visio/record-visio-patterns.ps1` in an invisible Visio 16.0
(build 20625) and contains no third-party content. `custom-patterns-native.json` holds the colours of its PNG export at
300 pixels per inch on a grid of 0.04 in: one letter for each sample, top row first, from 0.2 in left of and 0.15 in
below the origin of each case. `?` is the edge between two colours.

A cell with the value 254 and a formula `USE("name")` names a master; its `PatternFlags` say what it is and how it
repeats. The region that repeats is the box of the master's one shape or group, or its page when it has several.

- **Line patterns** are as high as the line is wide (scaled ones keep their size, times the drawing scale).
  - Bent (1): the length is divided into a whole number of repeats, which bend with the line. Both sides of a corner end
    where the inside of the turn meets.
  - Tiled (17): the repeats keep their shape and size and are centred on equal shares of the line, corners included.
  - Stretched (33): once over the whole line, mitred at the corners.
  - Annotated (49): as tiled, above the line itself.
  - Where the line has a gap (a section with a second MoveTo, or a line jump) each mode goes on straight across it.
- **Fill patterns** start at the lower left of the box around all sections the shape shows, and turn and mirror with it.
  Sections without a fill count, hidden ones (NoShow) and the width of the line do not. Centred ones (4096) are drawn
  once in the middle of that box, stretched ones (8192) once in its middle, just large enough to cover it in proportion.
- **Line ends** are 0.4, 0.6, 1, 1.4, 1.8, 4.6 or 9.6 line widths high for the sizes 0 to 6. The pin of the master's shape
  lies on the end point, and the line stops where the region begins. Upright ones (256) turn with the shape, not the line.
- Black takes the line colour (the background colour in a fill), a white fill in a fill pattern the foreground colour.
  Other colours stay.
- A missing master leaves a solid line, a flat fill in the foreground colour, or no line end.

![Visio 16, the renderer before the change and after it](custom-patterns-native.png)

Only output was measured; no Visio binary was inspected.
