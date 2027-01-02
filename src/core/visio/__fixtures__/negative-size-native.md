# Text in a shape with a negative width or height

How Visio 16.0 (build 20625) lays out the text of a shape whose `Width`, `Height`, `TxtWidth` or `TxtHeight` is negative.
Visio allows that: the width of its own connector is its end minus its begin, and a label can take its width from one.

![Visio 16, the renderer before the fix and after it](negative-size-native.png)

- The text has the room of the absolute size, so its lines break as in a shape with the positive size.
- `TxtPinX`, `TxtLocPinX` and their `Y` cells are used with the values they have, which are mostly calculated from the
  negative size. The text area starts at the point they give and goes to the right and up, also for a negative size.
- Alignment works inside that area as always.

Before, a negative size counted as zero, and every letter got a line of its own.

`negative-size-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. It has twelve
rectangles with the same text. Only output was measured; no Visio binary was inspected.
