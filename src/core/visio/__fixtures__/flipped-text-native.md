# Text of flipped shapes

A flipped shape (`FlipX`, `FlipY`) takes its text block along, but Visio never mirrors the letters or turns them upside
down. The renderer drew the text with the whole transform of the shape, so it came out mirrored.

- The text block has the place that the flip gives it. Inside the block the text is laid out as if nothing was flipped:
  the flips are undone about the middle of the block, in its own directions.
- A text angle therefore turns the other way if the shape is flipped once, and stays the same if it is flipped both ways.
- The flips of all surrounding groups count too. Two flips of the same direction cancel out, also through a rotation.
- Checked in Visio with 56 combinations of flips, angles, text angles, alignment, pins and groups, and with 67 random
  ones up to three groups deep.

![Visio 16, the renderer before the fix and after it](flipped-text-native.png)

`flipped-text-native.vsdx` is generated and contains no third-party content. `flipped-text-native.json` holds the start of
each text on the page (inches from the top left corner, on the baseline) and its counterclockwise angle in degrees, read
from the SVG that Visio 16.0 (build 20625) exported. The painted picture shows the same.
Vertical text (`TextDirection`) is in `vertical-text-native.md`. Only output was measured; no Visio binary was inspected.
