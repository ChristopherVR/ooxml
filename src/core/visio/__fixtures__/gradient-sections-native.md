# Which sections a gradient spans

A shape can have geometry sections without a fill or without a line. Whether they count for the area of a gradient depends on the
gradient: [the table](gradient-area-native.md) has the rules. This drawing records them, together with gradients that do not turn
with their shape inside turned, mirrored and nested groups, and with rectangular gradients whose outline does not start at the
origin of the shape.

![Visio 16, the renderer before the fix and after it](gradient-sections-native.png)

`gradient-sections-native.vsdx` is generated and contains no third-party content.
`gradient-sections-native.json` holds the colours Visio 16.0 painted in a PNG export of 600 dots per inch, at points given in
inches from the origin of each shape. Only output was measured; no Visio binary was inspected.

The PNG export blends the colours of the classic patterns like those of a saved gradient, and ends a radial one at the sides of
the outline. The viewer follows the SVG export there, so the test compares the area alone for those.
