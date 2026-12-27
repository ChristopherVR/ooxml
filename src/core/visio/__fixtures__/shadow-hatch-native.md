# The shadow of a hatch

A shadow is a copy of what the shape paints, in the shadow's colour, and as transparent as the shape. The renderer follows
this for fills, lines and gradients, but behind a hatch with a clear background it painted a half transparent area.

In Visio only the lines of the hatch cast a shadow, not the gaps between them.

![Visio 16, the renderer before the fix and after it](shadow-hatch-native.png)

`shadow-hatch-native.vsdx` is generated and contains no third-party content.
`shadow-hatch-native.json` holds the strength of the other shadows Visio 16.0 (build 20625) painted 0.1 and 0.8 inch from the
left of each shape. Only output was measured; no Visio binary was inspected.
