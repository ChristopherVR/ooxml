# A group in a custom pattern

A line pattern, a fill pattern and a line end share one master: a group with an orange box of its own, in it a second such
group, and in that a red square.

Visio paints the red square only. The geometry of a group never shows in a pattern, at any depth and in every mode of
PatternFlags, though its box is what repeats. The renderer painted it, so the long straight box behind a small arrow ran
past the corners of a connector.

![Visio 16, the renderer before the fix and after it](custom-pattern-group-native.png)

`custom-pattern-group-native.vsdx` is generated and contains no third-party content.
`custom-pattern-group-native.json` holds the colours Visio 16.0 (build 20625) painted for each shape. Only output was
measured; no Visio binary was inspected.
