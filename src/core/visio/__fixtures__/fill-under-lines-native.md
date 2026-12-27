# The fill of a shape goes under all of its lines

The renderer painted the geometry sections of a shape one after the other, so a filled section covered the lines of the
sections before it. The check mark and the cross in Visio's own data graphic icons disappeared.

Visio paints the fill of all sections first and then every line, in whatever order the sections are saved. A transparent fill
does not tint the lines either.

![Visio 16, the renderer before the fix and after it](fill-under-lines-native.png)

`fill-under-lines-native.vsdx` is generated and contains no third-party content.
`fill-under-lines-native.json` holds the colours Visio 16.0 (build 20625) painted where a line crosses the fill and beside it.
Only output was measured; no Visio binary was inspected.
