# Polyline outlines

`inherited` takes its outline unchanged from the master: the PolylineTo row stores `F="Inh"` and carries
the function only in the value, which the reader ignored. `400 vertices` exceeds the 256 control
points that curves are limited to; the limit also applied to polylines. Both outlines were dropped.

![Visio 16, the renderer before the fix and after it](polyline-outlines-native.png)

`polyline-outlines-native.vsdx` is generated and contains no third-party content. `polyline-outlines-native.json` holds the number of
points in each path of the SVG that Visio 16.0 (build 20625) exported, `Page.Export`.
Only output was measured; no Visio binary was inspected.
