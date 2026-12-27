# The fill of an outline around an ellipse, and around parts that close themselves

`fill-gaps-native.md` says that the fill goes straight on across a MoveTo. An Ellipse row is the exception, and only on one
side: what comes before it is closed by itself, and what follows goes on from the point where the ellipse starts (its A and B
cells). So lines after an ellipse are joined to it and lines before it are not. A second ellipse starts again.

A part that merely ends where it starts, a NURBS or a polyline, is no exception: the fill goes on to its first point and from
there to the next part. A MoveTo after the last part adds nothing.

![Visio 16, the renderer before the fix and after it](fill-closed-parts-native.png)

`fill-closed-parts-native.vsdx` is generated and contains no third-party content. `fill-closed-parts-native.json` says where
the PNG that Visio 16.0 (build 20625) exported shows the fill, on the grid of `fill-gaps-native.json`. Only output was
measured; no Visio binary was inspected.
