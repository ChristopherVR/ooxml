# Glow and soft edges across the edge of a shape

`glow-soft-edges-native.vsdx` is drawn by `scripts/office/visio/record-visio-glow.ps1` in an invisible Visio 16.0
(build 20625) and contains no third-party content. `glow-soft-edges-native.json` holds the opacity in its PNG exports at
300 and 600 pixels per inch, at the given shares of GlowSize outwards from the edge, or of SoftEdgesSize inwards.

- Glow is the silhouette widened by 0.45 of the size and blurred with a deviation of a sixth of it. It ends within the
  size. `GlowColorTrans` scales it evenly.
- Soft edges are the silhouette shrunk by 0.86 of the size and blurred with a deviation of a third of it.
- Visio widens and shrinks by whole pixels, so the smallest sizes are off by up to a pixel.

![Visio 16, the renderer before the fix and after it](glow-soft-edges-native.png)

Only output was measured; no Visio binary was inspected.
