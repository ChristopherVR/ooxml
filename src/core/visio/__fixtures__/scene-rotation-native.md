# 3-D turns and flat labels

![Visio 16 PNG export of the nine panels](scene-rotation-native.png)

`scripts/office/visio/record-visio-scene-rotation.ps1` draws the panels and the four-colour bitmap from scratch.
The VSDX and 144 dpi PNG are outputs of Visio 16.0. They contain no third-party content.

- The first row turns the same box 305 degrees around X, Y and Z. The saved value is about 5.323 radians.
  The panel turns as it does at -55 degrees. At 180 degrees all three would be full-width horizontal rectangles.
- The second row has a single perspective per pair. Only the middle pair has both a 3-D rotation and
  `KeepTextFlat` on each member. Its labels stay in the unturned positions. The first pair has the flag on
  the group only. The last pair has the flag on the members without a 3-D rotation of their own.
- The same picture turns in perspective twice and in parallel once. The last two captions stay flat.
  The picture turns in all three, even though it shares the caption's shape.

`e2e/visio/scene-rotation-native.spec.ts` measures the edges of the coloured areas and the width and position of
the labels on the page and in the exported SVG against this PNG.

![Visio 16 PNG export of the three boards on the second page](scene-rotation-native-order.png)

The second page has three groups at 305, 325 and 340 degrees. In each, five bars lie in the plane of the front
of a board. Even where the projected boxes of the board and its caption meet, the bars stay in front of the board
(`scene-3d.test.ts`). Only rendered output was measured.
