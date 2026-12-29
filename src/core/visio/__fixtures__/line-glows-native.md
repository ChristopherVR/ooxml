# The glow of lines and of shapes in 3-D

What Visio 16.0 (build 20625) paints around lines with every cap, dashes and arrowheads, and around shapes turned in 3-D.

- The glow of a line ends as the line does: round at a round cap, with corners at a flat or an extended one. Each dash has
  both ends of its own, and a dot at an extended cap is a square. Arrowheads glow too, also one that stands alone at a stray
  move-to row.
- Soft edges shrink and blur the dashes one by one, and the arrowheads with them.
- The glow of a shape turned in 3-D lies in the plane of the shape: it is as narrow as its side is foreshortened, and with a
  perspective it is wider where the shape is nearer. That of a shape with a bevel or a depth lies in the plane of its
  back (`solid-sides-native.md`).
- How wide it is depends on more than that. In probes of 8, 18 and 36 pt at 0 to 75 degrees the glow reached either 0.50
  of its size with a softness of 0.22, or 0.34 with one of 0.17. An 8 pt glow changed from one to the other between 45 and 50
  degrees, one of 18 pt between 55 and 60, and one of 36 pt between 15 and 30. No rule was found for that, so the widths of a
  flat shape, which lie between, are drawn at every angle.
- Between extended caps the PNG export of Visio starts the dashes of the line itself elsewhere than its PDF export. Here
  they start as in the PDF, so these shapes are drawn in the file and not compared.

`line-glows-native.json` has the tenths of the opacity on a grid over each shape. Recorded by
`record-visio-line-glows.ps1`; compared in `line-glows-native.test.ts` of `ooxml-ui` with what the PDF writer makes of the
outlines on the page.

![Visio 16 on the left, the renderer on the right](line-glows-native.png)
