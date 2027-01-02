# Native connectors of custom line masters

`line-masters-native.vsdx` was saved by Visio 16.0.20625 on 2027-01-02 with
`scripts/office/visio/record-visio-line-masters.ps1 -OutputDirectory <directory>`, in a Visio started for it. It
holds 16 small masters drawn for this purpose, no stencil of anybody, and one page for each: two squares joined
by a connector of that master. `line-masters-native.json` has what Visio made of the connector after each step
(the second square's new centre, or the line style chosen), in inches and radians: its cells, and the X and Y of
each row of each path. `type` is the master's ObjType.

What it shows:

- A routable master (ObjType 2): Visio replaces the width, the height and the first path. It also replaces the pin,
  the local pin, the angle and the flips, unless the master guards them: then their formulas stay in effect and
  the line may be drawn away from its ends.
- A further path that reads the first one keeps the coordinates it had once the line becomes a curve, also after
  the line is straight again.
- A line that Visio does not route (ObjType 0) can be glued to connection points only. Its ends move, its formulas
  follow, and constants stay as they are, whatever that looks like.

Labels along a curve are compared within 0.002 in, the rest within 0.00005 in, by `edit-stencil-masters.test.ts`.
