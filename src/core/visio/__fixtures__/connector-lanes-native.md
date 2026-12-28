# Native connector lanes

`connector-lanes-native.json` holds the routes Visio 16.0.20625 gave Dynamic connectors in 300 small
drawings: numbers only, no drawing, stencil or text. It was recorded on 2026-12-28 with
`scripts/office/visio/record-visio-connector-lanes.ps1 -OutputDirectory <directory>` in a Visio started
for it.

- `page`: the page cells that differ from 0 (spacing 0.125 in, avenue 0.375 in, block 0.25 in).
- `shapes`: `x y width height [angle] [points] [block]`. `points` gives a shape connection points in the
  middle of its sides, `block` makes one that nothing is glued to placeable.
- `connectors`: begin and end, each a shape number (glued to the whole shape), `shape.point`, or `x,y`.
- `routes`: the points of each connector on the page, in the order they were drawn, in inches.

`connector-lanes.test.ts` replays every case but the two it names as open.
