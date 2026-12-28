# Native routable connector masters

`routable-masters-native.json` holds what Visio 16.0.20625 made of 15 small connector masters drawn for
this purpose and marked routable (ObjType 2): cell values and formulas only, no stencil of anybody. It was
recorded on 2026-12-28 with
`scripts/office/visio/record-visio-routable-masters.ps1 -OutputDirectory <directory>` in a Visio started
for it.

- `master`: the master's cells and paths once Visio had an instance of it. A value alone is a constant, a
  pair is the value and its formula.
- `points`: glued to connection points of the two squares; otherwise to the whole squares.
- `steps`: the connector after it was glued, after the second square moved to `to`, and after its line
  style (`ConLineRouteExt`) became curved.

What it shows: Visio writes the route into the first path only. Further paths stay with their formulas, or
where their constants put them. The box becomes that of the Dynamic connector, except for cells the master
guards, in which case Visio draws the line away from its ends. A label keeps its place along the route and
its distance from it, unless its pin is guarded. When the route becomes a curve, Visio replaces what another
path read from the first one by constants.

`edit-stencil-routable.test.ts` replays 13 of the 15 cases and checks that the other two are refused.
