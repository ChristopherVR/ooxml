# Native list layout

`list-layout-native.json` holds how Visio 16.0.20625 laid out 38 small lists of three rectangles, which shapes
11 category rules let in, and what Lock Container stops: numbers, names and relationship formulas only. It
was recorded on 2026-12-29 with
`scripts/office/visio/record-visio-list-layout.ps1 -OutputDirectory <directory>` in a Visio started for it.

- `cases`: the list's cells, then its frame, order and items (`pin x, pin y, width, height`) after each item
  was inserted and after the first one was moved to the end. The list was drawn at 5,5 to 11,8.
- `membership`: whether a shape of category `Red` came in as an item, or else as a member of the list's
  container (`AddMember`), with both `Relationships` formulas.
- `locks`: whether a locked list let its items be reordered.

The list ends up around its items for every `msvSDContainerResize`. `heading` was written as User cells, which
Visio does not read. `edit-list-layout.test.ts` replays everything.
