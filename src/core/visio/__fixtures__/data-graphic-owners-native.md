# Data graphics on stencil shapes and groups in Visio 16

Recorded with `scripts/office/visio/record-visio-data-graphic-owners.ps1` (Visio 16.0, no display
used).

- `data-graphic-owners-original.vsdx`: a rectangle (1), two instances of a stencil master (3, and 4
  with its own text, fill, width and data), a group (7), an instance of a group master (11) and a
  connector glued to 1 and 3. All but the connector have a Shape Data row `Cost`.
- `data-graphic-owners-native.json`, `owners`: each shape before and after Visio linked it to a data
  row, which made Visio give it a data graphic of its own.
- `data-graphic-owners-resaved.vsdx`: the original with a text, a bar and an icon that ooxml-core put
  on all five shapes, saved again by Visio.
- `ours` in the JSON: the callouts of our file as Visio reads them, and again after `Cost` became 20
  and the widths 1.8 in, both changed in Visio.
- `designs` in the JSON: a drawing with each of our callout designs, read by Visio the same way: which
  paths are not shown (`hidden`, a digit for each Geometry section) and the sum of the X values of
  all corners (`right`).

What the file Visio saved shows:

- The shape stays the shape it was. It keeps its `Master`, its cells, text and Shape Data; the
  callouts become its members, each an instance (`Master`) of a callout master. There is no copy of
  the shape in the group, as we had assumed before the recording.
- A shape gets `Type='Group'` and the cells `EventDblClick` (`OPENTEXTWIN()`), `DisplayMode` 1,
  `IsSnapTarget` 0 and `LockGroup` 1. A group and an instance of a group master get no cells.
- The `User` rows are `msvLayoutIncludeSubshapes` and `visDGDisplayFormat`; `visDGDefaultPos` goes with
  the drag handle, which we do not write.
- Visio drops the cells of a callout that are the same as in its master, `msvCalloutType`,
  `msvCalloutPropMin` and `msvCalloutPropMax` among them.
- After the graphic was removed through `Shape.DataGraphic`, the callouts and `visDGDisplayFormat`
  were gone and the shape stayed an empty group. We make it a shape again.

Visio reads all 15 callouts of our file as callouts of the graphic `Data Graphic`, with the text,
place and share we wrote, and they follow the changes made there.
