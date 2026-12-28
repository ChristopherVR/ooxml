# The Operations of the Developer tab in Visio 16

Recorded with `scripts/office/visio/record-visio-operations.ps1` (Visio 16.0, `Selection.Union` and
the like, no display used).

- `operations-native.vsdx`: 25 pages, each with a few shapes: outlines that overlap, touch, share an
  edge or lie inside each other, circles, turned ellipses, rounded corners, a group, flipped and turned
  shapes, open lines, and geometry without a fill or not shown.
- `operations-native.json`, `outlines`: what Visio made of all shapes of each page with each operation.
  An entry is one new shape; ` + ` is between its outlines, ` | ` between the segments of one, each
  with its ends (and a point halfway) in inches from the lower left corner of the page, in an order
  that does not depend on where the outline starts or which way it runs.
- `offsetCurves`: Visio draws the line beside an ellipse with several hundred straight pieces. These
  are some of their corners.

What it shows:

- The shapes go, but not for Offset. The new ones lie on top of the page and have no name, Shape Data,
  layers, connection points or behaviour. The first shape selected gives them its styles, line, fill,
  effects, text block and text; Fragment, Trim and Offset make shapes without text. Rounded corners
  become arcs. Connectors stay where they were, no longer glued.
- Union, Intersect and Subtract use only geometry with `NoFill` 0 and `NoShow` 0, whatever the fill
  pattern. Within one shape the even-odd rule holds. **Each member of a group is a shape of its own**
  here, so that Intersect with a group needs all its members to overlap.
- Combine and Join keep every outline as it is; Join runs from the last to the first and links those
  that share an end.
- Fragment makes a shape of every area that is closed in, those that no shape covers as well, such as
  the hole of a frame. Trim cuts every outline at every meeting point.
- Fragment and Trim make no piece narrower than a ten thousandth of the smaller side of the smallest
  shape selected (`operations-thin-native.json`, `record-visio-thin-pieces.ps1`: 40 pairs of outlines
  that nearly touch). A group counts with its whole size.
- A turned ellipse in the result has the formulas `_ELLIPSE_THETA` and `_ELLIPSE_ECC`, so that it
  follows a resize. We write the same; Visio 16 resizes our shapes and its own to the same outlines.

Where we differ, on purpose:

- Where nothing would be left, Visio takes the shapes away without a word. We refuse and change nothing.
- Offset with a distance that leaves no room for an edge makes loose bits of line in Visio. We refuse.
- Where a line crosses an ellipse nearer than that to a point where a rectangle touches it, Visio does
  not cut the ellipse at all. We cut it, and leave out only the narrow pieces.
- With many outlines at one place Visio also dropped two pieces of 0.0006 by 0.006 inch that it keeps
  between the same outlines alone. No rule was found for that, so we keep them.
- Offset draws hidden geometry in Visio. We leave it out.
- The line beside an ellipse is a few Beziers here, within 0.001 inch of the pieces of Visio.
- A single arc that Trim cuts off is a 1-D shape in Visio and a 2-D one here; a straight piece is a line
  with ends in both.

`operations-look-native.vsdx` (Visio 16.0): a rectangle `First` (1) with formats, text, Shape Data, a
user cell, a connection point, a hyperlink and a layer, an ellipse (2), and a connector (4) from 1 to a
third shape (3). `edit-operation.test.ts` holds what Visio kept of the first shape in the result.
