# The fill of an outline with several MoveTo rows

Visio fills a geometry section as one outline. A MoveTo in the middle lifts the pen for the line only: the fill goes
straight on to the next point, and at the end back to the first one, with the even-odd rule. Two opposite sides therefore
fill the whole box, and three closed squares in one section also fill parts of the triangle between their first points.
Sections stay apart: two sides in two sections fill nothing.

The renderer filled each piece on its own, so a rail drawn as two long sides was empty. The first two rows are shapes. The
last one has the outlines of the first row in fill patterns, where Visio also cuts holes where the sections of a shape
overlap (`geometry-holes-native.md`); the renderer painted those over.

![Visio 16, the renderer before the fix and after it](fill-gaps-native.png)

`fill-gaps-native.vsdx` is generated and contains no third-party content. `fill-gaps-native.json` says where the PNG that
Visio 16.0 (build 20625) exported shows the fill, on a grid in each box: five rows from the top, `#` filled, `.` not, `?` too
close to an edge to tell. Only output was measured; no Visio binary was inspected.
