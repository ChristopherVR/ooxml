# Moving a straight connector that was bent by hand

`bent-straight-moves-native.vsdx` has 42 pages, each a connector of `bent-straight-native.vsdx` glued to one or
two shapes. `bent-straight-moves-native.json` has the line, its `ConFixedCode` and its label after every step that
Visio 16.0 (build in the file) took through automation. Made with
`scripts/office/visio/record-visio-bent-straight-moves.ps1`; no third-party content, no Visio binary was inspected.

What Visio does:

- The bends stay where they are on the page and the end that moves goes along. An end glued to a whole shape keeps
  its relative place in the shape's box, also when the shape is resized. A newly glued end lies where the run from the
  last bend to the middle of the shape meets its edge.
- The whole line moves with its bends. So it does with both its shapes when one step moves them by the same way: as one
  selection, in a group, one of them in a group that is selected with the other, or one following the other by a
  formula (that last one is recorded, but refused here, where such a shape is not recalculated). This holds for
  `ConFixedCode` 1, 2 and 3.
- `ConFixedCode` decides whether the line may be laid out again. 2: never. 3, which bending by hand writes: when the
  run at a glued end comes to lie in the shape of that end. 0 and 4 to 6: with any change. The bends are then gone, and
  the code is 6 with both ends glued to whole shapes, 4 with the begin only, 5 with the end only, and 0 with neither.
- With code 3 a run may still cut off a corner of its shape: when it leaves through the next side, less than twice
  LineToLineY up or down from an end on the left or right, or less than twice LineToLineX to the side of one at the
  top or bottom. The distance is the page's, or that of its style: 2.5 mm in this document, 0.125 in in an inch one.

About 1,400 more random cases were recorded to find these rules and are not kept here. They did not explain when Visio
keeps the bends once a run crosses the shape at the *other* end (about one in five), a turned shape, `ConFixedCode` 1, or
a run that lies a little in a round shape. Those edits are refused. So is a last bend that comes to lie in the box of
the glued shape: in 318 of 324 further random moves of that kind Visio straightened the line, in 6 it did not.

Not refused, and wrong here: a last run along the edge of its own shape. Visio sometimes moves that end to the corner
where the run first meets the box, also when only the other shape changes, and sometimes (as in `a line with two bends`)
not; 5 of 180 random pages differ by this. With `ConFixedCode` 0 Visio can also straighten a line when a shape that it is
not glued to is resized (3 of the 180); here it keeps its bends.
