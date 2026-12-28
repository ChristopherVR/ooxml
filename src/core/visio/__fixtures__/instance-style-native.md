# Styles of an instance and of its master

A shape can have a line, a fill and a text style of its own beside its master. For the cells of that category Visio 16
takes the first of these that has a value:

1. a cell saved in the shape,
2. the style set on the shape,
3. a cell saved in the master,
4. the style of the master.

The renderer had 2 and 3 the other way round. The categories are independent: with a text style of its own, a shape
keeps the line and the fill of the master.

![Visio 16, the renderer before the fix and after it](instance-style-native.png)

The first five boxes are instances of one master, with no style, a line, a fill, a text style and all three. The sixth has
all three and some cells of its own. The next three have the style "Quiet" (`NonPrinting` 1) as line, fill and text style.
The last is the member of a group.

## Which style a cell comes from

Every cell a style can hold was given another value there, on a shape with the style as line, fill or text style only, and
once more with a third value saved in the master.

- **Line:** `CompoundType`, `LineCap`, `LineColor`, `LineColorTrans`, `LinePattern`, `LineWeight`. Also the rounding and the line ends.
- **Text:** `BottomMargin`, `DefaultTabStop`, `LeftMargin`, `RightMargin`, `TextBkgnd`, `TextBkgndTrans`, `TextDirection`, `TopMargin`, `VerticalAlign`, and the rows of `Character`, `Paragraph` and `Tabs`.
- **Fill:** all effects and 3-D cells (shadow, glow, soft edges, reflection, bevel, rotation, sketch), the theme and Quick
  Style selectors, and both gradients. [MS-VSDX] 2.2.5.4.2 gives the line gradient to the line style; Visio 16 takes it
  from the fill style.
- About 80 cells belong to none: `NonPrinting`, `HideText`, `DisplayMode`, the locks, the routing of connectors, picture
  settings. A shape takes them from its fill style as well, but there the master wins over the style of the shape.
- The routing and glue of connectors are among those 80. The renderer does not take them from the style, because it reads a
  line that has them as a connector and would draw line jumps that Visio does not.
- The shadow offset, type, angle and scale without `Shape` in their name are cells of the page. No shape takes them.

`style-cells-native.json` has all 244 cells that were tried and are read here. Left out are `Relationships` and the three
`Enable...Props` cells, which say what the style itself has.

[MS-VSDX] names the three categories and does not say what wins.

`instance-style-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content.
`instance-style-native.json` holds what its ShapeSheet shows for each shape. Only output was measured; no Visio binary was
inspected.
