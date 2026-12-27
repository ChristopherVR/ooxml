# Shapes in the color of their layer

What Visio 16.0 painted for generated shapes on colored layers, sampled from its PNG export. The cases of
`layer-colors-native.json` (one layer, built-in patterns, transparency) are not repeated here.

![Visio 16, the renderer before the fix and after it](layer-paint-native.png)

Which color:

- A shape takes a layer color when **all** its layers have the same one. Two colors, or a layer without a color
  (255), leave the shape its own.
- A hidden layer counts like any other. An ID without a layer on the page does not count.
- A palette index and the same color given by value are two colors. A theme color and its value are one: the file
  saves the value for both.
- The transparency is that of the first layer in `LayerMember`.

What it does to a shape:

- Lines, line ends, text and the foreground of a built-in pattern take the color. A plain fill and the background of
  a pattern turn white, or black on a layer that is exactly white (`RGB(254,254,254)` still gives white).
- Fill pattern 0 stays empty. A fill gradient that is on becomes a plain fill over a
  built-in pattern, 0 included, with or without stops. Over a pattern the drawing defines, the pattern stays, on a layer
  or not. A gradient line becomes a plain line.
- A text background turns white too, with the transparency of the layer instead of its own. One that is 100%
  transparent stays away.
- In a fill pattern the drawing defines, black parts take the layer color and white parts turn white. Without a layer
  color, black parts take `FillBkgnd` and white ones `FillForegnd`. Parts in another color keep it.
- Where the master of such a pattern is missing, all of the fill is the layer color, on a white layer too. Under a
  gradient that is on it is the plain fill instead. The viewer paints every pattern it cannot draw that way.
- The transparency of the layer replaces that of the fill, line and text.
- Pictures, metafiles too, keep their colors and opacity. The colors of a shadow, glow, contour and extrusion stay; a shadow fades
  with the shape.
- The color of a group is for what the group itself draws. Each member follows its own layers.
- A master is drawn in the color of its own layer (`layeredMaster`).
- Themed shapes behave like any other. `themedFills` has the fill Visio painted for every shape of
  `theme-paint-native.vsdx` on one red layer; the few that are not white are hatches.

Still different, with or without a layer: the shadow and the reflection of a half transparent shape, reflected text,
bevels on a line, and the steps of the classic gradients 25 to 40, which reach the background color sooner in the PNG
export than in Visio's own SVG export.

`layer-paint-native.vsdx` and `layer-paint-native.json` are written by
`scripts/office/visio/record-visio-layer-paint.ps1` and contain no third-party content.
Only output was measured; no Visio binary was inspected.
