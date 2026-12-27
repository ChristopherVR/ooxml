# Colors, fills, lines and text that follow the theme

What Visio 16.0 gave the `Themed` cells of generated shapes, read from its ShapeSheet and checked against its PNG export.

![Visio 16, the renderer before the fix and after it](theme-paint-native.png)

Each `Themed` cell takes its value from the theme on its own. A cell the shape sets itself wins over
the theme and leaves the other cells to it.

Which format a Quick Style matrix picks:

- 1 to 6 are the entries of the theme's lists. Any other matrix, or a style variant (100 to 103) the theme lacks, is 1.
- A connector (`QuickStyleType` 2, or 0 on a 1-D shape) takes the connector scheme. Its matrix 0 and 4 to 6, and a line
  without a fill, are the plain Quick Style color with the weight, cap and pattern of the root style.
- A color of a variant the theme lacks is accent 1 to 6 or dark 1. In a `monotone` variant 100 to 106 are all its first color.
- A member takes each scheme and variant index that is 65534 from its group, then from the page. The style variants are
  those of the theme `ThemeIndex` names.

What the format sets:

- Color transforms run in document order. The alpha of a solid fill or line is its transparency; in a pattern fill or
  text it is ignored.
- `vt:fillProps` gives the fill pattern. A pattern fill's background is its `bgClr`.
- `vt:lineEx` gives the line pattern, rounding and line ends. `a:prstDash`, `a:headEnd` and `a:tailEnd` are ignored.
  Line ends apply to routed connectors and to `QuickStyleType` 3 only.
- A gradient fill turns the gradient on, over fill pattern 0 too. An own angle, direction or stop replaces only that part.
- `FillGradientEnabled` set by the shape over a solid theme fill paints the one stop of the root style, white.
- `vt:fontProps` gives the text color, bold, italic and underline. The variation bits swap a color that is too close to
  the background.
- A fill style passes on glow, soft edges, reflection and bevel, as it does the shadow.

Visio 16 takes no notice of a theme without `fillStyles`, `lineStyles`, `themeScheme` and `fontStylesGroup`, of one whose
`variationStyleScheme` has no `embellishment` or whose `fontProps` have no `style`, or of a `Themed` cell without the
formula `THEMEVAL()`.

`theme-paint-native.vsdx` is written by `scripts/office/visio/create-visio-theme-drawing.mjs` and `theme-paint-native.json`
by `record-visio-theme-paint.ps1` beside it. They contain no third-party content.
Only output was measured; no Visio binary was inspected.
