# Colors, fills, lines and text that follow the theme

What Visio 16.0 gave the `Themed` cells of generated shapes, read from its ShapeSheet and checked against its PNG export.

![Visio 16, the renderer before the fix and after it](theme-paint-native.png)

The picture is the first page. The second holds the schemes of another kind and the style categories.

Each `Themed` cell takes its value from the theme on its own. A cell the shape sets itself wins over
the theme and leaves the other cells to it.

Which format a Quick Style matrix picks:

- 1 to 6 are the entries of the theme's lists. Any other matrix, or a style variant (100 to 103) the theme lacks, is 1.
- A connector (`QuickStyleType` 1 or 3, or 0 on a 1-D shape) takes the connector scheme, which has three formats. Any
  other shape takes the effect scheme, which has six.
- Matrix 0, and 4 to 6 of a connector, have no format. What Visio then uses depends on the ID of that scheme, not of the
  color scheme or the theme. From 60 up it is the plain Quick Style color with the weight, cap and pattern of the root
  style. Below 60, the IDs of Visio's own themes, it is the root style with its colors (21 IDs from 1 to 1000).
- A line without a fill is the plain Quick Style color with the weight, cap and pattern of the root style.
- A color, effect or connector scheme that no theme of the drawing has gives every shape the root style, connector or not.
- With a color scheme and no effect scheme (0; for a connector the connector scheme), Visio uses formats of its own:
  shades and tints of the Quick Style color (`theme-default.ts`). Its matrix 0, and 4 to 6 of a connector, are the root style.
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
- A fill style passes on glow, soft edges, reflection and bevel, as it does the shadow. It alone passes on the scheme,
  variant and `QuickStyle` cells, those of the line and the text included. A style that lacks a category
  (`EnableFillProps` 0) passes on what the style it is based on has.
- The root style's colors are left alone by the variation bits.

Visio 16 paints scheme IDs below 60 with its built-in themes and does not read the part in the drawing for them. Two things
follow that the part cannot tell. A `Themed` `FillBkgnd` differs by theme there (a tone of dark 1, white, black or the Quick
Style color); the lighter Quick Style color used from 60 up is a guess, seen only under a hatch the shape sets itself, and
reported as `approximate-theme-background`. And a part that was changed, or left out, still has Visio's look in Visio. The
fixture therefore has ID 34 for the shapes without a format only.

Visio 16 takes no notice of a theme without `fillStyles`, `lineStyles`, `themeScheme` and `fontStylesGroup`, of one whose
`variationStyleScheme` has no `embellishment` or whose `fontProps` have no `style`, or of a `Themed` cell without the
formula `THEMEVAL()`.

`theme-paint-native.vsdx` is written by `scripts/office/visio/create-visio-theme-drawing.mjs` and `theme-paint-native.json`
by `record-visio-theme-paint.ps1` beside it. They contain no third-party content.
Only output was measured; no Visio binary was inspected.
