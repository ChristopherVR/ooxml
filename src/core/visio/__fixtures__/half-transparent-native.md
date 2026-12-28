# Classic gradients and see-through reflections in Visio 16

`half-transparent-native.vsdx` and `.json` are recorded by
`scripts/office/visio/record-visio-half-transparent.ps1`. Visio exports each page as a PNG at 96 pixels an
inch, and the script samples it at points of each shape (inches from its lower left corner).

What Visio paints:

- The one-way gradients of fill patterns 25, 27, 28 and 30 and the rectangular ones 31 to 35 blend two
  opaque colors like a saved gradient: bright in the middle, not a plain mix. The mirrored 26 and 29 and the
  round 36 to 40 mix plainly, and so does every pattern with a see-through color.
- The round gradients reach the background color where they meet the far sides of the outline (36 to 39) or
  all four sides (40). The corners beyond have the background color.
- Visio's PDF paints the same. Its SVG export does not: it mixes all of them plainly and lets the round ones
  reach the corners. The viewer followed that export before, and follows the page now.
- A reflection fades from its own transparency to none, times the opacity of what it repeats. A half
  transparent line over a half transparent fill shows both in the reflection, as on the shape. The letters
  are reflected with their own opacity, whether the fill below them is see-through or absent.

The viewer paints every sample of all 45 cases within 10 of 255 levels for each channel, checked in Chromium by
`e2e/visio/half-transparent-native.spec.ts`; the reflections were right before.
