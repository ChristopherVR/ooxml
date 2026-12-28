# Lines under, over and through letters

One text per page, each for one rule of `visioLetterLines` (`src/core/visio/ui/letter-lines.ts`). The places
are those of the font, from its published `post` and `OS/2` tables:

- An underline is as thick as `underlineThickness` and its middle is at `underlinePosition` below the
  baseline. A double one is two lines half as thick, 0.75 of the thickness above that place and 1.25 below it.
- An overline is as thick, with its middle one thickness below the top of `usWinAscent`.
- A strikethrough is as thick as `yStrikeoutSize`, its upper edge at `yStrikeoutPosition`. A double one is
  two whole lines, one thickness above and below that place.
- `Char.DblUnderline` and `Char.DoubleStrikethrough` replace the single lines where both are set.
- Neighbouring letters have one straight underline, at the average place and thickness of their fonts and
  sizes, weighed by width. Raised letters are on it without counting; lowered ones have their own, one for
  neighbours that are lowered as much. Where all are raised, it is the lowest of theirs.
- Letters with an overline but no underline share one in the same way: there lowered letters do not count and
  raised ones have their own, neighbours raised as much sharing one (`vertical-lines-native.json` has both,
  the pages named `horizontal`). A run with an underline has an overline of its own, by its own font.
- A strikethrough changes with every font and size. So do the letters Windows takes from another font:
  Chinese ones in Calibri count as those of MS Gothic.
- Raised and lowered letters go by the size they are drawn in, small capitals by the full one. Each run has
  its lines in its own colour. No line crosses a tab or goes below the spaces at the end of a line, but one
  goes on through the wider spaces of a justified or distributed line.

![Visio 16 and the renderer](text-decorations-native.png)

`text-decorations-native.vsdx` is generated and contains no third-party content. `text-decorations-native.json`
holds, for each page, the rectangles of its lines in points from the top left of the shape. They were read
from the PDF Visio 16.0 exports (`scripts/office/visio/record-visio-text-lines.ps1`). Only output was
measured; no Visio binary was inspected. The numbers of the fonts are in
`src/core/text/font-metrics/visio-line-measures.generated.ts`, which
`scripts/office/visio/make-visio-font-measures.py lines` writes. A font that is not in it has the numbers of
Calibri, which Visio draws a missing font in.
